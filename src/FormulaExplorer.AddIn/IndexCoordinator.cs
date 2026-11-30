using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.IO;
using System.Threading.Tasks;
using System.Threading;
using System.Windows.Threading;
using ExcelDna.Integration;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    internal sealed class DependentPage
    {
        public List<CellRef> Cells = new List<CellRef>();
        public bool Complete;
        public int Version;
    }
    internal sealed class IndexCoordinator : IDisposable
    {
        private readonly ExcelGateway _excel;
        private readonly FormulaAdapter _parser;
        private readonly EvaluationService _evaluation;
        private readonly DispatcherTimer _timer;
        private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
        private readonly Queue<RangeRef> _blocks = new Queue<RangeRef>();
        private readonly Queue<Tuple<string, string>> _sheets = new Queue<Tuple<string, string>>();
        private readonly Queue<RangeRef> _scanRanges = new Queue<RangeRef>();
        private FormulaAreaCursor? _cursor;
        private readonly List<RangeRef> _dirty = new List<RangeRef>();
        private readonly CancellationTokenSource _lifetime = new CancellationTokenSource();
        private bool _busy, _queued, _rebuild = true, _disposed, _paused, _indexClosed, _requested, _forgetPending;
        private int _generation;
        private DateTime _notBefore = DateTime.UtcNow.AddSeconds(1);
        private long _processed, _problems;
        private string? _failure;
        private bool _targetMode;
        private int _targetRunning;
        private int _metadataVersion = -1;
        private readonly Dictionary<RangeRef, Task<TargetedDependents.Result>> _queries = new Dictionary<RangeRef, Task<TargetedDependents.Result>>();
        public DependencyIndex Index { get; }
        public MetadataResolver Resolver { get; private set; }
        public List<BookMetadata> Books { get; private set; } = new List<BookMetadata>();
        public AnalysisState State { get; private set; } = AnalysisState.Stale;
        public bool HasDynamicReferences { get; private set; }
        public bool IsResolvingRuntime { get; private set; }
        public Func<bool>? InteractionBusy;
        public string Status => !_requested ? "Индекс не запрошен · только память" : State == AnalysisState.Ready ? "Индекс готов · " + _processed.ToString("N0") + " формул" : State == AnalysisState.Partial ? "Частичный анализ · " + _problems.ToString("N0") + " проблем" + (string.IsNullOrEmpty(_failure) ? "" : " · " + _failure) : State == AnalysisState.Paused ? "Индексация приостановлена" : State == AnalysisState.Indexing ? "Индексация · " + _processed.ToString("N0") + " формул" : "Индекс устарел";
        public event Action? Changed;
        public IndexCoordinator(ExcelGateway excel, FormulaAdapter parser, EvaluationService evaluation, DependencyIndex index)
        {
            _excel = excel; _parser = parser; _evaluation = evaluation; Index = index; Resolver = new MetadataResolver(Books, parser);
            _timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(80) }; _timer.Tick += Tick; _timer.Start();
        }
        public void Invalidate(RangeRef? changed = null)
        {
            if (_disposed || !_requested) return; _generation++; _notBefore = DateTime.UtcNow.AddMilliseconds(700);
            _queries.Clear();
            if (changed == null || State == AnalysisState.Indexing || _blocks.Count > 0 || _sheets.Count > 0 || _scanRanges.Count > 0 || _cursor != null) { _rebuild = true; _dirty.Clear(); } else _dirty.Add(changed);
            State = _paused ? AnalysisState.Paused : AnalysisState.Stale; Changed?.Invoke();
        }
        public bool Requested => _requested;
        public int Version => _generation;
        public string SearchStatus => !_requested ? "Готов к поиску" : State == AnalysisState.Ready ? "Поиск завершён" : State == AnalysisState.Partial ? "Поиск завершён частично · " + _problems.ToString("N0") + " ограничений" : State == AnalysisState.Paused ? "Поиск приостановлен · Ещё → Продолжить поиск" : "Поиск зависимых… · проверено " + _processed.ToString("N0") + " формул";
        public void EnsureStarted() { if (!_requested) Refresh(); }
        public void Resume()
        {
            if (!_requested) { Refresh(); return; }
            if (!_paused) return;
            _paused = false;
            State = HasWork ? AnalysisState.Stale : _problems > 0 || _failure != null ? AnalysisState.Partial : AnalysisState.Ready;
            _notBefore = DateTime.UtcNow; Changed?.Invoke();
        }
        private bool HasWork => _targetMode ? _targetRunning > 0 || State == AnalysisState.Stale : _busy || _queued || _rebuild || _dirty.Count > 0 || _blocks.Count > 0 || _sheets.Count > 0 || _scanRanges.Count > 0 || _cursor != null;
        public void UseMetadata(List<BookMetadata> books)
        { if (!_requested) { Books = books; Resolver = new MetadataResolver(books, _parser); _metadataVersion = _generation; } }
        public bool IsSearchCurrent(int version) => version == _generation && SearchFinished;
        public async Task<DependentPage> FindDependents(RangeRef target, int offset, int count, CancellationToken cancellation)
        {
            if (!_requested || _targetMode) return await FindTargeted(target, offset, count, cancellation);
            using (var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellation, _lifetime.Token))
            {
                var token = linked.Token; token.ThrowIfCancellationRequested(); EnsureStarted();
                while (true)
                {
                    await WaitForSearch(token); token.ThrowIfCancellationRequested();
                    var version = _generation;
                    var cells = await Task.Run(() => Index.Dependents(target, offset, count), token);
                    token.ThrowIfCancellationRequested();
                    // An edit or explicit refresh can race the worker query. Never label an old page complete.
                    if (version != _generation || !SearchFinished) continue;
                    return new DependentPage { Cells = cells, Complete = State == AnalysisState.Ready, Version = version };
                }
            }
        }
        private async Task<DependentPage> FindTargeted(RangeRef target, int offset, int count, CancellationToken cancellation)
        {
            using (var linked = CancellationTokenSource.CreateLinkedTokenSource(cancellation, _lifetime.Token))
            {
                var token = linked.Token;
                while (true)
                {
                    token.ThrowIfCancellationRequested();
                    if (!_requested) { _requested = true; _targetMode = true; _paused = false; }
                    if (!_targetMode) return await FindDependents(target, offset, count, token);
                    var version = _generation;
                    try
                    {
                        if (!_queries.TryGetValue(target, out var search))
                        {
                            if (_queries.Count >= 16) _queries.Clear();
                            search = Search(); _queries[target] = search;
                        }
                        var found = await search;
                        await Checkpoint();
                        _processed = found.Scanned; _problems = found.Problems;
                        State = found.Problems == 0 ? AnalysisState.Ready : AnalysisState.Partial; Changed?.Invoke();
                        // Large result sets are not retained across queries; paging can rescan.
                        if (found.Cells.Count > 10000) _queries.Remove(target);
                        return new DependentPage { Cells = found.Cells.Skip(offset).Take(count).ToList(), Complete = found.Problems == 0, Version = version };
                    }
                    catch (OperationCanceledException) when (!token.IsCancellationRequested && version != _generation) { }

                    async Task Checkpoint()
                    {
                        token.ThrowIfCancellationRequested();
                        if (version != _generation || !_requested || !_targetMode) throw new OperationCanceledException();
                        while (_paused || !_excel.Ready)
                        { await Task.Delay(20, token); if (version != _generation || !_requested || !_targetMode) throw new OperationCanceledException(); }
                    }
                    async Task<TargetedDependents.Result> Search()
                    {
                        _targetRunning++; State = AnalysisState.Indexing; _processed = _problems = 0;
                        try
                        {
                            await Checkpoint();
                            if (Books.Count == 0 || _metadataVersion != version) { Books = _excel.Metadata(); _metadataVersion = version; }
                            Resolver = new MetadataResolver(Books, _parser); _evaluation.SetResolver(Resolver);
                            var scan = new TargetedDependents(_excel, Resolver, _evaluation, Books);
                            var progressClock = Stopwatch.StartNew();
                            return await scan.Search(target, token, Checkpoint, processed => {
                                _processed = processed;
                                if (progressClock.ElapsedMilliseconds > 250) { Changed?.Invoke(); progressClock.Restart(); }
                            }, resolving => { IsResolvingRuntime = resolving; if (resolving) HasDynamicReferences = true; });
                        }
                        finally { _targetRunning--; }
                    }
                }
            }
        }
        private bool SearchFinished => _requested && !_paused && (State == AnalysisState.Ready || State == AnalysisState.Partial);
        private async Task WaitForSearch(CancellationToken token)
        {
            if (SearchFinished) return;
            var ready = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            void Check() { if (SearchFinished) ready.TrySetResult(true); }
            Changed += Check;
            try { using (token.Register(() => ready.TrySetCanceled())) { Check(); await ready.Task; } }
            finally { Changed -= Check; }
        }
        public void Refresh() { _targetMode = false; _queries.Clear(); _requested = true; _paused = false; Invalidate(); }
        public void Forget()
        {
            _requested = false; _generation++; _forgetPending = true; _rebuild = true;
            _targetMode = false; _queries.Clear();
            _cursor?.Dispose(); _cursor = null; _blocks.Clear(); _scanRanges.Clear(); _sheets.Clear(); _dirty.Clear();
            Books = new List<BookMetadata>(); Resolver = new MetadataResolver(Books, _parser); _evaluation.SetResolver(Resolver);
            HasDynamicReferences = false; _failure = null; _processed = _problems = 0; State = AnalysisState.Stale;
            if (!_busy) FinishForgetting(); Changed?.Invoke();
        }
        private async void FinishForgetting()
        {
            _forgetPending = false; _busy = true;
            try { await Task.Run(() => Index.Reset()); }
            catch (Exception ex) { Log.Write("Clear index", ex); }
            finally { _busy = false; if (_disposed) CloseIndex(); }
        }
        public void Pause() { if (!_requested || !HasWork) return; _paused = true; State = AnalysisState.Paused; Changed?.Invoke(); }
        private void Tick(object? sender, EventArgs e)
        {
            if (!_requested || _targetMode || _disposed || _paused || _busy || _queued || DateTime.UtcNow < _notBefore || InteractionBusy?.Invoke() == true) return;
            if (!_rebuild && _dirty.Count == 0 && _blocks.Count == 0 && _sheets.Count == 0 && _scanRanges.Count == 0 && _cursor == null) return;
            var generation = _generation;
            _queued = true; _dispatcher.BeginInvoke(new Action(() => { _queued = false; if (_requested && generation == _generation && !_disposed && !_paused && _excel.Ready) Step(); }), DispatcherPriority.Background);
        }
        private async void Step()
        {
            if (_busy || !_requested || _disposed) return; _busy = true; var generation = _generation;
            try
            {
                if (_rebuild)
                {
                    _rebuild = false; _cursor?.Dispose(); _cursor = null; _scanRanges.Clear(); _blocks.Clear(); _sheets.Clear(); _dirty.Clear(); _processed = 0; _problems = 0; _failure = null; HasDynamicReferences = false;
                    Books = _excel.Metadata(); Resolver = new MetadataResolver(Books, _parser); _evaluation.SetResolver(Resolver);
                    foreach (var book in Books) foreach (var sheet in book.Sheets) _sheets.Enqueue(Tuple.Create(book.Id, sheet));
                    await Task.Run(() => Index.Reset());
                    if (generation != _generation) return;
                }
                if (_dirty.Count > 0)
                {
                    var ranges = _dirty.ToArray(); _dirty.Clear();
                    // Overlapping edits are merged by simply rescanning their enclosing per-sheet rectangle.
                    foreach (var group in ranges.GroupBy(r => r.Book + "\0" + r.Sheet, StringComparer.OrdinalIgnoreCase))
                    {
                        var list = group.ToList(); var first = list[0]; var r = new RangeRef(first.Book, first.Sheet, list.Min(x => x.R1), list.Min(x => x.C1), list.Max(x => x.R2), list.Max(x => x.C2));
                        await Task.Run(() => Index.RemoveRange(r)); if (generation != _generation) return;
                        _scanRanges.Enqueue(r);
                    }
                }
                State = AnalysisState.Indexing;
                if (_blocks.Count == 0 && _cursor == null && _scanRanges.Count == 0 && _sheets.Count > 0)
                {
                    var s = _sheets.Dequeue(); var bounds = _excel.ContentBounds(s.Item1, s.Item2);
                    if (bounds != null) _scanRanges.Enqueue(bounds);
                }
                if (_blocks.Count == 0 && _cursor == null && _scanRanges.Count > 0) _cursor = _excel.OpenFormulaAreas(_scanRanges.Dequeue());
                if (_blocks.Count == 0 && _cursor != null) { foreach (var area in _cursor.Read()) Enqueue(area); if (_cursor.Complete) { _cursor.Dispose(); _cursor = null; } }
                if (_blocks.Count > 0)
                {
                    var block = _blocks.Dequeue(); var cells = _excel.ReadFormulas(block); var resolver = Resolver;
                    var analyzed = await Task.Run(() => cells.Select(resolver.Analyze).ToList());
                    if (generation != _generation) return;
                    if (analyzed.Any(f => f.Dynamic.Count > 0)) HasDynamicReferences = true;
                    // Resolve dynamic targets in short main-thread batches. No COM values cross this boundary.
                    var clock = Stopwatch.StartNew();
                    foreach (var formula in analyzed)
                    {
                        foreach (var dynamic in formula.Dynamic)
                        {
                            IsResolvingRuntime = true;
                            try { var r = _evaluation.Evaluate(dynamic, formula.Source.Cell, false); if (r.Ranges.Count > 0) { formula.References.AddRange(r.Ranges); if (r.Problem == null && formula.Problem != null && formula.Problem.StartsWith("Вычисляемое имя", StringComparison.Ordinal)) formula.Problem = null; } else formula.Problem = r.Problem ?? "Не удалось разрешить вычисляемую ссылку"; }
                            finally { IsResolvingRuntime = false; }
                        }
                        if (clock.ElapsedMilliseconds > 15) { await Dispatcher.Yield(DispatcherPriority.Background); clock.Restart(); if (generation != _generation) return; }
                    }
                    await Task.Run(() => Index.AddBatch(analyzed));
                    if (generation != _generation) return; _processed += analyzed.Count; _problems += analyzed.Count(r => r.Problem != null);
                }
                if (_blocks.Count == 0 && _sheets.Count == 0 && _scanRanges.Count == 0 && _cursor == null) { _problems = await Task.Run(() => Index.CountProblems()); if (generation != _generation) return; _processed = await Task.Run(() => Index.CountCells()); if (generation != _generation) return; State = _problems > 0 || _failure != null ? AnalysisState.Partial : AnalysisState.Ready; }
                Changed?.Invoke();
            }
            catch (Exception ex) { _cursor?.Dispose(); _cursor = null; _failure = ex.Message; _problems++; State = AnalysisState.Partial; Log.Write("Index", ex); Changed?.Invoke(); }
            finally { _busy = false; if (_disposed) CloseIndex(); else if (_forgetPending) FinishForgetting(); else if (_paused) { State = AnalysisState.Paused; Changed?.Invoke(); } }
        }
        private void Enqueue(RangeRef range)
        {
            // At most 2048 values per COM read, regardless of UsedRange inflation.
            var width = Math.Min(128, range.C2 - range.C1 + 1); var height = Math.Max(1, 2048 / width);
            for (var row = range.R1; row <= range.R2; row += height) for (var col = range.C1; col <= range.C2; col += width)
                    _blocks.Enqueue(new RangeRef(range.Book, range.Sheet, row, col, Math.Min(range.R2, row + height - 1), Math.Min(range.C2, col + width - 1)));
        }
        public void Dispose() { _disposed = true; _lifetime.Cancel(); _generation++; _timer.Stop(); _cursor?.Dispose(); _cursor = null; if (!_busy) CloseIndex(); }
        private void CloseIndex()
        {
            if (_indexClosed) return; _indexClosed = true;
            Task.Run(() => { try { Index.Dispose(); } catch (Exception ex) { Log.Write("Index disposal", ex); } });
        }
    }
}
