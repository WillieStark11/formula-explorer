using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    // A complete, one-target search. No SQLite writes, R1C1 snapshot, fixed delays,
    // or result publication before all accessible sheets have been checked.
    internal sealed class TargetedDependents
    {
        internal sealed class Result
        {
            public readonly List<CellRef> Cells = new List<CellRef>();
            public long Scanned, Problems;
        }
        private readonly ExcelGateway _excel;
        private readonly MetadataResolver _resolver;
        private readonly EvaluationService _evaluation;
        private readonly IReadOnlyList<BookMetadata> _books;
        public TargetedDependents(ExcelGateway excel, MetadataResolver resolver, EvaluationService evaluation, IReadOnlyList<BookMetadata> books)
        { _excel = excel; _resolver = resolver; _evaluation = evaluation; _books = books; }

        public async Task<Result> Search(RangeRef target, CancellationToken token, Func<Task> checkpoint, Action<long> progress, Action<bool> resolving)
        {
            var result = new Result(); var total=Stopwatch.StartNew(); double reading=0,analysis=0,verification=0;
            var pending=new List<FormulaCell>(); var readSlice=Stopwatch.StartNew();
            foreach (var book in _books) foreach (var sheet in book.Sheets)
            {
                await checkpoint(); token.ThrowIfCancellationRequested();
                var bounds = _excel.ContentBounds(book.Id, sheet); if (bounds == null) continue;
                // Dense tiles avoid thousands of COM Areas calls on financial sheets.
                // Huge, mostly empty sheets use the existing sparse cursor instead.
                if (bounds.Count <= 1000000)
                {
                    foreach (var block in Tiles(bounds)) await Read(block);
                }
                else
                {
                    using (var cursor = _excel.OpenFormulaAreas(bounds))
                    {
                        while (!cursor.Complete)
                        {
                            await checkpoint(); token.ThrowIfCancellationRequested();
                            foreach (var area in cursor.Read()) foreach (var block in Tiles(area)) await Read(block);
                        }
                    }
                }
            }
            if(pending.Count>0) await AnalyzePending();
            result.Cells.Sort((a,b) => {
                var order = StringComparer.OrdinalIgnoreCase.Compare(a.Book,b.Book); if (order != 0) return order;
                order = StringComparer.OrdinalIgnoreCase.Compare(a.Sheet,b.Sheet); if (order != 0) return order;
                order = a.Row.CompareTo(b.Row); return order == 0 ? a.Col.CompareTo(b.Col) : order;
            });
            PerformanceCounters.Record("SearchRead",reading); PerformanceCounters.Record("SearchParse",analysis); PerformanceCounters.Record("SearchVerify",verification); PerformanceCounters.Record("SearchTotal",total.Elapsed.TotalMilliseconds);
            return result;

            async Task Read(RangeRef block)
            {
                await checkpoint(); token.ThrowIfCancellationRequested();
                var step=Stopwatch.StartNew(); pending.AddRange(_excel.ReadFormulas(block, false)); reading+=step.Elapsed.TotalMilliseconds;
                if(pending.Count>=32768 || readSlice.ElapsedMilliseconds>=12) await AnalyzePending();
            }
            async Task AnalyzePending()
            {
                var cells=pending; pending=new List<FormulaCell>();var step=Stopwatch.StartNew();
                // Only possible hits, dynamic references and limitations leave the worker.
                var candidates = await Task.Run(() => {
                    var hits = new List<IndexedFormula>();
                    foreach (var cell in cells)
                    {
                        token.ThrowIfCancellationRequested();
                        if (!ReferenceCandidateFilter.MayReference(cell, target)) continue;
                        var analyzed = _resolver.Analyze(cell);
                        if (analyzed.Problem != null || analyzed.Dynamic.Count != 0 || analyzed.References.Any(r => r.Intersect(target) != null)) hits.Add(analyzed);
                    }
                    return hits;
                }, token);
                analysis+=step.Elapsed.TotalMilliseconds; step.Restart();
                await checkpoint(); token.ThrowIfCancellationRequested();
                var slice = Stopwatch.StartNew();
                foreach (var candidate in candidates)
                {
                    // Formula2 also returns literal text. Verify hits before treating =text
                    // as a formula, or evaluating a computed address from it.
                    if(!candidate.Source.ConfirmedFormula)
                    {
                        var source = _excel.Range(candidate.Source.Cell.AsRange());
                        try { if (!(source.HasFormula is bool has) || !has) continue; }
                        finally { Com.Release(source); }
                    }
                    foreach (var dynamic in candidate.Dynamic)
                    {
                        resolving(true);
                        try
                        {
                            var value = _evaluation.Evaluate(dynamic, candidate.Source.Cell, false);
                            candidate.References.AddRange(value.Ranges);
                            if (value.Ranges.Count == 0 || value.Problem != null) candidate.Problem = value.Problem ?? "Не удалось разрешить вычисляемую ссылку";
                            else if (candidate.Problem?.StartsWith("Вычисляемое имя", StringComparison.Ordinal) == true) candidate.Problem = null;
                        }
                        finally { resolving(false); }
                    }
                    if (candidate.Problem != null) result.Problems++;
                    if (candidate.References.Any(r => r.Intersect(target) != null)) result.Cells.Add(candidate.Source.Cell);
                    if (slice.ElapsedMilliseconds >= 12) { await Dispatcher.Yield(DispatcherPriority.Background); await checkpoint(); slice.Restart(); }
                }
                verification+=step.Elapsed.TotalMilliseconds; result.Scanned += cells.Count; progress(result.Scanned);readSlice.Restart();
            }
        }
        private static IEnumerable<RangeRef> Tiles(RangeRef range)
        {
            var width = Math.Min(256, range.C2 - range.C1 + 1); var height = Math.Max(1, 8192 / width);
            for (var row = range.R1; row <= range.R2; row += height)
                for (var col = range.C1; col <= range.C2; col += width)
                    yield return new RangeRef(range.Book, range.Sheet, row, col, Math.Min(range.R2,row+height-1), Math.Min(range.C2,col+width-1));
        }
    }
}
