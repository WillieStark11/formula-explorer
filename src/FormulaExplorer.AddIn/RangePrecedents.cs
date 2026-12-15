using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    // One pass over the formula areas of the selection. Only managed data goes
    // to the worker. Excel resolves computed references on its own STA thread.
    internal sealed class RangePrecedents
    {
        private readonly ExcelGateway _excel;
        private readonly EvaluationService _evaluation;
        private readonly MetadataResolver _resolver;
        private readonly HashSet<RangeRef> _references = new HashSet<RangeRef>();
        private readonly List<string> _warnings = new List<string>();
        public long WarningCount { get; private set; }
        public IReadOnlyList<string> Warnings => _warnings;

        public RangePrecedents(ExcelGateway excel, EvaluationService evaluation, MetadataResolver resolver)
        {
            _excel = excel;
            _evaluation = evaluation;
            _resolver = resolver;
        }

        public async Task<List<RangeRef>> Read(IReadOnlyList<RangeRef> sources, CancellationToken token)
        {
            var clock = Stopwatch.StartNew();
            var cells = new List<FormulaCell>();
            foreach (var source in sources)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    var bounds = source.Count > 65536 ? _excel.ContentBounds(source.Book, source.Sheet)?.Intersect(source) : source;
                    if (bounds != null)
                    {
                        // SpecialCells on a single cell implicitly scans the whole sheet.
                        if (bounds.Count == 1) await ReadBlock(bounds);
                        else
                        {
                            using var cursor = _excel.OpenFormulaAreas(bounds);
                            while (!cursor.Complete)
                            {
                                token.ThrowIfCancellationRequested();
                                foreach (var area in cursor.Read(32))
                                {
                                    int height = Math.Max(1, 4096 / (area.C2 - area.C1 + 1));
                                    for (int first = area.R1; first <= area.R2; first += height)
                                        await ReadBlock(new RangeRef(area.Book, area.Sheet, first, area.C1, Math.Min(area.R2, first + height - 1), area.C2));
                                }
                            }
                        }
                    }
                }
                catch (COMException ex) { Warn(source.Address, ex.Message); }
                if (clock.ElapsedMilliseconds >= 12)
                {
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    clock.Restart();
                }
            }
            if (cells.Count > 0) await Analyze(cells, token);
            return await Task.Run(() => DependentRanges.Union(_references.ToList(), token), token);

            async Task ReadBlock(RangeRef block)
            {
                token.ThrowIfCancellationRequested();
                try { cells.AddRange(_excel.ReadFormulas(block, false)); }
                catch (COMException ex) { Warn(block.Address, ex.Message); }
                if (cells.Count >= 4096) await Analyze(cells, token);
                if (clock.ElapsedMilliseconds >= 12)
                {
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    clock.Restart();
                }
            }
        }

        private void Warn(string address, string problem)
        {
            WarningCount++;
            if (_warnings.Count < 20) _warnings.Add(address + " — " + problem);
        }

        private async Task Analyze(List<FormulaCell> cells, CancellationToken token)
        {
            var batch = await Task.Run(() => cells.Select(cell =>
            {
                token.ThrowIfCancellationRequested();
                try { return _resolver.Analyze(cell); }
                catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException || ex is FormatException)
                { return new IndexedFormula { Source = cell, Problem = ex.Message }; }
            }).ToArray(), token);
            cells.Clear();
            var clock = Stopwatch.StartNew();
            foreach (var item in batch)
            {
                token.ThrowIfCancellationRequested();
                foreach (var node in item.Dynamic)
                    TargetedDependents.ResolveDynamic(item, node, _evaluation);
                if (item.Problem != null) Warn(item.Source.Cell.Address, item.Problem);
                _references.UnionWith(item.References);
                if (clock.ElapsedMilliseconds >= 12)
                {
                    await Dispatcher.Yield(DispatcherPriority.Background);
                    clock.Restart();
                }
            }
        }
    }
}
