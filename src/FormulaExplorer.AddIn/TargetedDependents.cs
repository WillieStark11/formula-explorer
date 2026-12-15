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
    // Scan the open books once for the selection, including disjoint areas.
    // Only actual hits need templates, and single-cell queries skip them entirely.
    internal sealed class TargetedDependents
    {
        private readonly ExcelGateway _excel;
        private readonly MetadataResolver _resolver;
        private readonly EvaluationService _evaluation;
        private readonly IReadOnlyList<BookMetadata> _books;
        public TargetedDependents(ExcelGateway excel, MetadataResolver resolver, EvaluationService evaluation, IReadOnlyList<BookMetadata> books)
        { _excel = excel; _resolver = resolver; _evaluation = evaluation; _books = books; }

        public async Task<DependencyMatches> Search(DependencyTargets targets, CancellationToken token,
            Func<Task> checkpoint, Action<long> progress, Action<bool> resolving)
        {
            var result = new DependencyMatches(); var total=Stopwatch.StartNew(); double reading=0,analysis=0,verification=0;
            var parser = new FormulaAdapter();
            var pending=new List<FormulaCell>(); var readSlice=Stopwatch.StartNew();
            foreach (var book in _books) foreach (var sheet in book.Sheets)
            {
                await checkpoint(); token.ThrowIfCancellationRequested();
                try
                {
                    var bounds = _excel.ContentBounds(book.Id, sheet); if (bounds == null) continue;
                    // Dense tiles avoid thousands of COM Areas calls on financial sheets.
                    // Huge, mostly empty sheets use the existing sparse cursor instead.
                    if (bounds.Count <= 1000000)
                    {
                        foreach (var block in Tiles(bounds)) await Read(block);
                    }
                    else using (var cursor = _excel.OpenFormulaAreas(bounds))
                    {
                        while (!cursor.Complete)
                        {
                            await checkpoint(); token.ThrowIfCancellationRequested();
                            foreach (var area in cursor.Read()) foreach (var block in Tiles(area)) await Read(block);
                        }
                    }
                }
                catch (COMException ex)
                {
                    result.Warn("[" + book.Name + "]" + sheet, "Не удалось прочитать лист. " + ex.Message);
                }
            }
            if(pending.Count>0) await AnalyzePending();
            if (result.Cells.Count > 1) await Task.Run(() => result.Cells.Sort((a,b) => {
                var order = StringComparer.OrdinalIgnoreCase.Compare(a.Book,b.Book); if (order != 0) return order;
                order = StringComparer.OrdinalIgnoreCase.Compare(a.Sheet,b.Sheet); if (order != 0) return order;
                order = a.Row.CompareTo(b.Row); return order == 0 ? a.Col.CompareTo(b.Col) : order;
            }), token);
            PerformanceCounters.Record("SearchRead",reading); PerformanceCounters.Record("SearchParse",analysis); PerformanceCounters.Record("SearchVerify",verification); PerformanceCounters.Record("SearchTotal",total.Elapsed.TotalMilliseconds);
            return result;

            async Task Read(RangeRef block)
            {
                await checkpoint(); token.ThrowIfCancellationRequested();
                var step=Stopwatch.StartNew();
                try { pending.AddRange(_excel.ReadFormulas(block, false)); }
                catch (COMException ex) { result.Warn(block.Location, "Не удалось прочитать формулы. " + ex.Message); }
                reading+=step.Elapsed.TotalMilliseconds;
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
                        if (!targets.MayReference(cell)) continue;
                        IndexedFormula analyzed;
                        try { analyzed = _resolver.Analyze(cell); }
                        catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException || ex is FormatException)
                        {
                            analyzed = new IndexedFormula { Source = cell };
                            analyzed.Report("Не удалось разобрать формулу. " + ex.Message, true);
                        }
                        if (analyzed.Problem != null || analyzed.Dynamic.Count != 0 || targets.Matches(analyzed.References)) hits.Add(analyzed);
                    }
                    return hits;
                }, token);
                analysis+=step.Elapsed.TotalMilliseconds; step.Restart();
                await checkpoint(); token.ThrowIfCancellationRequested();
                var slice = Stopwatch.StartNew();
                var toNormalize = targets.IsSingleCell ? null : new List<FormulaCell>();
                for (int i = 0, confirmedUntil = -1; i < candidates.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    if (slice.ElapsedMilliseconds >= 12) { await Dispatcher.Yield(DispatcherPriority.Background); await checkpoint(); slice.Restart(); }
                    var candidate = candidates[i];
                    // Formula2 also returns literal text. Verify hits before treating =text
                    // as a formula, or evaluating a computed address from it.
                    if (i > confirmedUntil && !candidate.Source.ConfirmedFormula)
                    {
                        try
                        {
                            confirmedUntil = ConfirmRun(candidates, i);
                            if (confirmedUntil < i) continue;
                        }
                        catch (COMException ex)
                        {
                            result.Warn(candidate.Source.Cell.Location, "Не удалось проверить наличие формулы. " + ex.Message);
                            continue;
                        }
                    }
                    foreach (var dynamic in candidate.Dynamic)
                    {
                        resolving(true);
                        try { ResolveDynamic(candidate, dynamic, _evaluation); }
                        finally { resolving(false); }
                    }
                    var hit = targets.Matches(candidate.References);
                    result.Report(candidate.Source.Cell, candidate.Problem, hit, candidate.MayHideReferences);
                    if (hit)
                    {
                        result.Cells.Add(candidate.Source.Cell);
                        toNormalize?.Add(candidate.Source);
                    }
                }
                if (toNormalize != null && toNormalize.Count != 0)
                {
                    await Task.Run(() =>
                    {
                        foreach (var source in toNormalize)
                        {
                            token.ThrowIfCancellationRequested();
                            var cell = source.Cell;
                            try { result.Templates[cell] = parser.NormalizeR1C1(source.Formula, cell.Row, cell.Col); }
                            catch (Exception ex) when (ex is ArgumentException || ex is InvalidOperationException || ex is FormatException)
                            { result.Templates[cell] = "!unparsed:" + source.Formula; }
                        }
                    }, token);
                }
                verification+=step.Elapsed.TotalMilliseconds; result.Scanned += cells.Count; progress(result.Scanned);readSlice.Restart();
            }
        }
        // A vertical copy-down can produce thousands of consecutive hits.
        // Confirm a rectangular prefix in one HasFormula call. Halve a mixed
        // block until a homogeneous prefix or an individual cell is reached.
        private int ConfirmRun(List<IndexedFormula> candidates, int first)
        {
            var start = candidates[first].Source.Cell;
            bool IsNext(int offset, int row, int col)
            {
                if (first + offset >= candidates.Count) return false;
                var cell = candidates[first + offset].Source.Cell;
                return cell.Row == start.Row + row && cell.Col == start.Col + col &&
                    cell.Book == start.Book && cell.Sheet == start.Sheet;
            }
            int width = 1, height = 1;
            while (width < 256 && IsNext(width, 0, width)) width++;
            while ((height + 1) * width <= 256)
            {
                int col = 0;
                while (col < width && IsNext(height * width + col, height, col)) col++;
                if (col != width) break;
                height++;
            }
            while (true)
            {
                var range = _excel.Range(new RangeRef(start.Book, start.Sheet, start.Row, start.Col,
                    start.Row + height - 1, start.Col + width - 1));
                try
                {
                    if (range.HasFormula is bool has) return has ? first + width * height - 1 : first - 1;
                    if (height > 1) height /= 2;
                    else if (width > 1) width /= 2;
                    else return first - 1;
                }
                finally { Com.Release(range); }
            }
        }

        internal static void ResolveDynamic(IndexedFormula formula, Expr node, EvaluationService evaluation)
        {
            try
            {
                if (MetadataResolver.IsConditionalRange(node))
                {
                    var criteria = evaluation.Evaluate(node.Children[0], formula.Source.Cell, false);
                    var output = evaluation.Evaluate(node.Children[2], formula.Source.Cell, false);
                    if (criteria.Available && output.Available && criteria.Ranges.Count == 1 && output.Ranges.Count == 1)
                        MetadataResolver.AddConditionalOutput(formula, criteria.Ranges[0], output.Ranges[0]);
                    else formula.Report(node.Name + " — " + (criteria.Problem ?? output.Problem ?? "Не удалось определить диапазон результата"), true);
                    return;
                }
                var value = evaluation.Evaluate(node, formula.Source.Cell, false);
                formula.References.AddRange(value.Ranges);
                if (value.Ranges.Count == 0 || value.Problem != null)
                    formula.Report(node.Name + " — " + (value.Problem ?? "Не удалось разрешить вычисляемую ссылку"), true);
            }
            catch (Exception ex) when (ex is COMException || ex is ArgumentException || ex is InvalidOperationException || ex is FormatException || ex is InvalidCastException || ex is OverflowException)
            { formula.Report(node.Name + " — " + ex.Message, true); }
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
