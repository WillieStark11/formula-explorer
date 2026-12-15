using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows.Threading;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    internal sealed class FilterPage
    {
        public List<RangeRef> Ranges = new List<RangeRef>();
        public long NextOffset;
        public bool HasMore;
    }

    // Only the requested page is materialized. Whole-column criteria never allocate
    // a million COM cells or a million tree nodes, and yield between bounded reads.
    internal sealed class FilterPageSource
    {
        private readonly ExcelGateway _excel;
        private readonly List<Tuple<RangeRef, object?>> _filters;
        private readonly RangeRef _output;
        private readonly bool _numericOnly;
        public FilterPageSource(ExcelGateway excel, List<Tuple<RangeRef, object?>> filters, RangeRef output, bool numericOnly = false)
        { _excel = excel; _filters = filters; _output = output; _numericOnly = numericOnly; }

        internal static void ApplyNumericFilter(bool[] mask, object? values, int width)
        {
            // SUMIF(S) / AVERAGEIF(S) ignore blank and text output cells.
            // Zero contributes, and an error in a matching cell propagates.
            for (var i = 0; i < mask.Length; i++)
            {
                if (!mask[i]) continue;
                var value = ExcelGateway.At(values, i / width, i % width);
                mask[i] = value is double || ExcelValue.IsError(value);
            }
        }

        public async Task<FilterPage> Read(long offset)
        {
            var page = new FilterPage(); var width = _output.C2 - _output.C1 + 1; var end = Math.Min(_output.Count, offset + 32768);
            while (offset < end && page.Ranges.Count < 200)
            {
                var row = (int)(offset / width); var col = (int)(offset % width);
                var cols = Math.Min(2048, width - col); var rows = col == 0 && cols == width ? Math.Min(2048 / width, _output.R2 - _output.R1 + 1 - row) : 1;
                var count = (int)Math.Min((long)rows * cols, end - offset); if (count < rows * cols) { rows = 1; cols = count = Math.Min(cols, count); }
                var mask = new bool[count]; for (var i = 0; i < count; i++) mask[i] = true;
                object? outputValues = null;
                foreach (var filter in _filters)
                {
                    var r = filter.Item1; var block = new RangeRef(r.Book, r.Sheet, r.R1 + row, r.C1 + col, r.R1 + row + rows - 1, r.C1 + col + cols - 1);
                    var values = _excel.Value(block);
                    if (_numericOnly && r.Equals(_output)) outputValues = values;
                    for (var i = 0; i < count; i++) if (mask[i]) mask[i] = CriteriaMatcher.Matches(ExcelGateway.At(values, i / cols, i % cols), filter.Item2);
                }
                if (_numericOnly && Array.IndexOf(mask, true) >= 0)
                {
                    var block = new RangeRef(_output.Book, _output.Sheet, _output.R1 + row, _output.C1 + col, _output.R1 + row + rows - 1, _output.C1 + col + cols - 1);
                    ApplyNumericFilter(mask, outputValues ?? _excel.Value(block), cols);
                }
                for (var i = 0; i < count; i++)
                {
                    var position = offset + i; var rr = _output.R1 + (int)(position / width); var cc = _output.C1 + (int)(position % width);
                    if (mask[i])
                    {
                        var last = page.Ranges.Count == 0 ? null : page.Ranges[page.Ranges.Count - 1];
                        if (last != null && last.R1 == rr && last.R2 == rr && last.C2 + 1 == cc)
                            page.Ranges[page.Ranges.Count - 1] = new RangeRef(last.Book, last.Sheet, rr, last.C1, rr, cc);
                        else if (last != null && width == 1 && last.R2 + 1 == rr)
                            page.Ranges[page.Ranges.Count - 1] = new RangeRef(last.Book, last.Sheet, last.R1, cc, rr, cc);
                        else
                        {
                            if (page.Ranges.Count == 200) { page.NextOffset = position; page.HasMore = true; return page; }
                            page.Ranges.Add(new RangeRef(_output.Book, _output.Sheet, rr, cc, rr, cc));
                        }
                    }
                }
                offset += count; await Dispatcher.Yield(DispatcherPriority.Background);
            }
            page.NextOffset = offset; page.HasMore = offset < _output.Count; return page;
        }
    }
}
