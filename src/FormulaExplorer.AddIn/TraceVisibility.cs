using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    // Held only by an open trace, on Excel's STA. Range anchors follow sheet renames and insertions.
    internal sealed class TraceVisibility
    {
        private enum Axis { Row, Column }
        private readonly ExcelGateway _excel;
        private readonly List<(Axis Axis, Excel.Range Band, List<Excel.Range>? StandardColumns)> _opened =
            new List<(Axis, Excel.Range, List<Excel.Range>?)>();
        internal bool HasPreview => _opened.Count > 0;
        internal TraceVisibility(ExcelGateway excel) { _excel = excel; }

        internal void Reveal(IReadOnlyList<RangeRef> targets)
        {
            if (targets.Count == 0 || !_excel.App.EnableEvents) return;
            var first = targets[0];
            var sheet = _excel.Sheet(first.Book, first.Sheet);
            try
            {
                if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) return;
                // Navigation to a single visible cell is the usual arrow-key operation.
                if (targets.Count == 1 && first.Count == 1)
                {
                    var cell = sheet.Range[first.Address];
                    try
                    {
                        if (Size(cell, Axis.Row) == 0) OpenBlock(sheet, Axis.Row, first.R1, first.R1, Limit(sheet, Axis.Row));
                        if (Size(cell, Axis.Column) == 0) OpenBlock(sheet, Axis.Column, first.C1, first.C1, Limit(sheet, Axis.Column));
                    }
                    finally { Com.Release(cell); }
                    return;
                }

                var here = targets.Where(r => r.SameSheet(first.Book, first.Sheet)).ToList();
                var multiple = new List<(Axis Axis, int Start, int End, int Limit)>();
                foreach (var axis in new[] { Axis.Row, Axis.Column })
                {
                    int limit = Limit(sheet, axis);
                    foreach (var span in RequestedSpans(here, axis, limit))
                    {
                        if (AllHidden(sheet, axis, span.Start, span.End))
                            OpenBlock(sheet, axis, span.Start, span.End, limit);
                        else if (span.Start != span.End)
                            multiple.Add((axis, span.Start, span.End, limit));
                    }
                }
                // Reveal entirely hidden spans first so even an initially hidden perpendicular
                // axis can supply a visible strip for the mixed-span SpecialCells query.
                foreach (var span in multiple) RevealGaps(sheet, span.Axis, span.Start, span.End, span.Limit);
            }
            finally { Com.Release(sheet); }
        }

        private static IEnumerable<(int Start, int End)> RequestedSpans(List<RangeRef> targets, Axis axis, int limit)
        {
            var spans = targets.Select(r => axis == Axis.Row ? (Start: r.R1, End: r.R2) : (Start: r.C1, End: r.C2))
                .Where(s => s.Start <= limit && !(s.Start == 1 && s.End >= limit)).OrderBy(s => s.Start);
            // Whole-row references do not target particular columns, and vice versa.
            int first = 0, last = 0;
            foreach (var span in spans)
            {
                if (first == 0 || span.Start > last + 1)
                {
                    if (first != 0) yield return (first, last);
                    first = span.Start;
                }
                last = Math.Max(last, Math.Min(limit, span.End));
            }
            if (first != 0) yield return (first, last);
        }

        private static int Limit(Excel.Worksheet sheet, Axis axis)
        {
            var dimension = axis == Axis.Row ? sheet.Rows : sheet.Columns;
            try { return dimension.Count; } finally { Com.Release(dimension); }
        }

        private static double Size(Excel.Range range, Axis axis) =>
            Convert.ToDouble(axis == Axis.Row ? range.Height : range.Width);

        private static Excel.Range Strip(Excel.Worksheet sheet, Axis axis, int first, int last, int cross = 1)
        {
            if (axis == Axis.Column)
                return sheet.Range[CellRef.ColumnName(first) + cross + ":" + CellRef.ColumnName(last) + cross];
            var col = CellRef.ColumnName(cross);
            return sheet.Range[col + first + ":" + col + last];
        }

        private static bool AllHidden(Excel.Worksheet sheet, Axis axis, int first, int last)
        {
            // Hidden may describe just the first row/column. Height/Width measures the whole band.
            var strip = Strip(sheet, axis, first, last);
            try { return Size(strip, axis) == 0; } finally { Com.Release(strip); }
        }

        private void RevealGaps(Excel.Worksheet sheet, Axis axis, int first, int last, int limit)
        {
            int cross = FirstVisible(sheet, axis == Axis.Row ? Axis.Column : Axis.Row);
            if (cross == 0) return;
            var cells = Strip(sheet, axis, first, last, cross);
            var runs = new List<(int Start, int End)>();
            try
            {
                var visible = _excel.SpecialCellsReadOnly(cells, Excel.XlCellType.xlCellTypeVisible);
                try
                {
                    var areas = visible.Areas;
                    try
                    {
                        for (int i = 1, count = areas.Count; i <= count; i++)
                        {
                            var area = areas[i];
                            try
                            {
                                int start = axis == Axis.Row ? area.Row : area.Column;
                                var dimension = axis == Axis.Row ? area.Rows : area.Columns;
                                try
                                {
                                    int end = Math.Min(last, start + dimension.Count - 1);
                                    if (end >= first && start <= last) runs.Add((Math.Max(first, start), end));
                                }
                                finally { Com.Release(dimension); }
                            }
                            finally { Com.Release(area); }
                        }
                    }
                    finally { Com.Release(areas); }
                }
                finally { Com.Release(visible); }
            }
            finally { Com.Release(cells); }
            int next = first;
            foreach (var run in runs.OrderBy(r => r.Start))
            {
                if (next < run.Start) OpenBlock(sheet, axis, next, run.Start - 1, limit);
                next = Math.Max(next, run.End + 1);
            }
            if (next <= last) OpenBlock(sheet, axis, next, last, limit);
        }

        private static int FirstVisible(Excel.Worksheet sheet, Axis axis)
        {
            if (!AllHidden(sheet, axis, 1, 1)) return 1;
            int high = Limit(sheet, axis);
            if (AllHidden(sheet, axis, 1, high)) return 0;
            int low = 2;
            while (low < high)
            {
                int mid = low + (high - low) / 2;
                if (AllHidden(sheet, axis, low, mid)) low = mid + 1; else high = mid;
            }
            return low;
        }

        private void OpenBlock(Excel.Worksheet sheet, Axis axis, int first, int last, int limit)
        {
            int start = Boundary(sheet, axis, first, -1, first - 1);
            int end = Boundary(sheet, axis, last, 1, limit - last);
            var strip = Strip(sheet, axis, start, end);
            Excel.Range band;
            try { band = axis == Axis.Row ? strip.EntireRow : strip.EntireColumn; } finally { Com.Release(strip); }
            List<Excel.Range>? standardColumns;
            try { standardColumns = axis == Axis.Column ? StandardColumnAnchors(sheet, start, end) : null; }
            catch { Com.Release(band); throw; }
            var anchor = (axis, band, standardColumns);
            _opened.Add(anchor);
            try
            {
                SetHidden(band, false);
                if (Size(band, axis) == 0) throw new InvalidOperationException(axis == Axis.Row
                    ? "Excel не разрешил показать скрытые строки." : "Excel не разрешил показать скрытые столбцы.");
            }
            catch
            {
                // A failed setter or subsequent workbook notification may already have changed the sheet.
                // Keep the anchor if any part of the block still needs to be put back.
                if (Size(band, axis) == 0)
                {
                    _opened.Remove(anchor); ReleaseColumns(standardColumns); Com.Release(band);
                }
                throw;
            }
        }

        private List<Excel.Range>? StandardColumnAnchors(Excel.Worksheet sheet, int first, int last)
        {
            // Excel materializes the sheet's current default as a fixed width on unhiding.
            // An explicitly fixed column of the same width looks identical even in SpreadsheetML.
            // Read only the column headers both at the original and a different default while
            // the band is still hidden. Only genuine default widths follow both settings.
            var strip = Strip(sheet, Axis.Column, first, last, Limit(sheet, Axis.Row));
            try
            {
                int count = last - first + 1;
                var candidates = ReadDefaultWidths(strip, count);
                if (candidates == null)
                {
                    // Excel can omit column headers in a range that lies both below and to
                    // the right of the data. Its first row still exposes the full column run.
                    var top = Strip(sheet, Axis.Column, first, last);
                    Com.Release(strip);
                    strip = top;
                    candidates = ReadDefaultWidths(strip, count) ?? throw MissingColumnWidths();
                }
                if (!candidates.Contains(true)) return null;
                bool[]? atProbe = null;
                double original = sheet.StandardWidth;
                var app = _excel.App;
                bool repaint = app.ScreenUpdating;
                try
                {
                    if (repaint) app.ScreenUpdating = false;
                    PreserveSaved(sheet, () =>
                    {
                        try
                        {
                            sheet.StandardWidth = original <= 250 ? original + 4 : original - 4;
                            atProbe = ReadDefaultWidths(strip, count) ?? throw MissingColumnWidths();
                        }
                        finally { sheet.StandardWidth = original; }
                    });
                }
                finally { if (repaint) app.ScreenUpdating = true; }
                var columns = new List<Excel.Range>();
                try
                {
                    int i = 0;
                    while (i < candidates.Length)
                    {
                        if (!candidates[i] || !atProbe![i]) { i++; continue; }
                        int start = i++;
                        while (i < candidates.Length && candidates[i] && atProbe[i]) i++;
                        var run = Strip(sheet, Axis.Column, first + start, first + i - 1);
                        try { columns.Add(run.EntireColumn); } finally { Com.Release(run); }
                    }
                    return columns;
                }
                catch { ReleaseColumns(columns); throw; }
            }
            finally { Com.Release(strip); }
        }

        private static Exception MissingColumnWidths() =>
            new InvalidOperationException("Excel не предоставил параметры ширины скрытых столбцов.");

        private static bool[]? ReadDefaultWidths(Excel.Range strip, int count)
        {
            const string ns = "urn:schemas-microsoft-com:office:spreadsheet";
            var xml = (string)strip.get_Value(Excel.XlRangeValueDataType.xlRangeValueXMLSpreadsheet);
            var options = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using (var reader = XmlReader.Create(new StringReader(xml), options))
            {
                var result = new bool[count];
                int next = 0;
                while (reader.Read())
                {
                    if (reader.NamespaceURI != ns || reader.NodeType != XmlNodeType.Element) continue;
                    if (reader.LocalName == "Row") break;
                    if (reader.LocalName != "Column") continue;
                    int first = int.TryParse(reader.GetAttribute("Index", ns), out int index) ? index - 1 : next;
                    int length = int.TryParse(reader.GetAttribute("Span", ns), out int span) ? span + 1 : 1;
                    if (first != next || length < 1 || length > count - first || reader.GetAttribute("Hidden", ns) != "1") break;
                    next += length;
                    if (reader.GetAttribute("Width", ns) == null)
                        for (int i = first; i < next; i++) result[i] = true;
                    if (next == count) return result;
                }
            }
            return null;
        }

        private static void ReleaseColumns(List<Excel.Range>? columns)
        {
            if (columns != null) foreach (var column in columns) Com.Release(column);
        }

        // Testing an entire span prevents a search from jumping past a visible separator into another group.
        private static int Boundary(Excel.Worksheet sheet, Axis axis, int start, int direction, int limit)
        {
            int found = 0, probe = 1;
            bool HiddenThrough(int distance)
            {
                int end = start + direction * distance;
                return AllHidden(sheet, axis, Math.Min(start, end), Math.Max(start, end));
            }
            while (found < limit)
            {
                probe = Math.Min(probe, limit);
                if (!HiddenThrough(probe)) break;
                found = probe;
                probe *= 2;
            }
            int high = Math.Min(limit, probe - 1);
            while (found < high)
            {
                int mid = found + (high - found + 1) / 2;
                if (HiddenThrough(mid)) found = mid; else high = mid - 1;
            }
            return start + direction * found;
        }

        private void SetHidden(Excel.Range band, bool hidden, List<Excel.Range>? standardColumns = null)
        {
            var sheet = band.Worksheet;
            try
            {
                PreserveSaved(sheet, () =>
                {
                    if (standardColumns != null)
                        foreach (var column in standardColumns) column.UseStandardWidth = true;
                    band.Hidden = hidden;
                });
            }
            finally { Com.Release(sheet); }
        }

        private void PreserveSaved(Excel.Worksheet sheet, Action action)
        {
            var book = (Excel.Workbook)sheet.Parent;
            try
            {
                var saved = book.Saved;
                // Changing visibility can synchronously recalculate SUBTOTAL or AGGREGATE.
                // A real data edit during that calculation must keep the workbook dirty.
                var revision = _excel.EditRevision;
                action();
                if (saved && revision == _excel.EditRevision && !book.Saved) book.Saved = true;
            }
            finally { Com.Release(book); }
        }

        private static bool BelongsTo(Excel.Range range, Excel.Workbook book)
        {
            var sheet = range.Worksheet;
            var owner = (Excel.Workbook)sheet.Parent;
            try { return string.Equals(owner.FullName, book.FullName, StringComparison.OrdinalIgnoreCase); }
            finally { Com.Release(owner); Com.Release(sheet); }
        }

        internal bool Restore(Excel.Workbook? book = null)
        {
            Exception? failure = null;
            bool restored = true;
            for (int i = _opened.Count - 1; i >= 0; i--)
            {
                var (axis, band, standardColumns) = _opened[i];
                try
                {
                    if (book != null && !BelongsTo(band, book)) continue;
                    SetHidden(band, true, standardColumns);
                    // Some Excel builds ignore layout writes inside a save event. Keep the
                    // anchor until the change has taken effect, including on a later retry.
                    if (Size(band, axis) != 0) { restored = false; continue; }
                    _opened.RemoveAt(i); ReleaseColumns(standardColumns); Com.Release(band);
                }
                catch (System.Runtime.InteropServices.COMException ex) { failure = ex; }
            }
            if (failure != null) throw failure;
            return restored;
        }
    }
}
