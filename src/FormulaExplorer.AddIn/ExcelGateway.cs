using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    internal static class Com
    {
        public static void Release(object? o) { if (o != null && Marshal.IsComObject(o)) try { Marshal.ReleaseComObject(o); } catch (InvalidComObjectException) { } }
        public static bool MissingMember(COMException error) => error.ErrorCode == unchecked((int)0x80020003) || error.ErrorCode == unchecked((int)0x80020006);
    }
    internal sealed class CellSnapshot
    {
        public CellRef Cell = null!;
        public string Formula = "";
        public object? Value;
        public string Text = "";
        public string NumberFormat = "General";
    }
    internal sealed class ViewOrigin : IDisposable
    {
        public CellRef Cell = null!;
        public List<RangeRef> Ranges = new List<RangeRef>();
        // Excel keeps these two ranges in sync with renames and inserted rows.
        // Never pass them to a worker thread or retain them after the trace closes.
        internal Excel.Range? SelectionAnchor, ActiveAnchor;
        public int ScrollRow, ScrollColumn;
        public int WindowHwnd;
        public int ActivePane;
        public int[] PaneRows = Array.Empty<int>(), PaneColumns = Array.Empty<int>();
        public void Dispose()
        {
            Com.Release(ActiveAnchor); ActiveAnchor = null;
            Com.Release(SelectionAnchor); SelectionAnchor = null;
        }
    }
    internal sealed class ExcelGateway
    {
        public Excel.Application App { get; }
        private readonly int _thread = Thread.CurrentThread.ManagedThreadId;
        public long MutationRevision { get; private set; }
        public long EditRevision { get; private set; }
        public void NotifyMutation(bool calculationOnly = false) { MutationRevision++; if (!calculationOnly) EditRevision++; }
        public ExcelGateway(Excel.Application app) { App = app; }
        public void AssertThread() { if (Thread.CurrentThread.ManagedThreadId != _thread) throw new InvalidOperationException("Excel COM must stay on its owning STA thread."); }
        public bool Ready { get { AssertThread(); try { return App.Ready && App.Interactive && App.CalculationState == Excel.XlCalculationState.xlDone; } catch (COMException) { return false; } } }
        public CellRef ActiveCell()
        {
            AssertThread();
            var r = App.ActiveCell ?? throw new InvalidOperationException("Выберите ячейку на листе.");
            try { return Ref(r).First; } finally { Com.Release(r); }
        }
        public RangeRef Selection()
        {
            AssertThread(); var selected = App.Selection as Excel.Range;
            if (selected == null) throw new InvalidOperationException("Выберите ячейку или прямоугольный диапазон.");
            try
            {
                var areas = selected.Areas;
                try { if (areas.Count != 1) throw new InvalidOperationException("Нужен один прямоугольный диапазон."); }
                finally { Com.Release(areas); }
                return Ref(selected);
            }
            finally { Com.Release(selected); }
        }
        public RangeRef Ref(Excel.Range range)
        {
            var sheet = (Excel.Worksheet)range.Worksheet; var book = (Excel.Workbook)sheet.Parent;
            try { return Bounds(range, book.FullName, sheet.Name); }
            finally { Com.Release(book); Com.Release(sheet); }
        }
        private static RangeRef Bounds(Excel.Range range, string book, string sheet)
        {
            int row = range.Row, column = range.Column;
            var rows = range.Rows;
            try
            {
                var columns = range.Columns;
                try { return new RangeRef(book, sheet, row, column, row + rows.Count - 1, column + columns.Count - 1); }
                finally { Com.Release(columns); }
            }
            finally { Com.Release(rows); }
        }
        public Excel.Range SpecialCellsReadOnly(Excel.Range range, Excel.XlCellType type)
        {
            AssertThread(); var sheet = range.Worksheet; var book = (Excel.Workbook)sheet.Parent;
            var saved = book.Saved; var revision = MutationRevision;
            try { return range.SpecialCells(type); }
            finally
            {
                // Excel 16 marks a workbook dirty when SpecialCells constructs its result.
                // This operation only reads. Preserve an already-dirty workbook and never
                // restore Saved if Excel reported an edit, structural change or calculation.
                try { if (saved && revision == MutationRevision && !book.Saved) book.Saved = true; }
                finally { Com.Release(book); Com.Release(sheet); }
            }
        }
        public Excel.Workbook Book(string id)
        {
            AssertThread(); var books = App.Workbooks;
            try { for (var i = 1; i <= books.Count; i++) { var b = books[i]; if (StringComparer.OrdinalIgnoreCase.Equals(b.FullName, id) || StringComparer.OrdinalIgnoreCase.Equals(b.Name, id)) return b; Com.Release(b); } }
            finally { Com.Release(books); }
            throw new InvalidOperationException("Книга закрыта: " + id);
        }
        public Excel.Worksheet Sheet(string book, string sheet)
        { var b = Book(book); try { return (Excel.Worksheet)b.Worksheets[sheet]; } finally { Com.Release(b); } }
        public Excel.Range Range(RangeRef reference)
        { var sheet = Sheet(reference.Book, reference.Sheet); try { return sheet.Range[reference.Address]; } finally { Com.Release(sheet); } }
        public CellSnapshot Read(CellRef cell)
        {
            AssertThread(); var r = Range(cell.AsRange());
            try
            {
                var value = r.Value2;
                return new CellSnapshot
                {
                    Cell = cell, Formula = r.HasFormula is bool hasFormula && hasFormula ? GetFormula(r) as string ?? "" : "",
                    Value = value, Text = Convert.ToString(r.Text, CultureInfo.CurrentCulture) ?? "",
                    NumberFormat = value is double ? r.NumberFormat as string ?? "General" : "General"
                };
            }
            finally { Com.Release(r); }
        }
        public object? Value(RangeRef reference)
        { var r = Range(reference); try { return r.Value2; } finally { Com.Release(r); } }
        public static object GetFormula(Excel.Range range)
        { try { return ((dynamic)range).Formula2; } catch (COMException) { return range.Formula; } catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return range.Formula; } }
        public static object GetR1C1(Excel.Range range)
        { try { return ((dynamic)range).Formula2R1C1; } catch (COMException) { return range.FormulaR1C1; } catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return range.FormulaR1C1; } }
        public static object? At(object? data, int row, int col)
        { if (data is Array a) return a.GetValue(a.GetLowerBound(0) + row, a.GetLowerBound(1) + col); return row == 0 && col == 0 ? data : null; }
        public static void PutFormula(Excel.Range range, object data)
        { try { ((dynamic)range).Formula2 = data; } catch (COMException e) when (Com.MissingMember(e)) { range.Formula = data; } catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { range.Formula = data; } }
        public ViewOrigin CaptureView()
        {
            AssertThread();
            var window=App.ActiveWindow;
            var origin = new ViewOrigin();
            try
            {
                origin.SelectionAnchor = App.Selection as Excel.Range
                    ?? throw new InvalidOperationException("Выберите ячейку или диапазон ячеек.");
                origin.ActiveAnchor = App.ActiveCell;
                UpdateOrigin(origin);
                origin.ScrollRow=window.ScrollRow;origin.ScrollColumn=window.ScrollColumn;origin.WindowHwnd=window.Hwnd;
                var active=window.ActivePane;try{origin.ActivePane=active.Index;}finally{Com.Release(active);}
                var panes=window.Panes;try{origin.PaneRows=new int[panes.Count];origin.PaneColumns=new int[panes.Count];for(var i=1;i<=panes.Count;i++){var pane=panes[i];try{origin.PaneRows[i-1]=pane.ScrollRow;origin.PaneColumns[i-1]=pane.ScrollColumn;}finally{Com.Release(pane);}}}finally{Com.Release(panes);}
                return origin;
            }
            catch { origin.Dispose(); throw; }
            finally { Com.Release(window); }
        }
        internal void UpdateOrigin(ViewOrigin origin)
        {
            if (origin.ActiveAnchor == null || origin.SelectionAnchor == null) return;
            var cell = Ref(origin.ActiveAnchor).First;
            var ranges = new List<RangeRef>();
            var areas = origin.SelectionAnchor.Areas;
            try
            {
                int count = areas.Count;
                if (count == 1) ranges.Add(Bounds(origin.SelectionAnchor, cell.Book, cell.Sheet));
                else for (int i = 1; i <= count; i++)
                {
                    var area = areas[i];
                    try { ranges.Add(Bounds(area, cell.Book, cell.Sheet)); }
                    finally { Com.Release(area); }
                }
            }
            finally { Com.Release(areas); }
            if (ranges.Count == 0) return;
            origin.Cell = cell;
            origin.Ranges = ranges;
        }
        public bool IsOriginSheet(ViewOrigin origin)
        {
            AssertThread();
            try
            {
                var first = origin.ActiveAnchor == null ? origin.Cell.AsRange() : Ref(origin.ActiveAnchor);
                var current = ActiveCell();
                return first.SameSheet(current.Book, current.Sheet);
            }
            catch (COMException) { return false; }
            catch (InvalidOperationException) { return false; }
        }
        public bool Navigate(RangeRef reference, bool centerVertically = false) => Navigate(new[] { reference }, centerVertically);
        public bool Navigate(IReadOnlyList<RangeRef> references, bool centerVertically = false)
        {
            if (references.Count == 0) return false;
            var reference = references[0];
            AssertThread(); var sheet = Sheet(reference.Book, reference.Sheet);
            try
            {
                if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) return false;
                var active = ActiveCell();
                if (!reference.SameSheet(active.Book, active.Sheet))
                { var book = (Excel.Workbook)sheet.Parent; try { if (!StringComparer.OrdinalIgnoreCase.Equals(active.Book, reference.Book)) book.Activate(); } finally { Com.Release(book); } sheet.Activate(); }
                // Scroll=false lets Excel reveal an offscreen target minimally. Never align
                // an already-visible cell with the top-left corner of the grid.
                var range = NavigationRange(sheet, references);
                try
                {
                    App.Goto(range, false);
                    if (centerVertically)
                    {
                        var first = references.Count == 1 ? range : sheet.Range[reference.Address];
                        try { CenterVertically(sheet, first); }
                        finally { if (references.Count != 1) Com.Release(first); }
                    }
                }
                finally { Com.Release(range); }
                return true;
            }
            finally { Com.Release(sheet); }
        }
        private Excel.Range BatchRange(Excel.Worksheet sheet, string addresses)
        {
            try { return sheet.Range[addresses]; }
            catch (COMException) when (addresses.Contains(","))
            {
                var separator = Convert.ToString(App.International[Excel.XlApplicationInternational.xlListSeparator]);
                if (string.IsNullOrEmpty(separator) || separator == ",") throw;
                return sheet.Range[addresses.Replace(",", separator)];
            }
        }
        private Excel.Range NavigationRange(Excel.Worksheet sheet, IReadOnlyList<RangeRef> references)
        {
            var first = references[0];
            if (references.Count == 1) return sheet.Range[first.Address];
            // Small unions are common for arithmetic operands. App.Union does
            // not depend on Excel's regional list separator.
            if (references.Count == 2 && references[1].SameSheet(first.Book, first.Sheet))
            {
                var a = sheet.Range[first.Address];
                try
                {
                    var b = sheet.Range[references[1].Address];
                    try { return App.Union(a, b); }
                    finally { Com.Release(b); }
                }
                finally { Com.Release(a); }
            }
            // Worksheet.Range limits each address string to 255 characters.
            // Combine short batches pairwise to avoid a growing Union on every cell.
            var parts = new List<Excel.Range>();
            try
            {
                string batch = "";
                foreach (var target in references)
                {
                    if (!target.SameSheet(first.Book, first.Sheet)) continue;
                    string address = target.Address;
                    if (batch.Length + 1 + address.Length > 250)
                    { parts.Add(BatchRange(sheet, batch)); batch = ""; }
                    batch = batch.Length == 0 ? address : batch + "," + address;
                }
                parts.Add(BatchRange(sheet, batch));
                while (parts.Count > 1)
                {
                    var merged = new List<Excel.Range>();
                    try
                    {
                        int i = 0;
                        for (; i + 1 < parts.Count; i += 2) merged.Add(App.Union(parts[i], parts[i + 1]));
                        if (i < parts.Count) { merged.Add(parts[i]); parts.RemoveAt(i); }
                    }
                    catch { foreach (var item in merged) Com.Release(item); throw; }
                    foreach (var part in parts) Com.Release(part);
                    parts = merged;
                }
                var result = parts[0]; parts.Clear(); return result;
            }
            finally { foreach (var part in parts) Com.Release(part); }
        }
        private void CenterVertically(Excel.Worksheet sheet, Excel.Range target)
        {
            var window=App.ActiveWindow;if(window==null)return;
            try
            {
                var frozenRows=window.FreezePanes?(int)window.SplitRow:0;
                if(target.Row<=frozenRows)return;
                var pane=window.ActivePane;
                try
                {
                    var visible=pane.VisibleRange;double height;
                    try{height=Convert.ToDouble(visible.Height);}finally{Com.Release(visible);}
                    if(height<=0)return;
                    // Excel point coordinates exclude hidden rows and reflect variable heights.
                    double Top(int row){var cell=sheet.Range["A"+row];try{return Convert.ToDouble(cell.Top);}finally{Com.Release(cell);}}
                    var targetHeight=Convert.ToDouble(target.Height);var anchorHeight=targetHeight<=height?targetHeight:0;
                    var wanted=Convert.ToDouble(target.Top)+anchorHeight/2-height/2;
                    var low=frozenRows+1;var high=target.Row;
                    while(low<high){var mid=low+(high-low+1)/2;if(Top(mid)<=wanted)low=mid;else high=mid-1;}
                    if(pane.ScrollRow!=low)pane.ScrollRow=low;
                }finally{Com.Release(pane);}
            }finally{Com.Release(window);}
        }
        public void Restore(ViewOrigin origin)
        {
            AssertThread();
            try
            {
                var windows = App.Windows; try { for (var i = 1; i <= windows.Count; i++) { var w = windows[i]; try { if (w.Hwnd == origin.WindowHwnd) { w.Activate(); break; } } finally { Com.Release(w); } } } finally { Com.Release(windows); }
                var selection = origin.SelectionAnchor;
                var activeCell = origin.ActiveAnchor;
                if (selection != null && activeCell != null)
                {
                    var sheet = selection.Worksheet;
                    try { if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible) return; }
                    finally { Com.Release(sheet); }
                    App.Goto(selection, false);
                    activeCell.Activate();
                    var w=App.ActiveWindow;try
                    {
                        w.ScrollRow=origin.ScrollRow;w.ScrollColumn=origin.ScrollColumn;var panes=w.Panes;
                        try
                        {
                            if(panes.Count==origin.PaneRows.Length)
                            {
                                var active=panes[origin.ActivePane];
                                try
                                {
                                    active.Activate(); selection.Select(); activeCell.Activate();
                                    // Split panes share one horizontal and one vertical scrollbar.
                                    // Restore opposite corners while active: inactive Pane setters
                                    // can address the upper-left scrollbar in desktop Excel.
                                    foreach(var i in new[]{1,panes.Count}.Distinct())
                                    {var pane=panes[i];try{pane.Activate();if(pane.ScrollColumn!=origin.PaneColumns[i-1])pane.ScrollColumn=origin.PaneColumns[i-1];if(pane.ScrollRow!=origin.PaneRows[i-1])pane.ScrollRow=origin.PaneRows[i-1];}finally{Com.Release(pane);}}
                                    active.Activate();
                                }finally{Com.Release(active);}
                            }
                        }finally{Com.Release(panes);}
                    }finally{Com.Release(w);}
                }
            }
            catch (COMException ex) { Log.WriteThrottled("Restore view",ex); }
            catch (InvalidOperationException ex) { Log.WriteThrottled("Restore view",ex); }
        }
        public List<BookMetadata> Metadata()
        {
            AssertThread(); var result = new List<BookMetadata>(); var books = App.Workbooks;
            try
            {
                for (var i = 1; i <= books.Count; i++)
                {
                    var book = books[i]; try
                    {
                        if (book.IsAddin) continue;
                        var b = new BookMetadata { Id = book.FullName, Name = book.Name }; var sheets = book.Worksheets;
                        try
                        {
                            for (var j = 1; j <= sheets.Count; j++)
                            {
                                var sheet = (Excel.Worksheet)sheets[j]; try
                                {
                                    b.Sheets.Add(sheet.Name); var tables = sheet.ListObjects;
                                    try
                                    {
                                        for (var t = 1; t <= tables.Count; t++)
                                        {
                                            var table = tables[t]; try
                                            {
                                                var tr = table.Range; TableMetadata meta; try { meta = new TableMetadata { Name = table.Name, Range = Ref(tr), HeaderRows = table.ShowHeaders ? 1 : 0, TotalRows = table.ShowTotals ? 1 : 0 }; } finally { Com.Release(tr); }
                                                var columns = table.ListColumns; try { for (var c = 1; c <= columns.Count; c++) { var column = columns[c]; meta.Columns.Add(column.Name); Com.Release(column); } } finally { Com.Release(columns); }
                                                b.Tables.Add(meta);
                                            }
                                            finally { Com.Release(table); }
                                        }
                                    }
                                    finally { Com.Release(tables); }
                                }
                                finally { Com.Release(sheet); }
                            }
                        }
                        finally { Com.Release(sheets); }
                        var names = book.Names; try
                        {
                            for (var j = 1; j <= names.Count; j++)
                            {
                                var name = names.Item(j); try
                                {
                                    var full = name.Name; var bang = full.LastIndexOf('!');
                                    var n = new NameMetadata { Name = bang >= 0 ? full.Substring(bang + 1) : full, Sheet = bang >= 0 ? full.Substring(0, bang).Trim('\'').Replace("''", "'") : null, Formula = Convert.ToString(name.RefersTo, CultureInfo.InvariantCulture) ?? "", FormulaR1C1 = Convert.ToString(name.RefersToR1C1, CultureInfo.InvariantCulture) };
                                    // Do not Evaluate names here: volatile names and UDFs must not run during metadata reads.
                                    b.Names.Add(n);
                                }
                                catch (COMException) { }
                                finally { Com.Release(name); }
                            }
                        }
                        finally { Com.Release(names); }
                        result.Add(b);
                    }
                    finally { Com.Release(book); }
                }
            }
            finally { Com.Release(books); }
            return result;
        }
        public RangeRef? ContentBounds(string book, string sheetName)
        {
            var sheet = Sheet(book, sheetName); Excel.Range? cells = null, lastRow = null, lastCol = null, firstRow = null, firstCol = null;
            try
            {
                cells = sheet.Cells;
                lastRow = cells.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious, false, false, false);
                if (lastRow == null) return null;
                lastCol = cells.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious, false, false, false);
                firstRow = cells.Find("*", lastRow, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext, false, false, false);
                firstCol = cells.Find("*", lastCol, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlNext, false, false, false);
                return new RangeRef(book, sheetName, firstRow?.Row ?? 1, firstCol?.Column ?? 1, lastRow.Row, lastCol?.Column ?? 1);
            }
            finally { Com.Release(firstCol); Com.Release(firstRow); Com.Release(lastCol); Com.Release(lastRow); Com.Release(cells); Com.Release(sheet); }
        }
        public List<RangeRef> FormulaAreas(RangeRef bounds)
        {
            var r = Range(bounds); Excel.Range? formulas = null; var result = new List<RangeRef>();
            try { try { formulas = SpecialCellsReadOnly(r, Excel.XlCellType.xlCellTypeFormulas); } catch (COMException) { return result; } var areas = formulas.Areas; try { for (var i = 1; i <= areas.Count; i++) { var a = areas[i]; try { var intersection = Ref(a).Intersect(bounds); if (intersection != null) result.Add(intersection); } finally { Com.Release(a); } } } finally { Com.Release(areas); } }
            finally { Com.Release(formulas); Com.Release(r); }
            return result;
        }
        public FormulaAreaCursor OpenFormulaAreas(RangeRef bounds)
        {
            var range = Range(bounds); try
            {
                if (range.HasFormula is bool has && !has) return new FormulaAreaCursor(this, bounds, null);
                return new FormulaAreaCursor(this, bounds, SpecialCellsReadOnly(range, Excel.XlCellType.xlCellTypeFormulas));
            }
            finally { Com.Release(range); }
        }
        public List<FormulaCell> ReadFormulas(RangeRef block, bool readTemplates = true)
        {
            var range = Range(block); try
            {
                var confirmed = false;
                if(!readTemplates) { var has=range.HasFormula; if(has is bool all) { if(!all)return new List<FormulaCell>();confirmed=true; } }
                var formulas = GetFormula(range); var templates = readTemplates ? GetR1C1(range) : null; var result = new List<FormulaCell>();
                for (var row = 0; row <= block.R2 - block.R1; row++) for (var col = 0; col <= block.C2 - block.C1; col++)
                    { var f = At(formulas, row, col) as string; if (f != null && f.StartsWith("=", StringComparison.Ordinal)) result.Add(new FormulaCell(new CellRef(block.Book, block.Sheet, block.R1 + row, block.C1 + col), f, At(templates, row, col) as string ?? f,confirmed)); }
                return result;
            }
            finally { Com.Release(range); }
        }
    }
    internal sealed class FormulaAreaCursor : IDisposable
    {
        private readonly ExcelGateway _excel; private readonly RangeRef _bounds;
        private Excel.Range? _formulas; private Excel.Areas? _areas; private int _next = 1; private readonly int _count;
        public bool Complete => _next > _count;
        public FormulaAreaCursor(ExcelGateway excel, RangeRef bounds, Excel.Range? formulas)
        { _excel = excel; _bounds = bounds; _formulas = formulas; if (formulas != null) { _areas = formulas.Areas; _count = _areas.Count; } }
        public List<RangeRef> Read(int maximum = 64)
        {
            _excel.AssertThread(); var result = new List<RangeRef>(); var end = Math.Min(_count, _next + maximum - 1);
            for (; _next <= end; _next++) { var range = _areas![_next]; try { var clipped = _excel.Ref(range).Intersect(_bounds); if (clipped != null) result.Add(clipped); } finally { Com.Release(range); } }
            return result;
        }
        public void Dispose() { Com.Release(_areas); Com.Release(_formulas); _areas = null; _formulas = null; }
    }
}
