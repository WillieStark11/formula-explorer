using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Threading;
using ExcelDna.Integration;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    internal sealed class CopySnapshot
    {
        public RangeRef Source = null!;
        public object?[,] Values = null!;
        public string?[,] Formulas = null!;
        public uint Sequence;
    }
    internal sealed class ClipboardService : IDisposable
    {
        private readonly ExcelGateway _excel;
        private readonly uint _process;
        private CopySnapshot? _snapshot;
        private CopySnapshot? _pending;
        private readonly DispatcherTimer _expiry;
        private Action? _undo;
        private long _undoRevision;
        private string _undoLabel = "";
        internal string PrivacyState => "copy=" + (_snapshot != null || _pending != null) + ";undo=" + (_undo != null);
        public bool Mutating { get; private set; }
        public ClipboardService(ExcelGateway excel)
        {
            _excel = excel; Native.GetWindowThreadProcessId(new IntPtr(excel.App.Hwnd), out _process);
            _expiry = new DispatcherTimer { Interval = TimeSpan.FromMinutes(5) };
            _expiry.Tick += (s, e) => ClearCopy();
        }
        private void ClearCopy() { _snapshot = null; _pending = null; _expiry.Stop(); }
        public void Forget() { if (Mutating) return; ClearCopy(); _undo = null; _undoLabel = ""; }
        public void PrepareCopy()
        {
            ClearCopy();
            try
            {
                var source = _excel.Selection();
                // Ordinary Copy still works for larger selections; avoid a second, unbounded RAM copy.
                if (source.Count > 100000) return;
                var r = _excel.Range(source); try { ValidateSimple(r, false); _pending = Capture(r, source); _expiry.Start(); } finally { Com.Release(r); }
            }
            catch (Exception e) when (e is COMException || e is InvalidOperationException) { Log.WriteThrottled("Copy", e); }
        }
        public void Copy()
        {
            PrepareCopy(); var selection = _excel.App.Selection as Excel.Range; if (selection == null) return;
            try { selection.Copy(); CommitCopy(); } finally { Com.Release(selection); }
        }
        public void CommitCopy()
        {
            if (_pending == null) return; _pending.Sequence = Native.GetClipboardSequenceNumber(); _snapshot = _pending; _pending = null;
        }
        private CopySnapshot Capture(Excel.Range r, RangeRef source)
        {
            var height = source.R2 - source.R1 + 1; var width = source.C2 - source.C1 + 1; var values = new object?[height, width]; var formulas = new string?[height, width];
            var v = r.Value2; var f = ExcelGateway.GetFormula(r);
            // HasFormula over the entire block can be null; use SpecialCells to distinguish text starting '='.
            var mask = new List<Tuple<int, int, int, int>>(); Excel.Range? formulaCells = null;
            try
            {
                try { formulaCells = _excel.SpecialCellsReadOnly(r, Excel.XlCellType.xlCellTypeFormulas); var areas = formulaCells.Areas; try { for (var i = 1; i <= areas.Count; i++) { var a = areas[i]; try { mask.Add(Tuple.Create(a.Row, a.Column, a.Row + a.Rows.Count - 1, a.Column + a.Columns.Count - 1)); } finally { Com.Release(a); } } } finally { Com.Release(areas); } } catch (COMException) { }
                for (var row = 0; row < height; row++) for (var col = 0; col < width; col++)
                    { values[row, col] = ExcelGateway.At(v, row, col); if (mask.Any(a => source.R1 + row >= a.Item1 && source.R1 + row <= a.Item3 && source.C1 + col >= a.Item2 && source.C1 + col <= a.Item4)) formulas[row, col] = ExcelGateway.At(f, row, col) as string; }
                return new CopySnapshot { Source = source, Values = values, Formulas = formulas };
            }
            finally { Com.Release(formulaCells); }
        }
        public void PasteExact()
        {
            var source = _snapshot; Native.GetWindowThreadProcessId(Native.GetClipboardOwner(), out var owner);
            if (source == null || source.Sequence != Native.GetClipboardSequenceNumber() || owner != _process)
            { ClearCopy(); throw new InvalidOperationException("Скопируйте диапазон обычным Ctrl+C или кнопкой «Копировать». Снимок хранится только в памяти до 5 минут, не более 100 000 ячеек."); }
            var selected = _excel.Selection(); var rows = source.Values.GetLength(0); var cols = source.Values.GetLength(1);
            if (selected.Count != 1 && (selected.R2 - selected.R1 + 1 != rows || selected.C2 - selected.C1 + 1 != cols)) throw new InvalidOperationException("Размер выделения не совпадает с копируемым блоком.");
            if (selected.R1 + rows - 1 > 1048576 || selected.C1 + cols - 1 > 16384) throw new InvalidOperationException("Блок выходит за границы листа.");
            var destination = new RangeRef(selected.Book, selected.Sheet, selected.R1, selected.C1, selected.R1 + rows - 1, selected.C1 + cols - 1); var range = _excel.Range(destination);
            try
            {
                ValidateSimple(range, true); var before = Capture(range, destination); Mutating = true;
                try { Write(range, source); } catch { Write(range, before); throw; }
                _undo = () => { var target = _excel.Range(destination); try { ValidateSimple(target, true); Write(target, before); } finally { Com.Release(target); } };
                RegisterUndo("Отменить Paste Exact Formulas");
                ClearCopy();
            }
            finally { Mutating = false; Com.Release(range); }
        }
        private static void Write(Excel.Range range, CopySnapshot snapshot)
        {
            var rows = snapshot.Values.GetLength(0); var cols = snapshot.Values.GetLength(1); var data = new object?[rows, cols];
            for (var r = 0; r < rows; r++) for (var c = 0; c < cols; c++)
                { var f = snapshot.Formulas[r, c]; var v = snapshot.Values[r, c]; data[r, c] = f != null ? (object)f : ExcelValue.IsError(v) ? new ErrorWrapper(ExcelValue.ErrorCode(v)) : v is string s ? (object)("'" + s) : v; }
            // One COM assignment preserves all destination formats and never adjusts A1 references.
            ExcelGateway.PutFormula(range, data);
        }
        private static void ValidateSimple(Excel.Range range, bool writing)
        {
            if (!(range.MergeCells is bool merged) || merged) throw new InvalidOperationException("Объединённые ячейки не поддерживаются для точной вставки.");
            if (!(range.HasArray is bool hasArray) || hasArray) throw new InvalidOperationException("Сначала выберите обычный диапазон: вставка массивных CSE-формул требует отдельной обработки.");
            try { object spill = ((dynamic)range).HasSpill; if (!(spill is bool bspill) || bspill) throw new InvalidOperationException("Диапазон пересекает разливающуюся формулу. Выберите обычный диапазон."); } catch (COMException e) when (Com.MissingMember(e)) { } catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            if (writing) { var sheet = range.Worksheet; try { if (sheet.ProtectContents && (!(range.Locked is bool locked) || locked)) throw new InvalidOperationException("Целевой диапазон защищён."); } finally { Com.Release(sheet); } }
        }
        public void FormatNumber()
        {
            var target = _excel.Selection(); var range = _excel.Range(target);
            try
            {
                var sheet = range.Worksheet; try { if (sheet.ProtectContents && !sheet.Protection.AllowFormattingCells) throw new InvalidOperationException("Форматирование защищённого листа запрещено."); } finally { Com.Release(sheet); }
                var formats = new List<Tuple<RangeRef, object>>(); CaptureFormats(target, formats);
                Action restore = () => { foreach (var f in formats) { var cell = _excel.Range(f.Item1); try { cell.NumberFormat = f.Item2; } finally { Com.Release(cell); } } };
                Mutating = true; try { range.NumberFormat = "#,##0;(#,##0);\"-\""; } catch { restore(); throw; }
                _undo = restore; RegisterUndo("Отменить формат чисел");
            }
            finally { Mutating = false; Com.Release(range); }
        }
        public void AutoFitColumns()
        {
            var selected=_excel.Selection();var target=selected.Count==1?_excel.ContentBounds(selected.Book,selected.Sheet):selected;
            if(target==null)return;
            var sheet=_excel.Sheet(target.Book,target.Sheet);
            try{if(sheet.ProtectContents && !sheet.Protection.AllowFormattingColumns)throw new InvalidOperationException("Изменение ширины столбцов защищённого листа запрещено.");}finally{Com.Release(sheet);}
            var widths=new List<Tuple<RangeRef,double,bool>>();
            CaptureWidths(new RangeRef(target.Book,target.Sheet,1,target.C1,1048576,target.C2),widths);
            Action restore=()=>{foreach(var item in widths){var columns=WholeColumns(item.Item1);try{columns.ColumnWidth=item.Item2;columns.Hidden=item.Item3;}finally{Com.Release(columns);}}};
            var range=_excel.Range(target);Mutating=true;
            try
            {
                try
                {
                    var columns=range.Columns;try{columns.AutoFit();}finally{Com.Release(columns);}
                    // AutoFit must not reveal columns hidden by the user or an outline.
                    foreach(var item in widths.Where(w=>w.Item3)){var hiddenColumns=WholeColumns(item.Item1);try{hiddenColumns.Hidden=true;}finally{Com.Release(hiddenColumns);}}
                }catch{restore();throw;}
                _undo=restore;RegisterUndo("Отменить автоширину столбцов");
            }finally{Mutating=false;Com.Release(range);}
        }
        private Excel.Range WholeColumns(RangeRef target) { var range=_excel.Range(target);try{return range.EntireColumn;}finally{Com.Release(range);} }
        private void CaptureWidths(RangeRef target,List<Tuple<RangeRef,double,bool>> widths)
        {
            var columns=WholeColumns(target);object width,hidden;
            try{width=columns.ColumnWidth;hidden=columns.Hidden;}finally{Com.Release(columns);}
            if(width!=null && width!=DBNull.Value && hidden is bool h){widths.Add(Tuple.Create(target,Convert.ToDouble(width),h));return;}
            if(target.C1==target.C2)throw new InvalidOperationException("Не удалось сохранить исходную ширину столбца.");
            var middle=target.C1+(target.C2-target.C1)/2;
            CaptureWidths(new RangeRef(target.Book,target.Sheet,1,target.C1,1048576,middle),widths);
            CaptureWidths(new RangeRef(target.Book,target.Sheet,1,middle+1,1048576,target.C2),widths);
        }
        private void CaptureFormats(RangeRef target, List<Tuple<RangeRef, object>> formats)
        {
            // Recursively retain uniform rectangles. A whole column with a few format
            // changes needs logarithmic COM reads instead of one call per cell.
            var range = _excel.Range(target); object common; try { common = range.NumberFormat; } finally { Com.Release(range); }
            if (common != null) { formats.Add(Tuple.Create(target, common)); return; }
            if (formats.Count > 100000) throw new InvalidOperationException("Слишком много разных областей оформления для одной отменяемой операции.");
            if (target.R2 - target.R1 >= target.C2 - target.C1 && target.R2 > target.R1)
            { var middle = (target.R1 + target.R2) / 2; CaptureFormats(new RangeRef(target.Book, target.Sheet, target.R1, target.C1, middle, target.C2), formats); CaptureFormats(new RangeRef(target.Book, target.Sheet, middle + 1, target.C1, target.R2, target.C2), formats); }
            else if (target.C2 > target.C1)
            { var middle = (target.C1 + target.C2) / 2; CaptureFormats(new RangeRef(target.Book, target.Sheet, target.R1, target.C1, target.R2, middle), formats); CaptureFormats(new RangeRef(target.Book, target.Sheet, target.R1, middle + 1, target.R2, target.C2), formats); }
            else throw new InvalidOperationException("Не удалось сохранить исходный числовой формат.");
        }
        private void RegisterUndo(string label) { _undoLabel=label;_undoRevision=_excel.MutationRevision;RestoreUndoRegistration(); }
        public void RestoreUndoRegistration()
        {
            if(_undo==null)return;
            if(_undoRevision!=_excel.MutationRevision){_undo=null;return;}
            _excel.App.OnUndo(_undoLabel,"FormulaExplorer_Undo");
        }
        public void Undo() { var undo = _undo; if (undo == null) return; Mutating = true; try { undo(); _undo = null; } finally { Mutating = false; } }
        public void Dispose() { ClearCopy(); _undo = null; }
    }
}
