using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;

internal static class HiddenRowsComparison
{
    internal static Excel.Workbook Open(Excel.Application app, string artifacts)
    {
        var path = Path.Combine(artifacts, "FormulaExplorer-HiddenRows.xlsx");
        if (File.Exists(path)) return app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
        var book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        sheet.Name = "Строки";
        sheet.Range["A1:E1"].Merge();
        sheet.Range["A1"].Value2 = "Трейсинг скрытых строк";
        sheet.Range["A1:E1"].Interior.Color = 0x593317;
        sheet.Range["A1:E1"].Font.Color = 0xffffff;
        sheet.Range["A1:E1"].Font.Bold = true;
        sheet.Range["A:A"].ColumnWidth = 31; sheet.Range["B:B"].ColumnWidth = 14;
        sheet.Range["D:D"].ColumnWidth = 48; sheet.Range["E:E"].ColumnWidth = 14;
        sheet.Range["A3:B3"].Value2 = new object[,] { { "Строка", "Значение" } };
        sheet.Range["D3:E3"].Value2 = new object[,] { { "Пример · выберите результат справа", "Результат" } };
        for (int row = 4; row <= 36; row++)
        {
            sheet.Range["A" + row].Value2 = "Строка " + row;
            sheet.Range["B" + row].Value2 = (double)row;
        }
        sheet.Range["D4:D7"].Value2 = new object[,] { { "Скрыта вручную × внутри группы" }, { "Вложенная группа × видимая строка" }, { "Диапазон внутри группы" }, { "Источник для поиска скрытой зависимой" } };
        sheet.Range["E4"].Formula = "=B8*B15";
        sheet.Range["E5"].Formula = "=B24*B5";
        sheet.Range["E6"].Formula = "=SUM(B14:B16)";
        sheet.Range["E7"].Value2 = 3d; sheet.Range["C24"].Formula = "=E7*2";
        sheet.Range["E4:E7"].Interior.Color = 0xDCEFE3;
        sheet.Range["A8"].Value2 = "Скрыта вручную"; sheet.Range["A15"].Value2 = "Группа 13–17";
        sheet.Range["A24"].Value2 = "Вложенная группа 23–25";
        sheet.Outline.SummaryRow = Excel.XlSummaryRow.xlSummaryBelow;
        sheet.Range["13:17"].Rows.Group();
        sheet.Range["21:29"].Rows.Group(); sheet.Range["23:25"].Rows.Group();
        sheet.Range["33:35"].Rows.Group();
        sheet.Outline.ShowLevels(RowLevels: 1);
        sheet.Range["8:9"].EntireRow.Hidden = true;
        sheet.Range["E4"].Select(); app.ActiveWindow.ScrollColumn = 1; app.ActiveWindow.ScrollRow = 1;
        book.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
        return book;
    }

    internal static string Hidden(Excel.Worksheet sheet)
    {
        return string.Join(",", Enumerable.Range(5, 32).Where(i => (bool)sheet.Range["A" + i].EntireRow.Hidden));
    }

    internal static void Observe(Excel.Application app, Excel.Workbook book, string artifacts)
    {
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        var command = Path.Combine(artifacts, "hidden-observe-command.txt");
        if (File.Exists(command)) File.Delete(command);
        var clock = Stopwatch.StartNew(); string previous = "";
        Console.WriteLine("READY " + book.Name + " HWND " + app.Hwnd);
        while (clock.Elapsed.TotalMinutes < 18)
        {
            System.Windows.Forms.Application.DoEvents(); Thread.Sleep(150);
            try
            {
                if (File.Exists(command))
                {
                    var target = File.ReadAllText(command).Trim(); File.Delete(command);
                    if (target == "stop") break;
                    if (target == "E4" || target == "E5" || target == "E6" || target == "E7") sheet.Range[target].Select();
                }
                var state = app.ActiveCell.Address + " hidden=" + Hidden(sheet);
                if (state != previous) { Console.WriteLine(state); previous = state; }
            }
            catch (COMException) { }
        }
    }

    private static string Layout(string filename)
    {
        using (var stream = new FileStream(filename, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        using (var xml = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            return string.Join(" ", XDocument.Load(xml).Descendants(ns + "row").Select(row =>
                string.Join("/", new[]{"r","hidden","outlineLevel","collapsed","ht","customHeight"}.Select(a => (string?)row.Attribute(a) ?? ""))));
        }
    }

    internal static void Check(Excel.Application app, Excel.Workbook book)
    {
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        sheet.Range["A8"].EntireRow.Hidden = false;
        sheet.Range["A8"].RowHeight = 29.25d;
        sheet.Range["A8"].EntireRow.Hidden = true;
        var baseline = Hidden(sheet);
        Console.WriteLine("Initial hidden rows " + baseline);
        book.Save();
        var layout = Layout(book.FullName);
        var failures = new System.Collections.Generic.List<string>();
        void Wait(Func<bool> ready, string condition)
        {
            var clock = Stopwatch.StartNew();
            while (clock.Elapsed.TotalSeconds < 12)
            {
                try { if (ready()) return; } catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A)) { }
                Thread.Sleep(45);
            }
            throw new Exception(condition + " · " + app.Run("FormulaExplorer_TraceState") + " · active " + app.ActiveCell.Address + " · hidden " + Hidden(sheet));
        }
        void Require(bool ok, string description)
        {
            if (!ok) failures.Add(description);
            Console.WriteLine((ok ? "PASS " : "MISMATCH ") + description);
        }
        void OpenTrace(string address, bool dependents = false)
        {
            sheet.Activate(); sheet.Range[address].Select(); app.Run(dependents ? "FormulaExplorer_Dependents" : "FormulaExplorer_Precedents");
            Wait(() => ((string)app.Run("FormulaExplorer_TraceState")).Contains(";1:") &&
                ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True"), "open " + address);
        }
        void Key(int key) => app.Run("FormulaExplorer_TraceKey", key);
        void DownTo(string cell)
        { Key(40); Wait(() => app.ActiveCell.Address[false,false] == cell && !(bool)sheet.Range[cell].EntireRow.Hidden, "navigate to " + cell); }
        void Close(int key)
        { Key(key); Wait(() => (string)app.Run("FormulaExplorer_TraceState") == "closed", "close trace"); Require(Hidden(sheet) == baseline, "initial row visibility restored"); }
        Require(book.Saved, "synthetic copy saved before tracing");
        OpenTrace("E4"); DownTo("B8");
        Require(!(bool)sheet.Range["A9:A9"].EntireRow.Hidden && (bool)sheet.Range["A15:A15"].EntireRow.Hidden, "only manual block 8–9 opens");
        DownTo("B15");
        Require(Equals(sheet.Range["A13:A17"].EntireRow.Hidden, false) && Equals(sheet.Range["A8:A9"].EntireRow.Hidden, false)
            && Equals(sheet.Range["A33:A35"].EntireRow.Hidden, true), "manual and grouped blocks visible together, unrelated group collapsed");
        Require(book.Saved, "navigation preserves clean workbook");
        sheet.Range["F11"].Value2 = "standard-save";
        ((dynamic)app).CommandBars.ExecuteMso("FileSave");
        Wait(() => book.Saved && Hidden(sheet) == baseline, "standard save restores visited blocks");
        Require(Layout(book.FullName) == layout && SavedMarker(book.FullName), "native Save writes the edit and original outline");
        Close(27); Require(app.ActiveCell.Address[false,false] == "E4", "Esc returns to E4");
        OpenTrace("E5"); DownTo("B24");
        Require(Equals(sheet.Range["A21:A29"].EntireRow.Hidden, false) && Equals(sheet.Range["A33:A35"].EntireRow.Hidden, true), "nested blocks opened selectively");
        Close(13); Require(app.ActiveCell.Address[false,false] == "B24", "Enter retains last address");
        OpenTrace("E4"); DownTo("B8");
        app.Run("DepthTest_TraceView", "close");
        Wait(() => (string)app.Run("FormulaExplorer_TraceState") == "closed", "window close");
        Require(Hidden(sheet) == baseline && app.ActiveCell.Address[false,false] == "B8", "window close restores rows and retains the inspected address");
        OpenTrace("E7", true); DownTo("C24"); Close(27);
        OpenTrace("E4"); DownTo("B8");
        try { book.Save(); } catch (COMException) { }
        Wait(() => Hidden(sheet) == baseline, "automation save releases temporary rows");
        book.Save(); Require(Layout(book.FullName) == layout, "automation save preserves original outline"); Close(27);
        OpenTrace("E6"); Key(40); Key(39); Wait(() => ((string)app.Run("FormulaExplorer_TraceState")).Contains(";2:"), "expand SUM");
        Key(40); Wait(() => Equals(sheet.Range["A13:A17"].EntireRow.Hidden, false), "hidden range B14:B16"); Close(27);
        var other = (Excel.Worksheet)book.Worksheets.Add(After: sheet);
        other.Name = "Other"; other.Outline.SummaryRow = Excel.XlSummaryRow.xlSummaryAbove;
        other.Range["A:A"].EntireColumn.Hidden = true;
        other.Range["B11:B17"].Value2 = 1d;
        other.Range["12:14"].Rows.Group(); other.Outline.ShowLevels(RowLevels: 1);
        other.Range["B16"].EntireRow.Hidden = true;
        sheet.Range["E10"].Formula = "=SUM(Other!B11:B16)";
        var otherBefore = Hidden(other);
        OpenTrace("E10"); Key(40);
        Wait(() => ((Excel.Worksheet)app.ActiveSheet).Name == "Other" && !(bool)other.Range["B13"].EntireRow.Hidden &&
            !(bool)other.Range["B16"].EntireRow.Hidden, "mixed range on another sheet with column A hidden");
        Close(27); Require(Hidden(other) == otherBefore && ((Excel.Worksheet)app.ActiveSheet).Name == other.Name &&
            app.ActiveCell.Address[false,false] == "B11", "Esc retains cross-sheet destination and restores all hidden rows");
        other.Range["F13"].Formula = "='" + sheet.Name.Replace("'", "''") + "'!F10";
        OpenTrace("F10", true); Key(40);
        Wait(() => ((Excel.Worksheet)app.ActiveSheet).Name == other.Name && app.ActiveCell.Address[false,false] == "F13" &&
            !(bool)other.Range["F13"].EntireRow.Hidden, "cross-sheet dependent in hidden row");
        Close(27); Require(Hidden(other) == otherBefore && ((Excel.Worksheet)app.ActiveSheet).Name == other.Name &&
            app.ActiveCell.Address[false,false] == "F13", "Esc retains the cross-sheet dependent and restores the group");
        sheet.Range["B4"].Value2 = 400d;
        OpenTrace("E4"); DownTo("B8"); Close(27);
        Require(!book.Saved && (double)sheet.Range["B4"].Value2 == 400d, "pre-existing edit remains unsaved");
        book.Save(); var after = Layout(book.FullName);
        Require(after == layout, "hidden, outlineLevel, collapsed and row heights identical on disk");
        if (after != layout) Console.WriteLine("Changed rows: " + string.Join(" ", after.Split(' ').Except(layout.Split(' '))));
        if (failures.Count > 0) throw new Exception(string.Join(", ", failures));
    }

    private static bool SavedMarker(string filename)
    {
        using (var stream = new FileStream(filename, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        using (var reader = new StreamReader(zip.GetEntry("xl/sharedStrings.xml")!.Open()))
            return reader.ReadToEnd().Contains("standard-save");
    }
}
