using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;

internal static class HiddenColumnsComparison
{
    private const int LastColumn = 36;
    private static string Column(int number) => number <= 26
        ? ((char)('A' + number - 1)).ToString()
        : "A" + (char)('A' + number - 27);

    internal static Excel.Workbook Open(Excel.Application app, string artifacts)
    {
        var path = Path.Combine(artifacts, "FormulaExplorer-HiddenColumns.xlsx");
        if (File.Exists(path)) return app.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
        var book = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        sheet.Name = "Столбцы";
        sheet.Range["A1:E1"].Merge();
        sheet.Range["A1"].Value2 = "Трейсинг скрытых столбцов";
        sheet.Range["A1:E1"].Interior.Color = 0x593317;
        sheet.Range["A1:E1"].Font.Color = 0xffffff;
        sheet.Range["A1:E1"].Font.Bold = true;
        sheet.Range["A1:E1"].RowHeight = 24;
        sheet.Range["A3:D3"].Merge(); sheet.Range["A3"].Value2 = "Пример · выберите результат справа"; sheet.Range["E3"].Value2 = "Результат";
        for (int row = 4; row <= 7; row++) sheet.Range["A" + row + ":D" + row].Merge();
        sheet.Range["A4"].Value2 = "H8 скрыта вручную, O8 в группе M:Q";
        sheet.Range["A5"].Value2 = "X8 во вложенной группе W:Y";
        sheet.Range["A6"].Value2 = "Диапазон N8:P8 в свёрнутой группе";
        sheet.Range["A7"].Value2 = "Зависимая X12 в скрытой строке и столбце";
        for (int col = 2; col <= LastColumn; col++)
        {
            string name = Column(col);
            sheet.Range[name + "8"].Value2 = (double)col;
            sheet.Range[name + "9"].Value2 = name;
        }
        sheet.Range["E4"].Formula = "=H8*O8";
        sheet.Range["E5"].Formula = "=X8*B8";
        sheet.Range["E6"].Formula = "=SUM(N8:P8)";
        sheet.Range["E7"].Value2 = 3d; sheet.Range["X12"].Formula = "=E7*2";
        sheet.Range["E4:E7"].Interior.Color = 0xDCEFE3;
        sheet.Range["A8"].Value2 = "Значение"; sheet.Range["A9"].Value2 = "Столбец";
        sheet.Range["A:A"].ColumnWidth = 12;
        sheet.Range["B:D"].ColumnWidth = 12;
        sheet.Range["E:E"].ColumnWidth = 14;
        sheet.Range["H:H"].ColumnWidth = 17.25d; sheet.Range["I:I"].ColumnWidth = 9.5d;
        sheet.Range["N:N"].ColumnWidth = 11d; sheet.Range["O:O"].ColumnWidth = 19d;
        sheet.Range["X:X"].ColumnWidth = 15.75d;
        sheet.Range["A12"].RowHeight = 28.5d;
        sheet.Outline.SummaryColumn = Excel.XlSummaryColumn.xlSummaryOnRight;
        sheet.Range["M:Q"].Columns.Group();
        sheet.Range["U:AC"].Columns.Group(); sheet.Range["W:Y"].Columns.Group();
        sheet.Range["AG:AI"].Columns.Group();
        sheet.Outline.ShowLevels(ColumnLevels: 1);
        sheet.Range["H:I"].EntireColumn.Hidden = true;
        sheet.Range["A12:A13"].EntireRow.Hidden = true;
        sheet.Range["E4"].Select(); app.ActiveWindow.ScrollColumn = 1; app.ActiveWindow.ScrollRow = 1;
        book.SaveAs(path, Excel.XlFileFormat.xlOpenXMLWorkbook);
        return book;
    }

    private static string HiddenColumns(Excel.Worksheet sheet)
    {
        return string.Join(",", Enumerable.Range(1, LastColumn).Select(Column)
            .Where(c => (bool)sheet.Range[c + "1"].EntireColumn.Hidden));
    }

    internal static void Observe(Excel.Application app, Excel.Workbook book, string artifacts)
    {
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        var command = Path.Combine(artifacts, "columns-observe-command.txt");
        if (File.Exists(command)) File.Delete(command);
        string previous = "";
        var clock = Stopwatch.StartNew();
        Console.WriteLine("READY " + book.Name + " HWND " + app.Hwnd);
        while (clock.Elapsed.TotalMinutes < 20)
        {
            System.Windows.Forms.Application.DoEvents(); Thread.Sleep(150);
            try
            {
                if (File.Exists(command))
                {
                    var target = File.ReadAllText(command).Trim(); File.Delete(command);
                    if (target == "stop") break;
                    if (new[] { "E4", "E5", "E6", "E7" }.Contains(target)) sheet.Range[target].Select();
                }
                var state = app.ActiveCell.Address + " hiddenColumns=" + HiddenColumns(sheet) +
                    " row12Hidden=" + sheet.Range["A12"].EntireRow.Hidden + " row13Hidden=" + sheet.Range["A13"].EntireRow.Hidden;
                if (state != previous) { Console.WriteLine(state); previous = state; }
            }
            catch (COMException) { }
        }
    }

    private static XDocument ReadSheet(string filename)
    {
        using (var stream = new FileStream(filename, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        using (var xml = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
            return XDocument.Load(xml);
    }

    internal static void PrepareWidthControl(string scratchFile)
    {
        // Build the state produced by manually unhiding and hiding P at the current
        // standard width. Neighbour Q retains an inherited width in the same group.
        var xml = ReadSheet(scratchFile);
        XElement At(int index) => xml.Descendants(xml.Root!.Name.Namespace + "col").Single(c =>
            (int)c.Attribute("min")! <= index && index <= (int)c.Attribute("max")!);
        void SetHiddenWidth(int index, double width, bool custom)
        {
            var block = At(index);
            int first = (int)block.Attribute("min")!, last = (int)block.Attribute("max")!;
            XElement Part(int start, int end)
            {
                var part = new XElement(block);
                part.SetAttributeValue("min", start); part.SetAttributeValue("max", end);
                return part;
            }
            if (first < index) block.AddBeforeSelf(Part(first, index - 1));
            var fixedWidth = Part(index, index);
            fixedWidth.SetAttributeValue("width", width);
            if (custom) fixedWidth.SetAttributeValue("customWidth", 1);
            block.AddBeforeSelf(fixedWidth);
            if (last > index) block.AddBeforeSelf(Part(index + 1, last));
            block.Remove();
        }
        double defaultWidth = (double)At(LastColumn).Attribute("width")!;
        SetHiddenWidth(16, defaultWidth, false);       // P: fixed at the original standard
        SetHiddenWidth(23, defaultWidth + 4d, true);   // W: fixed at the temporary standard
        using (var file = File.Open(scratchFile, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
        using (var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())
        {
            entry.SetLength(0);
            xml.Save(entry);
        }
    }

    private static string Layout(XDocument xml)
    {
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var attributes = new[] { "hidden", "outlineLevel", "collapsed", "width", "customWidth", "bestFit" };
        var columns = xml.Descendants(ns + "col").ToArray();
        // Excel may split or merge <col min="…" max="…"> runs on save. Compare each actual column.
        var layout = Enumerable.Range(1, LastColumn).Select(index =>
        {
            var group = columns.SingleOrDefault(c => (int)c.Attribute("min")! <= index && index <= (int)c.Attribute("max")!);
            return Column(index) + "/" + string.Join("/", attributes.Select(a => (string?)group?.Attribute(a) ?? ""));
        });
        var rowLayout = xml.Descendants(ns + "row").Where(r => (int)r.Attribute("r")! == 12 || (int)r.Attribute("r")! == 13)
            .Select(r => string.Join("/", new[] { "r", "hidden", "outlineLevel", "collapsed", "ht", "customHeight" }.Select(a => (string?)r.Attribute(a) ?? "")));
        return string.Join(" ", layout.Concat(rowLayout));
    }

    private static void CopyWorkbook(string source, string destination)
    {
        using (var input = new FileStream(source, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var output = new FileStream(destination, FileMode.Create, FileAccess.Write, FileShare.None)) input.CopyTo(output);
    }

    private static string[] EffectiveWidths(Excel.Application excel, string file, bool changeStandard)
    {
        var book = excel.Workbooks.Open(file, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
        try
        {
            var sheet = (Excel.Worksheet)book.Worksheets[1];
            // Change the sheet default while the original hidden columns are still hidden.
            if (changeStandard) sheet.StandardWidth = sheet.StandardWidth + 4d;
            sheet.Range["A:AJ"].EntireColumn.Hidden = false;
            return Enumerable.Range(1, LastColumn).Select(i =>
            {
                var cell = sheet.Range[Column(i) + "8"];
                try
                {
                    return "ColumnWidth=" + Convert.ToDouble(cell.ColumnWidth).ToString("R", CultureInfo.InvariantCulture)
                        + " UseStandardWidth=" + Convert.ToString(cell.UseStandardWidth, CultureInfo.InvariantCulture);
                }
                finally { Marshal.ReleaseComObject(cell); }
            }).ToArray();
        }
        finally { book.Close(false); Marshal.ReleaseComObject(book); }
    }

    private static bool SameExcelWidths(string originalFile, string savedFile)
    {
        var oracle = new Excel.Application { Visible = false, DisplayAlerts = false };
        try
        {
            bool same = true;
            foreach (var changeStandard in new[] { false, true })
            {
                var baseline = EffectiveWidths(oracle, originalFile, changeStandard);
                var actual = EffectiveWidths(oracle, savedFile, changeStandard);
                for (int i = 0; i < baseline.Length; i++)
                {
                    if (baseline[i] == actual[i]) continue;
                    same = false;
                    Console.WriteLine("Excel reopen · " + Column(i + 1) + " · changedStandardWidth=" + changeStandard
                        + " expected " + baseline[i] + " actual " + actual[i]);
                }
            }
            if (same) Console.WriteLine("PASS all 36 reopened columns have identical ColumnWidth and UseStandardWidth with original and changed sheet defaults");
            return same;
        }
        finally { oracle.Quit(); Marshal.ReleaseComObject(oracle); }
    }

    private static bool CompareSavedLayout(XDocument disk, string original, string filename, string originalFile,
        Dictionary<string, bool> widthChecks, string message)
    {
        XNamespace ns = disk.Root!.Name.Namespace;
        var marker = disk.Descendants(ns + "c").SingleOrDefault(c => (string?)c.Attribute("r") == "E16")?.Element(ns + "v")?.Value;
        var current = Layout(disk);
        bool matches = current == original;
        if (marker != "56281" || !matches)
        {
            Console.WriteLine("Workbook " + filename + " · E16 expected=56281 actual=" + (marker ?? "<missing>"));
            string[] oldRows = original.Split(' '), newRows = current.Split(' ');
            // AJ is the untouched summary of the control group and carries Excel's serialized
            // default width. Worksheet.StandardWidth uses different units from the XML width.
            var control = oldRows.Single(r => r.StartsWith("AJ/", StringComparison.Ordinal)).Split('/');
            string defaultWidth = control[4];
            bool onlyDefaultWidth = control[1] == "" && control[5] == "" && defaultWidth.Length > 0;
            bool onlyHiddenWidths = true;
            foreach (var key in oldRows.Concat(newRows).Select(r => r.Split('/')[0]).Distinct())
            {
                var previous = oldRows.FirstOrDefault(r => r.StartsWith(key + "/", StringComparison.Ordinal));
                var updated = newRows.FirstOrDefault(r => r.StartsWith(key + "/", StringComparison.Ordinal));
                if (previous == updated) continue;
                var attributes = char.IsDigit(key[0]) ? new[] { "hidden", "outlineLevel", "collapsed", "ht", "customHeight" }
                    : new[] { "hidden", "outlineLevel", "collapsed", "width", "customWidth", "bestFit" };
                var expected = previous?.Split('/'); var actual = updated?.Split('/');
                onlyHiddenWidths &= !char.IsDigit(key[0]) && expected != null && actual != null && expected[1] == "1"
                    && actual[1] == "1" && expected.Where((_, i) => i != 4).SequenceEqual(actual.Where((_, i) => i != 4));
                onlyDefaultWidth &= expected?[4] == "0" && actual?[4] == defaultWidth;
                var changes = attributes.Select((name, i) => new { name, before = expected?[i + 1], after = actual?[i + 1] })
                    .Where(d => d.before != d.after)
                    .Select(d => d.name + " " + (string.IsNullOrEmpty(d.before) ? "<absent>" : d.before)
                        + "→" + (string.IsNullOrEmpty(d.after) ? "<absent>" : d.after));
                Console.WriteLine(key + " · " + string.Join(", ", changes));
            }
            if (!matches && onlyHiddenWidths)
            {
                if (!widthChecks.TryGetValue(current, out var sameWidths))
                {
                    var savedCopy = Path.Combine(Path.GetDirectoryName(filename)!, "WidthOracleAfter.xlsx");
                    CopyWorkbook(filename, savedCopy);
                    sameWidths = SameExcelWidths(originalFile, savedCopy);
                    widthChecks[current] = sameWidths;
                }
                matches = sameWidths && onlyDefaultWidth;
            }
        }
        bool passed = marker == "56281" && matches;
        Console.WriteLine((passed ? "PASS " : "FAIL ") + message);
        return passed;
    }

    internal static void Check(Excel.Application app, Excel.Workbook book)
    {
        var sheet = (Excel.Worksheet)book.Worksheets[1];
        var hiddenAtStart = HiddenColumns(sheet);
        bool initialScreenUpdating = app.ScreenUpdating;
        double initialStandardWidth = sheet.StandardWidth;
        double initialVisibleWidth = Convert.ToDouble(sheet.Range["K8"].ColumnWidth);
        void CheckSheetSize(Excel.Worksheet target, double expectedStandard, double expectedVisible, string stage)
        {
            double standard = target.StandardWidth;
            double visible = Convert.ToDouble(target.Range["K8"].ColumnWidth);
            bool updating = app.ScreenUpdating;
            CheckEqual(standard == expectedStandard && visible == expectedVisible && updating == initialScreenUpdating,
                stage + " · " + target.Name + " StandardWidth=" + standard + " (expected " + expectedStandard
                + "), K width=" + visible + " (expected " + expectedVisible + "), ScreenUpdating=" + updating
                + " (expected " + initialScreenUpdating + ")");
        }
        const string expectedHidden = "H,I,M,N,O,P,Q,U,V,W,X,Y,Z,AA,AB,AC,AG,AH,AI";
        CheckEqual(hiddenAtStart == expectedHidden, "fixture starts with the expected manual and outline blocks");
        book.Save();
        string layoutAtStart = Layout(ReadSheet(book.FullName));
        var controlWidth = layoutAtStart.Split(' ').Single(r => r.StartsWith("P/", StringComparison.Ordinal)).Split('/')[4];
        Console.WriteLine("P · " + (controlWidth == "0" ? "native Excel normalized the width to inherited" : "fixed default-sized width " + controlWidth));
        var originalFile = Path.Combine(Path.GetDirectoryName(book.FullName)!, "WidthOracleBefore.xlsx");
        CopyWorkbook(book.FullName, originalFile);
        var widthChecks = new Dictionary<string, bool>();
        string State() => (string)app.Run("FormulaExplorer_TraceState");
        void Wait(Func<bool> ready, string condition)
        {
            var clock = Stopwatch.StartNew();
            while (clock.Elapsed.TotalSeconds < 15)
            {
                try { if (ready()) return; }
                catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A)) { }
                Thread.Sleep(35);
            }
            throw new Exception(condition + " · " + State() + " · active " + app.ActiveCell.Address + " hidden columns " + HiddenColumns(sheet));
        }
        bool RowHidden(int row) => (bool)sheet.Range["A" + row].EntireRow.Hidden;
        bool ColumnHidden(string column) => (bool)sheet.Range[column + "1"].EntireColumn.Hidden;
        void CheckVisibleBlocks(params string[] opened)
        {
            var expected = string.Join(",", hiddenAtStart.Split(',').Except(opened));
            CheckEqual(HiddenColumns(sheet) == expected, "visible blocks match selection (" + string.Join(",", opened) + ")");
            CheckSheetSize(sheet, initialStandardWidth, initialVisibleWidth, "after navigation");
        }
        void OpenTrace(string address, bool dependents = false)
        {
            sheet.Activate(); sheet.Range[address].Select();
            app.Run(dependents ? "FormulaExplorer_Dependents" : "FormulaExplorer_Precedents");
            Wait(() => State().Contains(";1:") && ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True"), "open " + address);
        }
        void Key(int key) => app.Run("FormulaExplorer_TraceKey", key);
        void DownTo(string cell)
        {
            Key(40);
            Wait(() => app.ActiveCell.Address[false,false] == cell && !(bool)sheet.Range[cell].EntireColumn.Hidden &&
                !(bool)sheet.Range[cell].EntireRow.Hidden, "navigate to " + cell);
        }
        void Close(int key, string expectedAddress)
        {
            if (key == 0) app.Run("DepthTest_TraceView", "close");
            else Key(key);
            Wait(() => State() == "closed", "close trace");
            CheckEqual(HiddenColumns(sheet) == hiddenAtStart && RowHidden(12) && RowHidden(13), "initial visibility of both axes restored");
            CheckEqual(app.ActiveCell.Address[false,false] == expectedAddress, "selection after close " + expectedAddress);
            CheckSheetSize(sheet, initialStandardWidth, initialVisibleWidth, "after trace closed");
        }
        OpenTrace("E4"); DownTo("H8");
        CheckVisibleBlocks("H","I");
        double hWidth = Convert.ToDouble(sheet.Range["H1"].ColumnWidth);
        double iWidth = Convert.ToDouble(sheet.Range["I1"].ColumnWidth);
        CheckEqual(Math.Abs(hWidth - 17.25d) < .3d && Math.Abs(iWidth - 9.5d) < .3d, "original unequal widths visible in H:I");
        DownTo("O8");
        CheckVisibleBlocks("H","I","M","N","O","P","Q");
        CheckEqual(RowHidden(12) && RowHidden(13) && book.Saved, "unrelated hidden rows and clean state preserved");
        Close(27, "E4");

        OpenTrace("E5"); DownTo("X8");
        CheckVisibleBlocks("U","V","W","X","Y","Z","AA","AB","AC");
        double wWidth = Convert.ToDouble(sheet.Range["W8"].ColumnWidth);
        CheckEqual(Math.Abs(wWidth - initialStandardWidth - 4d) < .02d,
            "W keeps its explicit width matching the probe width (actual " + wWidth + ")");
        Close(13, "X8");

        OpenTrace("E7", true); DownTo("X12");
        CheckVisibleBlocks("U","V","W","X","Y","Z","AA","AB","AC");
        CheckEqual(!RowHidden(12) && !RowHidden(13), "Dependents opens hidden rows and nested columns together");
        Close(0, "X12");

        OpenTrace("E6"); Key(40); Key(39);
        Wait(() => State().Contains(";2:"), "expand SUM");
        Key(40); Wait(() => !ColumnHidden("O"), "range N8:P8");
        CheckVisibleBlocks("M","N","O","P","Q");
        sheet.Range["E16"].Value2 = 56281d;
        ((dynamic)app).CommandBars.ExecuteMso("FileSave");
        Wait(() => book.Saved && HiddenColumns(sheet) == hiddenAtStart, "native Save releases column preview");
        var disk = ReadSheet(book.FullName);
        bool savedInTrace = CompareSavedLayout(disk, layoutAtStart, book.FullName, originalFile, widthChecks,
            "Save writes user edit and original widths, hidden flags and outline");
        Close(27, "E6");

        sheet.Range["E18"].Formula = "=SUM(H:H)";
        OpenTrace("E18"); Key(40); Wait(() => !ColumnHidden("H"), "whole column H:H");
        CheckVisibleBlocks("H","I");
        CheckEqual(RowHidden(12), "whole-column navigation leaves hidden rows untouched"); Close(27, "E18");
        sheet.Range["E19"].Formula = "=SUM(12:12)";
        OpenTrace("E19"); Key(40); Wait(() => !RowHidden(12), "whole row 12:12");
        CheckVisibleBlocks(); Close(27, "E19");

        var other = (Excel.Worksheet)book.Worksheets.Add(After: sheet);
        other.Name = "Слева"; other.Outline.SummaryColumn = Excel.XlSummaryColumn.xlSummaryOnLeft;
        other.Range["A1"].EntireRow.Hidden = true; other.Range["D8:K8"].Value2 = 2d;
        other.Range["E:G"].Columns.Group(); other.Outline.ShowLevels(ColumnLevels: 1);
        other.Range["J:J"].EntireColumn.Hidden = true;
        var otherBaseline = HiddenColumns(other);
        double otherStandardWidth = other.StandardWidth;
        double otherVisibleWidth = Convert.ToDouble(other.Range["K8"].ColumnWidth);
        sheet.Range["E20"].Formula = "=SUM('Слева'!D8:K8)";
        OpenTrace("E20"); Key(40);
        Wait(() => ((Excel.Worksheet)app.ActiveSheet).Name == other.Name && !(bool)other.Range["F8"].EntireColumn.Hidden &&
            !(bool)other.Range["J8"].EntireColumn.Hidden, "mixed range on other sheet, summaries on left, row 1 hidden");
        CheckSheetSize(other, otherStandardWidth, otherVisibleWidth, "after cross-sheet navigation");
        Close(27, "D8");
        CheckEqual(((Excel.Worksheet)app.ActiveSheet).Name == other.Name, "Esc retains the cross-sheet destination");
        CheckSheetSize(other, otherStandardWidth, otherVisibleWidth, "after closing on destination sheet");
        CheckEqual(HiddenColumns(other) == otherBaseline && (bool)other.Range["A1"].EntireRow.Hidden, "other sheet outline restored");
        CheckEqual(!book.Saved, "tracing preserves unsaved user edits");
        book.Save();
        var finalSheet = ReadSheet(book.FullName);
        var dimension = (string?)finalSheet.Root!.Element(finalSheet.Root.Name.Namespace + "dimension")?.Attribute("ref") ?? "";
        var lastAddress = dimension.Split(':').Last();
        var rowPart = new string(lastAddress.SkipWhile(c => !char.IsDigit(c)).ToArray());
        CheckEqual(int.TryParse(rowPart, out var lastRow) && lastRow == 20,
            "final used range ends at row 20, the last authored formula E20 (" + dimension + ")");
        bool savedAfterTrace = CompareSavedLayout(finalSheet, layoutAtStart, book.FullName, originalFile, widthChecks,
            "final XLSX column widths, both outline levels, collapsed flags and row heights restored");
        CheckEqual(savedInTrace && savedAfterTrace, "layout preserved in both intermediate and final workbook saves");
    }

    private static void CheckEqual(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
        Console.WriteLine("PASS " + message);
    }
}
