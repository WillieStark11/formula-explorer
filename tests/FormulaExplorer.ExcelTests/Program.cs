using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class Program
{
    private static void Pump(int milliseconds) { var timer = Stopwatch.StartNew(); while (timer.ElapsedMilliseconds < milliseconds) { Application.DoEvents(); Thread.Sleep(20); } }
    private static void Assert(bool condition, string message) { if (!condition) throw new Exception(message); Console.WriteLine("PASS " + message); }
    private static void Paste(Excel.Application excel) { var result = (string)excel.Run("FormulaExplorer_TryExactPaste"); if (result != "OK") throw new Exception(result); }
    private static void WaitIndex(Excel.Application excel, int timeoutSeconds = 600)
    {
        var watch = Stopwatch.StartNew(); var previous = "";
        while (watch.Elapsed.TotalSeconds < timeoutSeconds)
        { Pump(200); var status = (string)excel.Run("FormulaExplorer_Diagnostics"); if (status != previous) { Console.WriteLine(status); previous = status; } if (status.StartsWith("Индекс готов", StringComparison.Ordinal)) return; if (status.StartsWith("Частичный анализ", StringComparison.Ordinal)) throw new Exception(status); }
        throw new TimeoutException("Index did not complete");
    }
    [STAThread]
    private static int Main(string[] args)
    {
        Excel.Application? excel = null; Excel.Workbook? workbook = null; string? isolated = null; var interactive = args.Length == 0 || args.Contains("--interactive") || args.Contains("--shortcuts");
        var root = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory); while (root.Parent != null && !File.Exists(Path.Combine(root.FullName, "Directory.Build.props"))) root = root.Parent;
        var artifacts = Path.Combine(root.FullName, "artifacts"); Directory.CreateDirectory(artifacts);
        var logName = args.Contains("--model-timing") ? "excel-model-timing.log" : args.Contains("--load-test") ? "excel-load-test.log" : args.Contains("--criteria") ? "criteria-oracle.log" : interactive ? "excel-ui-check.log" : "excel-integration.log";
        if (args.Contains("--math-check")) logName = args.Contains("--baseline") ? "excel-math-0.5.4.log" : "excel-math-0.5.5.log";
        if (args.Contains("--hidden-observe")) logName = "hidden-rows-arixcel.log";
        if (args.Contains("--hidden-check")) logName = "hidden-rows-0.5.6.log";
        if (args.Contains("--columns-observe")) logName = "hidden-columns-arixcel.log";
        if (args.Contains("--columns-check")) logName = "hidden-columns-check.log";
        if (args.Contains("--keyboard-en")) logName = "keyboard-en.log";
        if (args.Contains("--keyboard-ru")) logName = "keyboard-ru.log";
        if (args.Contains("--qa") || args.Any(a => a.StartsWith("--v11", StringComparison.Ordinal)))
        {
            var qa = Path.Combine(artifacts, "qa-1.1", "logs");
            Directory.CreateDirectory(qa);
            logName = Path.Combine(qa, new string(args[0].Where(c => char.IsLetterOrDigit(c) || c == '-').ToArray()).TrimStart('-') + ".log");
        }
        Console.SetOut(new StreamWriter(Path.Combine(artifacts, logName), false, new System.Text.UTF8Encoding(false)) { AutoFlush = true }); Console.SetError(Console.Out);
        try
        {
            var xll = args.FirstOrDefault(a => a.EndsWith(".xll", StringComparison.OrdinalIgnoreCase)) ?? Path.Combine(root.FullName, "src", "FormulaExplorer.AddIn", "bin", "Release", "net48", "FormulaExplorer-AddIn64.xll");
            if (!args.Any(a => a.EndsWith(".xll", StringComparison.OrdinalIgnoreCase)) && File.Exists(Path.Combine(artifacts, "build", "FormulaExplorer-AddIn64.xll"))) xll = Path.Combine(artifacts, "build", "FormulaExplorer-AddIn64.xll");
            isolated = Path.Combine(Path.GetTempPath(), "FormulaExplorer-ExcelTest-" + Guid.NewGuid().ToString("N")); CopyDirectory(Path.GetDirectoryName(xll)!, isolated); xll = Path.Combine(isolated, Path.GetFileName(xll));
            if (args.Contains("--v11-synthetic") || args.Contains("--depth-demo") || args.Contains("--depth-check") || args.Contains("--hidden-check") ||
                args.Contains("--columns-check") || args.Contains("--math-check") && !args.Contains("--baseline"))
            {
                File.Copy(typeof(WindowProbe).Assembly.Location, Path.Combine(isolated, "WindowProbe.dll"));
                var dna = Path.ChangeExtension(xll, ".dna");
                var xml = System.Xml.Linq.XDocument.Load(dna);
                xml.Root!.Add(new System.Xml.Linq.XElement(xml.Root.Name.Namespace + "ExternalLibrary",
                    new System.Xml.Linq.XAttribute("Path","WindowProbe.dll"), new System.Xml.Linq.XAttribute("ExplicitExports","true")));
                xml.Save(dna);
            }
            excel = new Excel.Application { Visible = interactive, DisplayAlerts = false }; Console.WriteLine("Excel " + excel.Version + " HWND " + excel.Hwnd);
            if (args.Any(a => a.StartsWith("--v11", StringComparison.Ordinal)))
            {
                var modelPath = args.FirstOrDefault(a => a.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase));
                if (modelPath != null)
                {
                    var path = Path.Combine(isolated, "Model.xlsx");
                    File.Copy(modelPath, path);
                    workbook = excel.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
                }
                else workbook = excel.Workbooks.Add();
                excel.Visible = true;
                workbook.Activate();
                Assert(excel.RegisterXLL(xll), "RegisterXLL");
                var startup = Stopwatch.StartNew();
                while ((string)excel.Run("FormulaExplorer_Diagnostics") == "not initialized" && startup.Elapsed.TotalSeconds < 15) Pump(50);
                excel.Run("FormulaExplorer_TestMode");
                if (args.Contains("--v11-accuracy")) FormulaAccuracyRegression.Run(excel, workbook);
                else TraceV11.Run(excel, workbook, args[0]);
                if (args.Contains("--v11-synthetic") && File.Exists(Path.Combine(isolated, "trace-preview.png")))
                    File.Copy(Path.Combine(isolated, "trace-preview.png"), Path.Combine(artifacts, "qa-1.1", "active-branch.png"), true);
                return 0;
            }
            if (args.Contains("--keyboard-en") || args.Contains("--keyboard-ru"))
            {
                workbook = excel.Workbooks.Add();
                KeyboardLayoutRegression.Run(excel, workbook, xll, args.Contains("--keyboard-en") ? "en-US" : "ru-RU");
                return 0;
            }
            if (args.Contains("--columns-observe"))
            {
                workbook = HiddenColumnsComparison.Open(excel, artifacts);
                excel.Visible = true; workbook.Activate();
                HiddenColumnsComparison.Observe(excel, workbook, artifacts);
                return 0;
            }
            if (args.Contains("--hidden-observe"))
            {
                workbook = HiddenRowsComparison.Open(excel, artifacts);
                excel.Visible = true; workbook.Activate();
                HiddenRowsComparison.Observe(excel, workbook, artifacts);
                return 0;
            }
            if (args.Contains("--hidden-check") || args.Contains("--columns-check"))
            {
                bool columns = args.Contains("--columns-check");
                workbook = columns ? HiddenColumnsComparison.Open(excel, artifacts) : HiddenRowsComparison.Open(excel, artifacts);
                var copy = Path.Combine(isolated, columns ? "HiddenColumnsTest.xlsx" : "HiddenRowsTest.xlsx");
                workbook.SaveCopyAs(copy); workbook.Close(false); Marshal.ReleaseComObject(workbook);
                if (columns) HiddenColumnsComparison.PrepareWidthControl(copy);
                workbook = excel.Workbooks.Open(copy, UpdateLinks: 0, AddToMru: false);
                excel.Visible = true; workbook.Activate(); Assert(excel.RegisterXLL(xll), "RegisterXLL");
                var startup = Stopwatch.StartNew();
                while ((string)excel.Run("FormulaExplorer_Diagnostics") == "not initialized" && startup.Elapsed.TotalSeconds < 15) Pump(100);
                excel.Run("FormulaExplorer_TestMode");
                if (columns) HiddenColumnsComparison.Check(excel, workbook);
                else HiddenRowsComparison.Check(excel, workbook);
                return 0;
            }
            if (args.Contains("--math-demo") || args.Contains("--math-check"))
            {
                workbook=ArithmeticComparison.Open(excel,artifacts);
                excel.Visible=true; workbook.Activate(); Assert(excel.RegisterXLL(xll), "RegisterXLL");
                var startup = Stopwatch.StartNew();
                while ((string)excel.Run("FormulaExplorer_Diagnostics") == "not initialized" && startup.Elapsed.TotalSeconds < 15) Pump(100);
                Console.WriteLine("Startup " + excel.Run("FormulaExplorer_Diagnostics"));
                excel.Run("FormulaExplorer_TestMode");
                if(args.Contains("--math-demo")) DepthComparison.Inspect(excel,workbook,artifacts);
                else
                {
                    ArithmeticComparison.Check(excel, workbook, args.Contains("--baseline"));
                    if (!args.Contains("--baseline"))
                        File.Copy(Path.Combine(isolated, "trace-preview.png"), Path.Combine(artifacts, args.Contains("--qa") ? "qa-1.1/trace-arithmetic-D14.png" : "trace-arithmetic-D14.png"), true);
                }
                return 0;
            }
            if (args.Contains("--depth-demo") || args.Contains("--depth-check"))
            {
                var samplePath = Path.Combine(artifacts, "FormulaExplorer-TraceComparison.xlsx");
                workbook = File.Exists(samplePath) ? excel.Workbooks.Open(samplePath, UpdateLinks: 0, ReadOnly: true, AddToMru: false) : DepthComparison.Create(excel, artifacts);
                excel.Visible = true;
                Assert(excel.RegisterXLL(Path.GetFullPath(xll)), "RegisterXLL"); Pump(500); excel.Run("FormulaExplorer_TestMode");
                DepthComparison.Check(excel, workbook);
                File.Copy(Path.Combine(isolated, "trace-preview.png"), Path.Combine(artifacts, args.Contains("--qa") ? "qa-1.1/trace-by-sheet.png" : "trace-by-sheet.png"), true);
                if (args.Contains("--depth-demo")) DepthComparison.Inspect(excel, workbook, artifacts);
                return 0;
            }
            if (args.Contains("--model-timing"))
            {
                workbook = excel.Workbooks.Open(args.First(a => a.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)), UpdateLinks: 0, ReadOnly: true, AddToMru: false);
                excel.Visible = true; workbook.Activate();
                Assert(excel.RegisterXLL(Path.GetFullPath(xll)), "RegisterXLL"); Pump(500); excel.Run("FormulaExplorer_TestMode");
                SearchTiming.Run(excel, workbook);
                if(args.Contains("--inspect"))
                {
                    var inspectionSheet=(Excel.Worksheet)workbook.Worksheets["Output"];inspectionSheet.Activate();inspectionSheet.Range["H7"].Select();
                    Console.WriteLine("READY inspection HWND="+excel.Hwnd);
                    var inspectClock=Stopwatch.StartNew();
                    while(inspectClock.Elapsed.TotalMinutes<20 && !File.Exists(Path.Combine(artifacts,"stop-model-demo")))Pump(100);
                }
                return 0;
            }
            workbook = excel.Workbooks.Add(); excel.Visible = interactive; var model = (Excel.Worksheet)workbook.Worksheets[1]; model.Name = "Model";
            var calc = (Excel.Worksheet)workbook.Worksheets.Add(After: model); calc.Name = "SMB Calc";
            calc.Range["F12"].Value2 = new DateTime(2032, 3, 31).ToOADate(); calc.Range["F12"].NumberFormat = "dd.mm.yyyy";
            calc.Range["F9"].Value2 = new DateTime(2027, 1, 1).ToOADate(); calc.Range["F9"].NumberFormat = "dd.mm.yyyy";
            calc.Range["L1:P1"].Value2 = new object[,] { { 2028d, 2029d, 2030d, 2031d, 2032d } };
            calc.Range["L2:P2"].Value2 = new object[,] { { new DateTime(2028, 3, 31).ToOADate(), new DateTime(2029, 3, 31).ToOADate(), new DateTime(2030, 3, 31).ToOADate(), new DateTime(2031, 3, 31).ToOADate(), new DateTime(2032, 3, 31).ToOADate() } };
            calc.Range["L91:P91"].Value2 = new object[,] { { 80054d, 81000d, 82000d, 83000d, 84000d } };
            calc.Range["L93:P93"].Value2 = calc.Range["L91:P91"].Value2;
            model.Range["H1:L1"].Value2 = new object[,] { { 2028d, 2029d, 2030d, 2031d, 2032d } };
            model.Range["H6"].Formula = "=IF(COUNTIFS('SMB Calc'!$L$1:$P$1,H$1,'SMB Calc'!$L$2:$P$2,\">=\"&'SMB Calc'!$F$9,'SMB Calc'!$L$2:$P$2,\"<=\"&'SMB Calc'!$F$12,'SMB Calc'!$L93:$P93,\">0\")>0,AVERAGEIFS('SMB Calc'!$L93:$P93,'SMB Calc'!$L$1:$P$1,H$1,'SMB Calc'!$L$2:$P$2,\">=\"&'SMB Calc'!$F$9,'SMB Calc'!$L$2:$P$2,\"<=\"&'SMB Calc'!$F$12,'SMB Calc'!$L93:$P93,\">0\"),IF(AND(H$1<YEAR('SMB Calc'!$F$9),H$1<=YEAR('SMB Calc'!$F$12)),0,\"\"))";
            model.Range["H6:L6"].FillRight(); model.Range["H6:L6"].NumberFormat = "#,##0;(#,##0);\"-\"";
            model.Range["H1:L1"].Interior.Color = 0x007E35; model.Range["H1:L1"].Font.Color = 0xFFFFFF;
            model.Range["A1"].Value2 = 10d; model.Range["B1"].Formula = "=A1+2"; model.Range["A2"].Value2 = "hello"; model.Range["B2"].ClearContents(); model.Range["A3"].Value2 = "'=literal"; model.Range["B3"].Value2 = true;
            model.Range["D1:E3"].NumberFormat = "0.000"; model.Range["D1:E3"].Interior.Color = 0xC0FFFF;
            model.Activate(); model.Range["H6"].Select(); excel.Calculate();
            Assert(excel.RegisterXLL(Path.GetFullPath(xll)), "RegisterXLL"); Pump(2500);
            excel.Run("FormulaExplorer_TestMode");
            Assert(((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("indexMemory=True;requested=False;cells=0"), "Startup does not scan or retain workbook formulas");
            if (args.Contains("--shortcuts"))
            {
                excel.Visible = true; model.Range["B1"].Select(); Console.WriteLine("READY shortcut-only demo HWND=" + excel.Hwnd);
                var wait = Stopwatch.StartNew();
                while(wait.Elapsed.TotalMinutes < 20 && !File.Exists(Path.Combine(artifacts,"stop-excel-demo")))
                {
                    Pump(200);
                    if(File.Exists(Path.Combine(artifacts,"capture-excel-state")))
                    {
                        Console.WriteLine("UI " + excel.Run("FormulaExplorer_TraceMode") + " " + excel.Run("FormulaExplorer_TraceState") + " " + excel.Run("FormulaExplorer_PrivacyState") + " " + excel.Run("FormulaExplorer_TraceFocus") + " active=" + excel.ActiveCell.Address);
                        File.Delete(Path.Combine(artifacts,"capture-excel-state"));
                    }
                }
                return 0;
            }
            if (args.Contains("--highlight")) { excel.Visible = true; workbook.Activate(); HighlightRegression.Run(excel,workbook); return 0; }
            if (args.Contains("--trace")) { excel.Visible = true; workbook.Activate(); TraceRegression.Run(excel,workbook); return 0; }
            if (args.Contains("--target-search")) { excel.Visible = true; workbook.Activate(); TargetSearchRegression.Run(excel,workbook); return 0; }
            if (args.Contains("--target-load")) { excel.Visible = true; workbook.Activate(); TargetSearchRegression.Load(excel,workbook); return 0; }
            if (args.Contains("--precedents-timing")) { excel.Visible = true; workbook.Activate(); TraceRegression.PrecedentsTiming(excel,workbook); return 0; }
            if (args.Contains("--navigation")) { excel.Visible = true; workbook.Activate(); NavigationRegression.Run(excel,workbook); return 0; }
            model.Range["A1:B3"].Select(); excel.Run("FormulaExplorer_Copy"); Pump(200); model.Range["D1"].Select(); Paste(excel); Pump(300); Assert(((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("copy=False;undo=True"), "Paste drops source snapshot and retains only one Undo");
            Assert((string)model.Range["E1"].Formula == "=A1+2", "Exact formula remains unchanged at destination");
            Assert((double)model.Range["D1"].Value2 == 10d && (string)model.Range["D2"].Value2 == "hello" && model.Range["E2"].Value2 == null, "Constants and empty cells copied");
            Assert((string)model.Range["D3"].Value2 == "=literal" && !(bool)model.Range["D3"].HasFormula, "Text beginning with equals stays text");
            Assert((string)model.Range["D1:E3"].NumberFormat == "0.000" && Convert.ToInt32(model.Range["D1"].Interior.Color) == 0xC0FFFF, "Destination formatting preserved");
            excel.Run("FormulaExplorer_Undo"); Assert(model.Range["D1"].Value2 == null, "Exact paste undo");
            model.Range["A4"].Formula = "=$A$1+A$1+$A1"; model.Range["A4"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["D4"].Select(); Paste(excel); Assert((string)model.Range["D4"].Formula == "=$A$1+A$1+$A1", "Absolute and mixed references preserved"); excel.Run("FormulaExplorer_Undo");
            model.Range["A1:B3"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["D1:E2"].Select(); Assert(((string)excel.Run("FormulaExplorer_TryExactPaste")).StartsWith("REJECT:"), "Mismatched destination rejected atomically"); Assert(model.Range["D1"].Value2 == null, "Rejected paste leaves destination unchanged");
            model.Range["D1:E1"].Merge(); model.Range["A1:B3"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["D1:E3"].Select(); Assert(((string)excel.Run("FormulaExplorer_TryExactPaste")).Contains("Объединённые"), "Merged destination rejected"); model.Range["D1:E1"].UnMerge();
            model.Range["N1:O2"].FormulaArray = "=ROW(N1:O2)"; model.Range["A1:B3"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["N1"].Select(); Assert(((string)excel.Run("FormulaExplorer_TryExactPaste")).Contains("массивных"), "CSE array boundary rejected"); model.Range["N1:O2"].ClearContents();
            model.Protect(); model.Range["A1:B3"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["D1"].Select(); Assert(((string)excel.Run("FormulaExplorer_TryExactPaste")).Contains("защищён"), "Protected destination rejected"); model.Unprotect();
            model.Range["A5"].Value2 = FormulaExplorer.Core.ExcelValue.Error("#N/A"); model.Range["A5"].Select(); excel.Run("FormulaExplorer_Copy"); model.Range["D8"].Select(); Paste(excel); Assert(FormulaExplorer.Core.ExcelValue.IsError(model.Range["D8"].Value2), "Error constant copied as error, not HRESULT number"); excel.Run("FormulaExplorer_Undo");
            model.Range["D5:F5"].Value2 = new object[,] { { 12345.4d, -12345.4d, 0d } }; model.Range["D5:F5"].Select(); excel.Run("FormulaExplorer_NumberFormat");
            Assert((string)model.Range["F5"].Text == "-", "Zero formatting"); Assert(((string)model.Range["E5"].Text).StartsWith("("), "Negative parentheses"); Assert((double)model.Range["D5"].Value2 == 12345.4d, "Number format does not round values");
            excel.Run("FormulaExplorer_Undo"); Assert((string)model.Range["D5"].NumberFormat == "General", "Number format undo");
            model.Range["J10:K12"].Value2 = new object[,] { { 3d, 30d }, { 1d, 10d }, { 2d, 20d } };
            if (args.Contains("--criteria"))
            {
                var cell = model.Range["Z1"]; var mismatches = 0; var checks = 0;
                foreach (var input in new object?[] { null, 0d, 1d, 5d, -1d, "1", "5", "x", "a*b", "Apple", "", true, false, "#N/A" })
                {
                    cell.ClearContents(); if (input is string inputText) { if (inputText == "#N/A") cell.Formula = "=NA()"; else if (inputText == "") cell.Formula = "=\"\""; else cell.Value2 = "'" + inputText; } else cell.Value2 = input;
                    foreach (var criterion in new object[] { 0d, 1d, 5d, "=", "<>", "<5", ">0", "<>1", "1", "*", "a*", "a~*b", "?", "#N/A", "<>#N/A", true, false, "TRUE", "FALSE" })
                    {
                        var expected = excel.WorksheetFunction.CountIf(cell, criterion) > 0; var actual = FormulaExplorer.Core.CriteriaMatcher.Matches(cell.Value2, criterion); checks++;
                        if (expected != actual) { mismatches++; Console.WriteLine("CRITERIA value=" + (input ?? "<blank>") + " type=" + (cell.Value2?.GetType().Name ?? "null") + " criterion=" + criterion + " expected=" + expected + " actual=" + actual); }
                    }
                }
                Console.WriteLine("CRITERIA " + checks + " checks, " + mismatches + " mismatches"); return mismatches == 0 ? 0 : 1;
            }
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=VLOOKUP(1,J10:K12,2,0)", "H6")).Contains("K11"), "VLOOKUP exact numeric-zero mode resolves selected cell");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=INDEX(J10:K12,2,2)", "H6")).Contains("K11"), "INDEX resolves selected cell");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=@INDEX(J10:K12,2,2)", "H6")).Contains("K11"), "Live implicit @INDEX resolves selected cell");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=IFERROR(1/0,99)", "H6")).StartsWith("99"), "IFERROR handles native Excel errors");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=IFNA(#N/A,77)", "H6")).StartsWith("77"), "IFNA handles error literals");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=INDIRECT(\"R[-1]C\",FALSE)", "H6")).Contains("H5"), "INDIRECT R1C1 uses formula origin");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=\"ROW()\"&A1", "H6")).StartsWith("ROW()10"), "ROW token adaptation preserves string literals");
            workbook.Names.Add("TestConstant", RefersTo: "=40+2"); Assert(((string)excel.Run("FormulaExplorer_Inspect", "=TestConstant", "H6")).StartsWith("42"), "Calculated named constant");
            var longFormula = "=SUM(" + string.Join(",", Enumerable.Repeat("A1", 100)) + ")";
            var longResult = (string)excel.Run("FormulaExplorer_Inspect", longFormula, "H6"); Console.WriteLine("LONG " + longResult);
            Assert(longResult.Split('|')[0].Trim().Replace(" ", "").Replace("\u00a0", "").Replace(",", "") == "1000", "Long expression evaluated without helper cells");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=XLOOKUP(1,J10:J12,K10:K12)", "H6")).Contains("K11"), "XLOOKUP resolves actual return cell");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=OFFSET(J10,1,1)", "H6")).Contains("K11"), "OFFSET resolves actual target");
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=SWITCH(\"a\",\"A\",K10,J10)", "H6")).Contains("ветвь:K10"), "SWITCH branch uses case-insensitive Excel equality");
            var sumIf = (string)excel.Run("FormulaExplorer_Inspect", "=SUMIF(J10:J12,\">1\",K10)", "H6"); Assert(sumIf.StartsWith("50") && sumIf.Contains("K10") && sumIf.Contains("K12"), "SUMIF expands result range from its anchor");
            model.Range["N10:O13"].Value2 = new object[,] { { "Key", "Amount" }, { 1d, 10d }, { 2d, 20d }, { 3d, 30d } };
            var table = model.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, model.Range["N10:O13"], Type.Missing, Excel.XlYesNoGuess.xlYes); table.Name = "ExplorerTestTable";
            Assert(((string)excel.Run("FormulaExplorer_Inspect", "=SUM(ExplorerTestTable[Amount])", "H6")).StartsWith("60"), "Structured references resolved against live Excel table");
            workbook.Names.Add("RelativeTest", RefersToR1C1: "=R[-1]C"); Assert(((string)excel.Run("FormulaExplorer_Inspect", "=RelativeTest", "H6")).Contains("H5"), "Relative named reference uses formula origin");
            var other = excel.Workbooks.Add(); var remote = (Excel.Worksheet)other.Worksheets[1]; remote.Name = "Remote"; remote.Range["A1"].Formula = "='[" + workbook.Name + "]Model'!A1*2"; var otherName = other.Name;
            // Excel cannot activate a hidden workbook window, even through Workbook.Activate.
            excel.Visible = true; workbook.Windows[1].Visible = true; workbook.Activate(); model.Activate(); Pump(200); Console.WriteLine("CROSS_BOOK before index active=" + excel.ActiveWorkbook.Name + " expected=" + workbook.Name); excel.Run("FormulaExplorer_RefreshIndex"); WaitIndex(excel, 30); var crossBook = (string)excel.Run("FormulaExplorer_QueryDependents", "A1"); Console.WriteLine("CROSS_BOOK active=" + excel.ActiveWorkbook.Name + " formula=" + remote.Range["A1"].Formula + " result=" + crossBook); Assert(crossBook.Contains("[" + otherName + "]Remote!A1"), "Dependents span open workbooks");
            other.Close(false); Marshal.ReleaseComObject(remote); Marshal.ReleaseComObject(other); Pump(1000); excel.Run("FormulaExplorer_RefreshIndex"); WaitIndex(excel, 30); Assert(!((string)excel.Run("FormulaExplorer_QueryDependents", "A1")).Contains("Remote!A1"), "Closing workbook removes indexed external dependents");
            if (args.Contains("--load-test"))
            {
                var load = (Excel.Worksheet)workbook.Worksheets.Add(After: calc); load.Name = "Load"; load.Activate();
                foreach (var count in new[] { 100000, 1000000 })
                {
                    excel.Calculation = Excel.XlCalculation.xlCalculationManual; load.Range["A1:A" + count].Value2 = 3d; load.Range["B1:B" + count].FormulaR1C1 = "=RC[-1]+1"; excel.Calculate(); excel.Calculation = Excel.XlCalculation.xlCalculationAutomatic;
                    excel.Run("FormulaExplorer_RefreshIndex"); Pump(1200); excel.Run("FormulaExplorer_PauseIndex"); Pump(300); Assert(((string)excel.Run("FormulaExplorer_Diagnostics")).StartsWith("Индексация приостановлена"), "Pause index during load " + count);
                    workbook.Saved = true; var watch = Stopwatch.StartNew(); excel.Run("FormulaExplorer_RefreshIndex"); WaitIndex(excel); var seconds = watch.Elapsed.TotalSeconds;
                    var times = new double[25]; for (var i = 0; i < times.Length; i++) { watch.Restart(); var dependents = (string)excel.Run("FormulaExplorer_QueryDependents", "A" + (i * 7919 % count + 1)); times[i] = watch.Elapsed.TotalMilliseconds; Assert(dependents.StartsWith("Ready|") && dependents.Contains("Load!B"), "Indexed dependent in load book"); }
                    Array.Sort(times);
                    Console.WriteLine("EXCEL_BENCH formulas=" + count + " initial_seconds=" + seconds.ToString("F2", System.Globalization.CultureInfo.InvariantCulture) + " query_p95_ms=" + times[23].ToString("F2", System.Globalization.CultureInfo.InvariantCulture)); Assert(workbook.Saved, "Load indexing leaves Saved unchanged");
                }
                load.Range["B1"].Formula = "=A2+1"; Pump(1200); WaitIndex(excel); Assert(!((string)excel.Run("FormulaExplorer_QueryDependents", "A1")).Contains("Load!B1"), "Incremental change removes stale edge");
                return 0;
            }
            model.Range["H6"].Select(); excel.Calculate(); Pump(1500); workbook.Saved = true; excel.Run("FormulaExplorer_RefreshIndex"); Pump(2000); Assert(workbook.Saved, "Background index leaves Saved unchanged");
            var fill = model.Range["H6"].Interior.Color; var formula = model.Range["H6"].Formula;
            excel.Run("FormulaExplorer_FormulaMap"); Pump(600); Console.WriteLine("SAVED before diagnostics=" + workbook.Saved); Console.WriteLine(excel.Run("FormulaExplorer_Diagnostics")); excel.Run("FormulaExplorer_FormulaMap"); Pump(300); Console.WriteLine(excel.Run("FormulaExplorer_Diagnostics"));
            Console.WriteLine("MAP before fill=" + fill + " after=" + model.Range["H6"].Interior.Color + " saved=" + workbook.Saved + " formula_equal=" + Equals(formula, model.Range["H6"].Formula));
            Assert(Equals(fill, model.Range["H6"].Interior.Color) && Equals(formula, model.Range["H6"].Formula), "Formula Map leaves content and style unchanged");
            Assert(workbook.Saved, "Formula Map leaves Saved unchanged");
            model.Range["H6"].Select(); excel.ActiveWindow.ScrollRow = 1; excel.ActiveWindow.ScrollColumn = 1; workbook.Saved = true;
            excel.Run("FormulaExplorer_Navigate", "H1"); Assert(excel.ActiveWindow.ScrollRow == 1 && excel.ActiveWindow.ScrollColumn == 1, "Visible target preserves scroll position");
            model.Range["H6"].Select(); excel.ActiveWindow.View = Excel.XlWindowView.xlPageBreakPreview; excel.ActiveWindow.Zoom = 70; workbook.Saved = true;
            excel.Run("FormulaExplorer_Navigate", "H1"); Assert(excel.ActiveWindow.ScrollRow == 1 && excel.ActiveWindow.ScrollColumn == 1, "Page-break preview target preserves scroll position"); model.Range["H6"].Select();
            excel.Run("FormulaExplorer_Precedents"); Pump(1800); Assert(workbook.Saved, "Tracing leaves Saved unchanged");
            var tree = (string)excel.Run("FormulaExplorer_TraceState"); Assert(tree.Contains("1:IF:") && !tree.Contains(";2:"), "Trace opens one level deep, with function arguments collapsed");
            Assert((string)excel.Run("FormulaExplorer_TraceMode") == "Precedents", "Precedents mode routed independently");
            excel.Run("FormulaExplorer_TraceKey", 39); Pump(100); excel.Run("FormulaExplorer_TraceKey", 39); Pump(300);
            Assert(((string)excel.Run("FormulaExplorer_TraceState")).Contains(";2:"), "Right arrow loads deeper precedents only on request");
            excel.Run("FormulaExplorer_TraceKey", 27); Pump(300);
            Assert(((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("requested=False;cells=0"), "Closing trace clears index memory");
            // The inspected IF returns an average from the other sheet.
            // Esc on that sheet keeps the inspected range in version 1.1.
            model.Activate();
            model.Range["A1"].Select(); excel.Run("FormulaExplorer_Dependents"); WaitIndex(excel,30);
            Assert((string)excel.Run("FormulaExplorer_TraceMode") == "Dependents", "Dependents mode routed independently");
            Pump(400); Assert(!((string)excel.Run("FormulaExplorer_TraceState")).Contains(";2:"), "Dependents also opens only one level");
            Assert(((string)excel.Run("FormulaExplorer_TraceState")).Contains("1:B1:"), "Dependents root lists consuming cells");
            excel.Run("FormulaExplorer_TraceKey", 27); Pump(300);
            model.Range["H6"].Select(); excel.Run("FormulaExplorer_Precedents"); Pump(300); Console.WriteLine("TREE " + tree); Console.WriteLine("PERF " + excel.Run("FormulaExplorer_Performance"));
            excel.Run("FormulaExplorer_ResizeTrace", 640d, 420d); Pump(200); Assert(((string)excel.Run("FormulaExplorer_TraceState")).StartsWith("640x420|"), "Trace window shrinks and lays out content");
            excel.Run("FormulaExplorer_ResizeTrace", 380d, 180d); Pump(200); Assert(((string)excel.Run("FormulaExplorer_TraceState")).StartsWith("380x180|"), "Trace window reaches compact minimum 380x180");
            excel.Run("FormulaExplorer_ResizeTrace", 900d, 600d); Pump(200); Assert(((string)excel.Run("FormulaExplorer_TraceState")).StartsWith("900x600|"), "Trace window expands and lays out content");
            var testWindow = excel.ActiveWindow; testWindow.SplitRow = 3; testWindow.SplitColumn = 2; testWindow.FreezePanes = true;
            foreach (var zoom in new[] { 70, 100, 120 }) { testWindow.Zoom = zoom; Pump(350); var overlay = (string)excel.Run("FormulaExplorer_OverlayState"); Console.WriteLine("OVERLAY zoom=" + zoom + " " + overlay); Assert(overlay.Contains("errors=0;"), "Frozen panes coordinate conversion at zoom " + zoom); }
            testWindow.Zoom = 70; Marshal.ReleaseComObject(testWindow);
            excel.Run("FormulaExplorer_ResizeTrace",620d,280d);
            if (interactive) { excel.Visible = true; workbook.Windows[1].Visible = true; }
            Console.WriteLine("READY for keyboard / overlay inspection. All automatic integration checks passed. Visible=" + excel.Visible + " HWND=" + excel.Hwnd + " book=" + workbook.Name);
            if (interactive) { Console.WriteLine("Interactive demo retained for UI inspection; close its Excel window when finished."); var wait = Stopwatch.StartNew(); while (wait.Elapsed.TotalMinutes < 20 && !File.Exists(Path.Combine(artifacts, "stop-excel-demo"))) { Pump(200); try { if (excel.Workbooks.Count == 0) break; if (File.Exists(Path.Combine(artifacts, "capture-excel-state"))) { Console.WriteLine("UI_STATE " + ((Excel.Worksheet)excel.ActiveSheet).Name + "!" + excel.ActiveCell.Address + " " + excel.Run("FormulaExplorer_Performance")); File.Delete(Path.Combine(artifacts, "capture-excel-state")); } } catch (COMException) { break; } } }
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine("FAIL " + e); return 1; }
        finally
        {
            if (workbook != null) { try { workbook.Close(false); } catch (COMException) { } Marshal.ReleaseComObject(workbook); }
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect(); GC.WaitForPendingFinalizers();
            if (excel != null) { try { excel.Quit(); } catch (COMException) { } Marshal.ReleaseComObject(excel); }
            GC.Collect(); GC.WaitForPendingFinalizers();
            if (isolated != null) try { Directory.Delete(isolated, true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
    }
    private static void CopyDirectory(string source, string target)
    { Directory.CreateDirectory(target); foreach (var file in Directory.GetFiles(source)) File.Copy(file, Path.Combine(target, Path.GetFileName(file))); foreach (var directory in Directory.GetDirectories(source)) CopyDirectory(directory, Path.Combine(target, Path.GetFileName(directory))); }
}
