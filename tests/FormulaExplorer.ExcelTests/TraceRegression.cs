using System;
using System.Diagnostics;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class TraceRegression
{
    private static void Pump(int milliseconds)
    { var clock = Stopwatch.StartNew(); while (clock.ElapsedMilliseconds < milliseconds) { Application.DoEvents(); Thread.Sleep(10); } }
    private static void Check(bool condition, string message)
    { if (!condition) throw new Exception(message); Console.WriteLine("PASS " + message); }
    private static string Tree(Excel.Application excel) => (string)excel.Run("FormulaExplorer_TraceState");
    private static void Wait(Excel.Application excel, Func<bool> done, string message)
    { var clock = Stopwatch.StartNew(); while (!done() && clock.Elapsed.TotalSeconds < 45) Pump(50); Check(done(), message); }
    private static void Close(Excel.Application excel)
    { excel.Run("FormulaExplorer_TraceKey", 27); Wait(excel, () => Tree(excel) == "closed", "Esc closes trace without waiting for index"); Pump(250); }
    internal static void Run(Excel.Application excel, Excel.Workbook book)
    {
        var sheet = (Excel.Worksheet)book.Worksheets["Model"];
        sheet.Activate(); sheet.Range["A1"].Select();
        // A cold search used to cache a permanent 'Index stale' leaf here.
        excel.Run("FormulaExplorer_Dependents"); excel.Run("FormulaExplorer_PauseIndex"); Pump(200); Console.WriteLine(excel.Run("FormulaExplorer_Diagnostics"));
        Check(((string)excel.Run("FormulaExplorer_Diagnostics")).StartsWith("Индексация приостановлена"), "Cold search can be paused");
        Check(!Tree(excel).Contains("Индекс устарел") && !Tree(excel).Contains("Зависимых ячеек нет"), "Pending search shows no stale/error or premature empty result");
        excel.Run("FormulaExplorer_ResumeIndex");
        Wait(excel, () => Tree(excel).Contains("1:B1:"), "Cold search populates root automatically after resume");
        Check(!Tree(excel).Contains(";2:"), "Dependents initially opens exactly one level");
        excel.Run("FormulaExplorer_ResumeIndex"); Pump(100);
        Check(((string)excel.Run("FormulaExplorer_Diagnostics")).StartsWith("Индекс готов"), "Resume on completed search is harmless");
        Close(excel);
        // Reopening must await a fresh generation, including edits before completion.
        sheet.Range["C1:C3000"].Formula = "=$A$1+1";
        sheet.Range["A1"].Select(); excel.Run("FormulaExplorer_Dependents"); excel.Run("FormulaExplorer_PauseIndex");
        sheet.Range["B1"].Formula = "=A2+2"; excel.Run("FormulaExplorer_ResumeIndex");
        Wait(excel, () => Tree(excel).Contains("1:C1:C3000:"), "Edit during pending search is included in the grouped result");
        Check(!Tree(excel).Contains("1:B1:"), "Old dependency is not returned as current after edit");
        Check(!Tree(excel).Contains("Следующие 200"), "Continuous range is grouped before paging"); Close(excel);
        sheet.Range["A1"].Select(); excel.Run("FormulaExplorer_Dependents"); excel.Run("FormulaExplorer_PauseIndex"); Close(excel);
        Check(((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("requested=False;cells=0"), "Closing pending search clears request and index memory");
        sheet.Range["B1"].Formula = "=A1+2"; sheet.Range["B1"].Select(); excel.Run("FormulaExplorer_Precedents"); Pump(200);
        Check(Tree(excel).Contains("1:A1:") && Tree(excel).Contains(";1:2:") && !Tree(excel).Contains(";2:"), "Direct operands appear under the cell");
        excel.Run("FormulaExplorer_TraceKey", 40); Pump(150);
        Console.WriteLine(excel.Run("FormulaExplorer_Diagnostics")); Console.WriteLine(excel.Run("FormulaExplorer_TraceFocus")); Check(((string)excel.Run("FormulaExplorer_TraceFocus")).Contains("selected=1"), "Down selects next tree row");
        excel.Run("FormulaExplorer_TraceKey", 39); Pump(150); Check(!Tree(excel).Contains(";2:"), "Right stops at referenced cell");
        excel.Run("FormulaExplorer_TraceKey", 37); Pump(100); Check(((string)excel.Run("FormulaExplorer_TraceFocus")).Contains("selected=0"), "Left returns to parent");
        excel.Run("FormulaExplorer_TraceKey", 38); Pump(100); Check(((string)excel.Run("FormulaExplorer_TraceFocus")).Contains("selected=0"), "Up selects previous tree row");
        Close(excel); Check(excel.ActiveCell.Address == "$B$1", "Esc restores source cell");
        excel.Run("FormulaExplorer_Precedents"); Pump(150); excel.Run("FormulaExplorer_TraceKey", 40); Pump(150); excel.Run("FormulaExplorer_TraceKey", 13);
        Wait(excel, () => Tree(excel) == "closed", "Enter closes trace"); Check(excel.ActiveCell.Address == "$A$1", "Enter keeps inspected cell");
        Console.WriteLine("Trace regression completed");
    }
    internal static void PrecedentsTiming(Excel.Application excel, Excel.Workbook book)
    {
        var model = (Excel.Worksheet)book.Worksheets["Model"];
        var sparse = (Excel.Worksheet)book.Worksheets.Add(After: book.Worksheets[book.Worksheets.Count]); sparse.Name = "SparseModel";
        var formulas = new object[600,100];
        for (var row = 0; row < 600; row += 2) for (var col = 0; col < 100; col += 2) formulas[row,col] = "=Model!$H$6+1";
        sparse.Range["A1:CV600"].Formula = formulas;
        model.Activate(); model.Range["H6"].Select(); book.Saved = true;
        for (var attempt = 0; attempt < 4; attempt++)
        {
            var timer = Stopwatch.StartNew(); excel.Run("FormulaExplorer_Precedents");
            Wait(excel, () => Tree(excel).Contains("1:IF:"), "One-level IF tree appears without dependency search");
            Console.WriteLine("PRECEDENTS_OPEN attempt=" + attempt + " milliseconds=" + timer.ElapsedMilliseconds + " unrelated_formulas=15000");
            Check(!Tree(excel).Contains(";2:"), "Function arguments stay collapsed on opening");
            Check(((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("requested=False;cells=0"), "Explore Precedents neither starts nor waits for the workbook index");
            Check(book.Saved, "Opening formula tree leaves Saved unchanged"); Close(excel);
        }
    }
}
