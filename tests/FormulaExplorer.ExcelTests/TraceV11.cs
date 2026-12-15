using System;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

internal static class TraceV11
{
    private static Excel.Application app = null!;
    private static Excel.Workbook book = null!;
    private static Excel.Worksheet Sheet(string name) => (Excel.Worksheet)book.Worksheets[name];
    private static string Read(string name = "TraceState") => (string)app.Run("FormulaExplorer_" + name);
    private static void Check(bool ok, string description)
    {
        if (!ok) throw new Exception(description + " | " + Read() + " | " + Read("Diagnostics"));
        Console.WriteLine("PASS " + description);
    }
    private static void Wait(Func<bool> done, string description)
    {
        var clock = Stopwatch.StartNew();
        do { Thread.Sleep(12); if (done()) return; } while (clock.Elapsed.TotalSeconds < 55);
        throw new TimeoutException(description + " | " + Read() + " | " + Read("TraceFocus") + " | " + Read("Diagnostics"));
    }
    private static void Key(int key) { app.Run("FormulaExplorer_TraceKey", key); Thread.Sleep(105); }
    private static void Close(int key = 27)
    {
        Key(key);
        Wait(() => Read() == "closed", "Close");
        Check(Read("OverlayState").Contains("temporary=0;"), "Overlay removed");
    }
    private static string Open(string sheet, string address, bool reverse, string expected, string? second = null)
    {
        var ws = Sheet(sheet);
        ws.Activate();
        Excel.Range area = ws.Range[address];
        if (second != null) area = app.Union(area, ws.Range[second]);
        area.Select();
        var clock = Stopwatch.StartNew();
        app.Run(reverse ? "FormulaExplorer_Dependents" : "FormulaExplorer_Precedents");
        Wait(() => Read("TraceFocus").Contains("visible=True"), "Trace opened " + address);
        var visible = clock.ElapsedMilliseconds;
        Wait(() => Read().Contains(expected), "Result " + expected);
        var elapsed = clock.ElapsedMilliseconds;
        var state = Read();
        Console.WriteLine($"{sheet}!{address} reverse={reverse} visible={visible}ms result={elapsed}ms {state.Substring(0, Math.Min(400, state.Length))}");
        return state;
    }
    internal static void Run(Excel.Application excel, Excel.Workbook workbook, string mode)
    {
        app = excel; book = workbook;
        if (mode == "--v11-synthetic") Synthetic();
        else if (mode == "--v11-ranges") Ranges();
        else if (mode == "--v11-edges") BranchesAndWarnings();
        else if (mode == "--v11-nav-bench" || mode == "--v11-nav-new") NavigationTiming();
        else if (mode == "--v11-compare") Compare();
        else throw new ArgumentException("Unknown test mode: " + mode);
        Console.WriteLine(Read("Performance"));
    }

    private static string Details() => Read("TraceDetails");
    private static void Expand()
    {
        Key(40); Key(39);
        Wait(() => Read().Contains(";2:"), "Expand first function");
    }
    private static void Compare()
    {
        var p = Open("Branches", "B14:B15", false, ";1:");
        Check(Details().StartsWith("Range|Count\n0|B14:B15|2|") && p.Contains("A14:A15") && p.Contains("H7"), "Arixcel reference B14:B15, two input groups");
        Close();
        var d = Open("Branches", "B14:B15", true, ";1:");
        Check(Details().StartsWith("Range|Count\n0|B14:B15|5|") && d.Contains("C14:C15") && d.Contains("D14:D15") &&
            d.Contains("'Conditions'!C14:C15") && d.Contains("'Totals'!B7") && d.Contains("'Arithmetic'!F21"), "Arixcel reference B14:B15, five dependent groups");
        Close();
    }

    private static void Synthetic()
    {
        var ws = (Excel.Worksheet)book.Worksheets[1];
        ws.Name = "Cases";
        ws.Range["A1:C5"].Value2 = new object[,] { { 1,10,100 }, { 2,20,200 }, { 3,30,300 }, { 4,40,400 }, { 5,50,500 } };
        ws.Range["E1"].Formula = @"=IF(AND(A1=1,A2>0),SUMIFS(B1:B5,A1:A5,"">2""),IF(A1=1,5,7))";
        ws.Range["E2"].Formula = "=SUM(INDEX(C1:C5,MATCH(3,A1:A5,0)),VLOOKUP(2,A1:C5,3,FALSE),HLOOKUP(10,A1:C5,3,FALSE),OFFSET(A1,2,1),MATCH(3,A1:A5,0))";
        ws.Range["E3"].Formula = "=IFERROR(VLOOKUP(2,A1:B5,3,FALSE),-1)";
        ws.Range["E4"].Formula = "=SUM(A1:INDEX(A3:A5,2))";
        ws.Range["E5"].Formula = "=SUMIF(A1:A5,\">2\",B1)";
        ws.Range["E6"].Formula = "=SUM(SUMIFS(B1:B5,A1:A5,\">2\"),AVERAGEIFS(B1:B5,A1:A5,\">2\"),SUMIF(A1:A5,\">2\",B1),COUNTA(B1:B5),SUMPRODUCT(--(A1:A5>2),B1:B5),AVERAGE(B1:B5))";
        ws.Range["E7"].Formula = "=IF(A1=1,IF(A2=2,5,5),IF(A1=1,5,5))";
        ws.Range["F1"].Value2 = .15231; ws.Range["F1"].NumberFormat = "0%";
        ws.Range["F2"].Value2 = 1234567.89; ws.Range["F2"].NumberFormat = "#,##0,";
        ws.Range["F3"].Value2 = new DateTime(2032,3,31).ToOADate(); ws.Range["F3"].NumberFormat = "dd.mm.yyyy"; ws.Range["F:F"].ColumnWidth = 17;
        ws.Range["F4"].Value2 = "Text"; ws.Range["F5"].Value2 = true;
        ws.Range["F6"].Formula = "=1/0";
        ws.Range["G1"].Formula = "=SUM(F1:F6)";
        ws.Range["H3"].Formula = "=SUMIF(A1:A5,\">2\",B1)";
        ws.Range["J3"].Formula = "=SUM(A1:INDEX(A3:A5,2))";
        Open("Cases", "E1", false, "1:IF");
        Expand();
        Check(Details().Contains("120,00|B3:B5|True"), "Chosen SUMIFS with immediate location");
        Key(40); Key(40); Key(40); Key(39);
        var rows = Details().Split('\n');
        Console.WriteLine(Details());
        app.Run("DepthTest_TraceView", "snapshot");
        Check(rows.Any(r => r.StartsWith("3|5|")) && rows.Count(r => r.EndsWith("|True")) == 1, "Inactive nested IF is not bold");
        Close();
        Open("Cases", "E7", false, "1:IF");
        Expand(); Key(40); Key(40); Key(39);
        Check(Details().Split('\n').Count(r => r.StartsWith("3|5|") && r.EndsWith("|True")) == 1, "Only the selected argument is bold for equal values");
        Close();
        Open("Cases", "E2", false, "1:SUM");
        Expand(); Console.WriteLine(Details());
        Check(((Excel.Range)app.Selection).Cells.Count == 4, "Four unique addresses selected for the compound SUM");
        var results = Details().Split('\n').Where(r => r.StartsWith("2|")).Select(r => r.Split('|')).ToArray();
        Check(results.Select(r => r[4]).SequenceEqual(new[] { "C3","C2","B3","B3","A3" }) &&
              results.Select(r => r[3]).SequenceEqual(new[] { "300,00","200,00","30,00","30,00","3,00" }), "Five results and locations match Arixcel on expansion");
        Close();
        Open("Cases", "E3", false, "1:IFERROR");
        Expand();
        Check(!Read().Contains("C2") && Details().Contains("#REF!") && Details().Contains("(1,00)||True"), "Out-of-bounds VLOOKUP has no target and IFERROR uses fallback");
        Close();
        Open("Cases", "E4", false, "1:SUM"); Expand();
        Check(Read().Contains("A1:A4"), "Full dynamic interval in location");
        Close();
        Check(Open("Cases", "A2", true, "1:E").Contains("1:J3:"), "Dynamic interval includes interior source A2"); Close();
        Check(Open("Cases", "B3", true, "1:E").Contains("1:H3:"), "Resized SUMIF output includes B3"); Close();
        Open("Cases", "E6", false, "1:SUM"); Expand(); Console.WriteLine(Details());
        Check(Read().Contains("435,00") && Details().Contains("40,00|B3:B5"), "Composite aggregate and average match Excel");
        Close();
        foreach (var t in new[] { "F1:15,23%", "F2:1 234,57", "F3:31.03.2032", "F4:Text", "F5:TRUE", "F6:#DIV/0!" })
        {
            var address = t.Split(':')[0];
            Check(Open("Cases", address, false, "0:" + address + ":").Contains(t), "Display " + t);
            Close();
        }
        Open("Cases", "E1", false, "1:IF");
        ws.Range["A1"].Value2 = 10d;
        Wait(() => Read().Contains("E1:7,00:"), "Rebuild after edit");
        Expand();
        Check(!Details().Contains("120,00|B3:B5|True"), "Stale result removed on edit");
        Close();
        ws.Range["K1:K3"].FormulaR1C1 = "=RC[-10]";
        ws.Range["K1:K3"].Interior.Color = 0xADFEBA;
        Open("Cases", "K1:K3", false, "A1:A3"); Key(40);
        Wait(() => Convert.ToInt32(ws.Range["A1:A3"].Interior.Color) == 0xFFCC66, "Range destination blue");
        app.Run("DepthTest_TraceView", "close");
        Wait(() => Read() == "closed", "Close via X");
        Check(Convert.ToInt32(ws.Range["K1:K3"].Interior.Color) == 0xADFEBA &&
            ((Excel.Range)app.Selection).Address[false,false] == "A1:A3" && Read("OverlayState").Contains("temporary=0;"), "X keeps destination and restores source fill");
    }

    private static void BranchesAndWarnings()
    {
        var ws = (Excel.Worksheet)book.Worksheets[1];
        ws.Name = "Choices";
        ws.Range["A1"].Value2 = 10d;
        ws.Range["A2"].Value2 = 10d;
        void Branch(string formula, string? element)
        {
            ws.Range["C1"].Formula = "=" + formula;
            Open("Choices", "C1", false, ";1:");
            Expand();
            // Excel 2021 inserts an implicit intersection node when a legacy
            // Formula assignment can return a reference, for example @IFS.
            var depth = "2|";
            if (Read().Contains(";1:@"))
            {
                Key(40); Key(39);
                Wait(() => Read().Contains(";3:"), "Expand underlying function");
                depth = "3|";
            }
            var active = Details().Split('\n').Where(r => r.StartsWith(depth) && r.EndsWith("|True")).Select(r => r.Split('|')[1]).ToArray();
            Check(element == null ? active.Length == 0 : active.SequenceEqual(new[] { element }), "Chosen branch " + formula);
            Close();
        }
        Branch("IF(A1=A2,A2,A1)", "A2");
        Branch("IFNA(NA(),A2)", "A2");
        Branch("IFERROR(A1,A2)", "A1");
        Branch("IFS(FALSE,A1,TRUE,A2)", "A2");
        Branch("SWITCH(2,1,A1,2,A2,0)", "A2");
        Branch("SWITCH(NA(),1,A1,A2)", null);
        Branch("CHOOSE(2,A1,A2)", "A2");
        Branch("IF(1/0,A1,A2)", null);
        ws.Range["E2"].Formula = "=A1";
        ws.Range["E3"].Value2 = "'=C1";
        ws.Range["E4"].Formula = "=A2";
        var mixed = Open("Choices", "E1:E4", false, "A1:A2");
        Check(!mixed.Contains("C1") && mixed.Split(';').Length == 2, "Blank first cell and leading equals text");
        Close();
        ws.Range["H3"].Formula = "=UnknownDependent(A1)";
        var warning = Open("Choices", "A1", true, "Поиск выполнен частично");
        Check(warning.Contains("1:H3:"), "Unrecognised function preserves explicit reference");
        int last = warning.Split(';').Length - 1;
        for (int i = 0; i < last; i++) Key(40);
        Key(39);
        Check(Read().Contains("H3 —") && Read().IndexOf("UnknownDependent", StringComparison.OrdinalIgnoreCase) >= 0, "Expandable warning gives address and reason");
        Close();
    }

    private static void NavigationTiming()
    {
        var ws = (Excel.Worksheet)book.Worksheets[1];
        ws.Name = "Movement";
        ws.Range["A1:A30"].Value2 = 4d;
        ws.Range["B1"].Formula = "=SUM(" + string.Join(",", Enumerable.Range(1, 30).Select(i => "A" + i)) + ")";
        Open("Movement", "B1", false, "1:SUM");
        Expand();
        Wait(() => Read().Contains("2:A30:"), "All arguments");
        for (int i = 1; i <= 30; i++)
        {
            app.Run("FormulaExplorer_TraceKey", 40);
            Wait(() => app.ActiveCell.Address[false, false] == "A" + i, "Down to A" + i);
        }
        for (int i = 29; i >= 1; i--)
        {
            app.Run("FormulaExplorer_TraceKey", 38);
            Wait(() => app.ActiveCell.Address[false, false] == "A" + i, "Up to A" + i);
        }
        Close();
        Check(app.ActiveCell.Address[false, false] == "B1", "Navigation returns to origin");
    }

    private static void Ranges()
    {
        var ws = (Excel.Worksheet)book.Worksheets[1];
        ws.Name = "Scale";
        ws.Range["A1:A10000"].Value2 = 5d;
        ws.Range["B1:B10000"].FormulaR1C1 = "=RC[-1]+1";
        ws.Range["C1:C10000"].FormulaR1C1 = "=RC[-1]*2";
        foreach (var n in new[] { 10, 100, 1000, 10000 })
        {
            foreach (var reverse in new[] { false, true })
            {
                var target = reverse ? "C1:C" + n : "A1:A" + n;
                var state = Open("Scale", "B1:B" + n, reverse, target);
                Check(state.Split(';').Length == 2 && Details().Contains("|1|||False"), "Single group " + target);
                Key(40);
                Wait(() => ((Excel.Range)app.Selection).Address[false,false] == target, "Navigate whole target " + target);
                Close();
            }
        }
        Open("Scale", "B:B", false, "A1:A10000");
        Close();
        ws.Range["B1:B10000"].Select();
        app.Run("FormulaExplorer_Dependents");
        app.Run("FormulaExplorer_PauseIndex");
        Thread.Sleep(150);
        Close();
        Check(Read("PrivacyState").Contains("requested=False;cells=0"), "Cancellation releases temporary search state");
    }
}
