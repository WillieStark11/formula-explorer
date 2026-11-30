using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class DepthComparison
{
    internal static Excel.Workbook Create(Excel.Application app, string artifacts)
    {
        var book = app.Workbooks.Add();
        var guide = (Excel.Worksheet)book.Worksheets[1]; guide.Name = "ReadMe";
        var chain = Add(book, "Chain"); var branches = Add(book, "Branches");
        var conditions = Add(book, "Conditions"); var totals = Add(book, "Totals");
        guide.Range["A1:D1"].Merge(); guide.Range["A1"].Value2 = "Trace depth — Formula Explorer / Arixcel";
        guide.Range["A3:D3"].Value2 = new object[,] {{"Case", "Start cell", "What to compare", "Expected direct dependents"}};
        guide.Range["A4:D9"].Value2 = new object[,] {
            {"Simple chain", "Chain!H7", "A7 → B7 → ... → P7; inspect both directions", "I7 only"},
            {"Fan-out + diamond", "Branches!H7", "24 direct branches, then downstream totals", "B10:B33 and Totals!B7"},
            {"Nested functions", "Conditions!H7", "IF / SUMIFS / IFERROR / INDEX / MATCH", "I7 and Totals!D7"},
            {"Range aggregation", "Totals!B7", "SUM of 24 branches; compare range grouping", "C7 only"},
            {"Arithmetic precedence", "Chain!H9", "A7+B7*C7-D7/E7; compare operator nodes", "none"},
            {"Exact shortcuts", "Any above", "Precedents: Ctrl+Tab / Ctrl+Q; Dependents: Ctrl+Shift+Tab / Ctrl+Shift+Q", "Expand one node at a time"}};
        guide.Range["A12:D12"].Merge(); guide.Range["A12"].Value2 = "Synthetic data only. No client workbook data or external links.";
        guide.Range["A:A"].ColumnWidth=25;guide.Range["B:B"].ColumnWidth=23;guide.Range["C:C"].ColumnWidth=70;guide.Range["D:D"].ColumnWidth=35;
        guide.Range["A4:D9"].WrapText=true;guide.Range["A4:D9"].RowHeight=43;
        chain.Range["A1:P1"].Merge();chain.Range["A1"].Value2="CHAIN: one direct neighbour per level";
        chain.Range["A7"].Value2=100d;
        for(var c=2;c<=16;c++) { ((Excel.Range)chain.Cells[6,c]).Value2="Level "+(c-1); ((Excel.Range)chain.Cells[7,c]).FormulaR1C1="=RC[-1]+1"; }
        chain.Range["H9"].Formula="=A7+B7*C7-D7/E7";
        branches.Range["A1:H1"].Merge();branches.Range["A1"].Value2="FAN-OUT: 24 direct rows; deeper links separate";
        branches.Range["F7"].Value2=10d; branches.Range["G7"].Formula="=F7*2";branches.Range["H7"].Formula="=G7+5";
        branches.Range["A9:E9"].Value2=new object[,]{{"Branch","Direct from H7","Second level","Third level","Fourth level"}};
        for(var r=10;r<=33;r++) {
            branches.Range["A"+r].Value2=r-9;
            branches.Range["B"+r].Formula="=$H$7+A"+r;
            branches.Range["C"+r].Formula="=B"+r+"*2";
            branches.Range["D"+r].Formula="=C"+r+"+B"+r;
            branches.Range["E"+r].Formula="=D"+r+"*1.1";
        }
        conditions.Range["A1:H1"].Merge();conditions.Range["A1"].Value2="CONDITIONS: selected branches, filters, lookup";
        conditions.Range["A9:C9"].Value2=new object[,]{{"Region","Year","Value"}};
        for(var r=10;r<=33;r++) {conditions.Range["A"+r].Value2=r%2==0?"East":"West";conditions.Range["B"+r].Value2=2026+(r%3);conditions.Range["C"+r].Formula="=Branches!B"+r;}
        conditions.Range["F7"].Value2=2027d;conditions.Range["G7"].Value2="East";
        conditions.Range["H7"].Formula="=IF(SUMIFS(C10:C33,A10:A33,G7,B10:B33,F7)>0,SUMIFS(C10:C33,A10:A33,G7,B10:B33,F7),IFERROR(INDEX(C10:C33,MATCH(G7,A10:A33,0)),0))";
        conditions.Range["I7"].Formula="=H7*1.2"; conditions.Range["J7"].Formula="=I7+10";
        totals.Range["A1:H1"].Merge();totals.Range["A1"].Value2="TOTALS: ranges, cross-sheet links, downstream steps";
        totals.Range["B7"].Formula="=SUM(Branches!B10:B33)+Branches!H7";
        totals.Range["C7"].Formula="=B7*0.8"; totals.Range["D7"].Formula="=Conditions!H7+C7";
        totals.Range["E7"].Formula="=D7*1.1";totals.Range["F7"].Formula="=SUM(E7,Chain!P7)";
        foreach(Excel.Worksheet s in book.Worksheets) {
            s.Cells.Font.Name="Calibri";s.Cells.Font.Size=11;
            s.Range["A1:P1"].Interior.Color=0x593317;s.Range["A1:P1"].Font.Color=0xFFFFFF;s.Range["A1:P1"].Font.Bold=true;s.Range["1:1"].RowHeight=30;
            if(s.Name!="ReadMe") {s.Columns.ColumnWidth=16;s.Range["A7:P33"].NumberFormat="#,##0.00;(#,##0.00);-";s.Range["H7"].Interior.Color=0x99FFFF;}
        }
        guide.Range["A3:D3"].Font.Bold=true; guide.Range["A3:D3"].Interior.Color=0xEAD9C6;
        app.Calculate();chain.Activate();chain.Range["H7"].Select();app.ActiveWindow.Zoom=100;
        book.SaveAs(Path.Combine(artifacts,"FormulaExplorer-TraceComparison.xlsx"),Excel.XlFileFormat.xlOpenXMLWorkbook);
        Console.WriteLine("CREATED synthetic workbook: 16-cell chain, 24 fan-out branches, conditions and cross-sheet totals");
        return book;
    }
    private static Excel.Worksheet Add(Excel.Workbook b,string name) {var s=(Excel.Worksheet)b.Worksheets.Add(After:b.Worksheets[b.Worksheets.Count]);s.Name=name;return s;}
    internal static void Check(Excel.Application app, Excel.Workbook book)
    {
        string State() => (string)app.Run("FormulaExplorer_TraceState");
        void Wait(Func<bool> ready)
        {
            var timer = Stopwatch.StartNew();
            while (timer.Elapsed.TotalSeconds < 15)
            {
                try { if (ready()) return; }
                catch (System.Runtime.InteropServices.COMException ex) when (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A)) { }
                Application.DoEvents(); Thread.Sleep(30);
            }
            throw new Exception("Trace timeout: " + State());
        }
        void Inspect(string sheet, bool dependents, string first, Action verify)
        {
            var ws = (Excel.Worksheet)book.Worksheets[sheet];
            ws.Activate(); ws.Range["H7"].Select();
            app.Run(dependents ? "FormulaExplorer_Dependents" : "FormulaExplorer_Precedents");
            Wait(() => State().Contains(first) && ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True"));
            verify();
            Console.WriteLine("PASS " + sheet + " " + State());
            app.Run("FormulaExplorer_TraceKey", 27); Wait(() => State()=="closed");
        }
        Inspect("Branches", true, ";1:B10:B33:", () => {
            var tree = State();
            if (!tree.Contains("'Totals'!B7") || tree.Split(';').Length != 3) throw new Exception(tree);
        });
        Inspect("Chain", false, ";1:G7:", () => { if (!State().Contains(";1:1:")) throw new Exception(State()); });
        Inspect("Chain", true, ";1:I7:", () => { if (State().Split(';').Length != 2) throw new Exception(State()); });
        Inspect("Conditions", false, ";1:IF:", () => {
            app.Run("FormulaExplorer_TraceKey", 40);
            Wait(() => ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("selected=1"));
            app.Run("FormulaExplorer_TraceKey", 39);
            Wait(() => State().Contains(";2:IFERROR:") && State().Contains(";2:SUMIFS:"));
        });
        Inspect("Conditions", true, ";1:I7:", () => { if (!State().Contains("'Totals'!D7")) throw new Exception(State()); });
        Inspect("Branches", true, ";1:B10:B33:", () => {
            app.Run("DepthTest_TraceView", "toggle");
            Wait(() => State().Contains(";1:Branches:") && State().Contains(";1:Totals:"));
            if(State().Contains(";2:")) throw new Exception("Sheet groups must open collapsed");
            app.Run("FormulaExplorer_TraceKey", 40);
            app.Run("FormulaExplorer_TraceKey", 39);
            Wait(() => State().Contains(";2:B10:B33:"));
            app.Run("DepthTest_TraceView", "snapshot");
        });
        Inspect("Branches", true, ";1:Totals:", () => {
            if ((string)app.Run("DepthTest_TraceView","state") != "True") throw new Exception("Menu check not restored");
            app.Run("DepthTest_TraceView","toggle"); Wait(() => State().Contains(";1:B10:B33:"));
        });
    }
    internal static void Inspect(Excel.Application app,Excel.Workbook book,string artifacts)
    {
        var command=Path.Combine(artifacts,"depth-demo-command.txt");
        if(File.Exists(command))File.Delete(command);
        Console.WriteLine("READY depth demo HWND="+app.Hwnd);
        var watch=Stopwatch.StartNew();
        while(watch.Elapsed.TotalHours<3)
        {
            Application.DoEvents();Thread.Sleep(40);
            if(!File.Exists(command))continue;
            var parts=File.ReadAllText(command).Trim().Split('|');File.Delete(command);
            if(parts[0]=="stop")break;
            try {
                if(parts[0]=="select") {var s=(Excel.Worksheet)book.Worksheets[parts[1]];s.Activate();s.Range[parts[2]].Select();Console.WriteLine("SELECT "+parts[1]+"!"+parts[2]);}
                if(parts[0]=="capture")Console.WriteLine("TREE "+parts[1]+" "+app.Run("FormulaExplorer_TraceState"));
                if(parts[0]=="resize")app.Run("FormulaExplorer_ResizeTrace",850d,580d);
            } catch(Exception e) {Console.WriteLine("COMMAND ERROR "+e.Message);}
        }
    }
}
