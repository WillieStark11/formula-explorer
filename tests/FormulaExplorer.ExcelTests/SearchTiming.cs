using System;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class SearchTiming
{
    private static void Pump(int ms) { var w=Stopwatch.StartNew(); do { Application.DoEvents(); Thread.Sleep(1); } while(w.ElapsedMilliseconds<ms); }
    internal static void Run(Excel.Application app, Excel.Workbook book)
    {
        var sheet=(Excel.Worksheet)book.Worksheets["Output"]; sheet.Activate(); sheet.Range["H7"].Select();
        Measure(app, book, sheet, "H7", "D7", 4);
        var synthetic=(Excel.Worksheet)book.Worksheets.Add(After:book.Worksheets[book.Worksheets.Count]); synthetic.Name="ExplorerLongTest";
        synthetic.Range["A1"].Value2=2d;
        var formula="=SUM("+string.Join(",",Enumerable.Repeat("IF(A1>0,A1*1.01,0)",100))+")";
        synthetic.Range["H7"].Formula=formula;
        synthetic.Range["D7"].Formula="=H7*2";
        Console.WriteLine("LONG formula_characters="+formula.Length);
        synthetic.Activate(); synthetic.Range["H7"].Select(); Measure(app,book,synthetic,"H7","D7",3);
    }
    private static void Measure(Excel.Application app, Excel.Workbook book, Excel.Worksheet sheet, string address, string expected, int repeats)
    {
        foreach(var mode in new[]{"Precedents","Dependents"}) for(var i=0;i<repeats;i++)
        {
            sheet.Activate(); sheet.Range[address].Select(); var saved=book.Saved;
            var watch=Stopwatch.StartNew(); app.Run("FormulaExplorer_"+mode);
            string tree="",status="";
            while(watch.Elapsed.TotalSeconds<60)
            {
                Pump(1); tree=(string)app.Run("FormulaExplorer_TraceState"); status=(string)app.Run("FormulaExplorer_Diagnostics");
                if(tree.Contains(";1:") && (mode=="Precedents" || status.StartsWith("Индекс готов")) && ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True")) break;
            }
            Console.WriteLine("TIMING sheet="+sheet.Name+" mode="+mode+" attempt="+i+" complete_ms="+watch.ElapsedMilliseconds);
            Console.WriteLine(app.Run("FormulaExplorer_Performance"));
            if(watch.Elapsed.TotalSeconds>=60) throw new Exception("Search timeout: "+status);
            if(mode=="Dependents" && !tree.Contains(";1:"+expected+":")) throw new Exception("Missing expected dependency "+expected);
            if(tree.Contains(";2:")) throw new Exception("More than one initial level");
            if(!((string)app.Run("FormulaExplorer_TraceFocus")).Contains("readyAtShow=True"))throw new Exception("Window appeared before final result was ready");
            if(book.Saved!=saved) throw new Exception("Tracing changed Saved");
            app.Run("FormulaExplorer_TraceKey",27); Pump(200);
            if((string)app.Run("FormulaExplorer_TraceMode")!="closed") throw new Exception("Trace did not close");
        }
        Console.WriteLine("PASS full results, one level, Saved unchanged for "+sheet.Name);
    }
}
