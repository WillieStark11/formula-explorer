using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class TargetSearchRegression
{
    private static void Pump(int ms){var w=Stopwatch.StartNew();do{Application.DoEvents();Thread.Sleep(2);}while(w.ElapsedMilliseconds<ms);}
    private static void Check(bool value,string text){if(!value)throw new Exception(text);Console.WriteLine("PASS "+text);}
    private static string Query(Excel.Application app,Excel.Worksheet sheet,string address,bool partial=false)
    {
        sheet.Activate();sheet.Range[address].Select();app.Run("FormulaExplorer_Dependents");var w=Stopwatch.StartNew();string tree="";
        while(w.Elapsed.TotalSeconds<30)
        {
            Pump(10);tree=(string)app.Run("FormulaExplorer_TraceState");var status=(string)app.Run("FormulaExplorer_Diagnostics");
            if(tree.Contains(";1:") && status.StartsWith(partial?"Частичный анализ":"Индекс готов"))break;
        }
        Check(w.Elapsed.TotalSeconds<30,"Targeted search completes");
        Check(!tree.Contains(";2:"),"One initial level");
        app.Run("FormulaExplorer_TraceKey",27);Pump(150);
        Check(((string)app.Run("FormulaExplorer_PrivacyState")).Contains("requested=False;cells=0"),"Search data cleared on close");return tree;
    }
    internal static void Run(Excel.Application app,Excel.Workbook book)
    {
        var model=(Excel.Worksheet)book.Worksheets["Model"];var calc=(Excel.Worksheet)book.Worksheets["SMB Calc"];
        calc.Range["A1"].Formula="=Model!A1";calc.Range["B1"].Formula="=SUM(Model!A:A)";
        book.Names.Add("TargetAlias",RefersTo:"=Model!$A$1");calc.Range["C1"].Formula="=TargetAlias";
        calc.Range["D1"].Formula="=INDIRECT(\"'Model'!A1\")";calc.Range["E1"].Formula="=OFFSET(Model!A1,0,0)";
        calc.Range["F1"].Value2="'=Model!A1";
        var first=(Excel.Worksheet)book.Worksheets.Add(After:calc);first.Name="FirstCell";
        first.Range["A1"].Formula="=Model!A1";first.Range["B2"].Value2="end";
        var other=app.Workbooks.Add();var remote=(Excel.Worksheet)other.Worksheets[1];remote.Name="Remote";
        remote.Range["A1"].Formula="='["+book.Name+"]Model'!A1";
        try
        {
            book.Activate();book.Saved=true;
            var tree=Query(app,model,"A1");
            Check(tree.Contains("'SMB Calc'!A1:E1"),"Five adjacent cross-sheet, named and dynamic targets form a single range");
            Check(tree.Contains("'FirstCell'!A1"),"First occupied A1 is included in scan bounds");
            Check(tree.Contains("Remote!A1"),"Open-workbook dependency included");
            Check(!tree.Contains("'SMB Calc'!F1"),"Literal text beginning with equals is not a formula");
            Check(book.Saved,"Targeted search leaves Saved unchanged");
        }
        finally{other.Close(false);Marshal.ReleaseComObject(remote);Marshal.ReleaseComObject(other);}
        Check(!Query(app,model,"A1").Contains("Remote!A1"),"Closed workbook removed");
        calc.Range["D1"].Formula="=INDIRECT(\"'Model'!A2\")";
        var afterEdit=Query(app,model,"A1");
        Check(afterEdit.Contains("'SMB Calc'!A1:C1") && afterEdit.Contains("'SMB Calc'!E1") && !afterEdit.Contains("A1:E1"),"Computed target edit leaves a gap at D1");
        var one=(Excel.Worksheet)book.Worksheets.Add(After:book.Worksheets[book.Worksheets.Count]);one.Name="Three1";
        var two=(Excel.Worksheet)book.Worksheets.Add(After:one);two.Name="Three2";
        var three=(Excel.Worksheet)book.Worksheets.Add(After:two);three.Name="Three3";
        two.Range["A1"].Value2=42d;calc.Range["G1"].Formula="=SUM(Three1:Three3!A1)";
        Check(Query(app,two,"A1").Contains("'SMB Calc'!G1"),"Interior sheet of 3D reference included");
        model.Range["A10:B12"].Value2=new object[,]{{"Key","Amount"},{"x",2d},{"y",3d}};
        var table=model.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange,model.Range["A10:B12"],Type.Missing,Excel.XlYesNoGuess.xlYes);table.Name="TargetTestTable";
        calc.Range["H1"].Formula="=SUM(TargetTestTable[Amount])";
        Check(Query(app,model,"B11").Contains("'SMB Calc'!H1"),"Structured table reference included");
        model.Range["Z1"].Formula="=UnknownDependent(A1)";
        Check(Query(app,model,"A1",true).Contains("Поиск выполнен частично"),"Unsupported UDF keeps explicit references and partial status");
        Console.WriteLine("Targeted dependency regression completed");
    }
    internal static void Load(Excel.Application app,Excel.Workbook book)
    {
        var load=(Excel.Worksheet)book.Worksheets.Add(After:book.Worksheets[book.Worksheets.Count]);load.Name="TargetLoad";load.Range["A1"].Value2=1d;
        foreach(var count in new[]{100000,1000000})
        {
            load.Range["B1:B"+count].FormulaR1C1="=RC[-1]+1";
            var watch=Stopwatch.StartNew();var tree=Query(app,load,"A1");
            Console.WriteLine("TARGET_LOAD formulas="+count+" elapsed_ms_including_close="+watch.ElapsedMilliseconds);
            Check(tree.Contains(";1:B1:"),"Large sheet finds the correct direct dependent");
            Check(!tree.Contains(";1:B2:"),"Large sheet excludes unrelated rows");
        }
    }
}
