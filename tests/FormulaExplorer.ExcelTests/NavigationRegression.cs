using System;
using System.Runtime.InteropServices;
using Excel=Microsoft.Office.Interop.Excel;

internal static class NavigationRegression
{
    private static void Check(bool pass,string label){if(!pass)throw new Exception(label);Console.WriteLine("PASS "+label);}
    private static void Fit(Excel.Application excel){var result=(string)excel.Run("FormulaExplorer_TryAutoFit");if(result!="OK")throw new Exception(result);for(var i=0;i<10;i++){System.Windows.Forms.Application.DoEvents();System.Threading.Thread.Sleep(20);}}
    internal static void Run(Excel.Application excel,Excel.Workbook book)
    {
        book.Windows[1].Visible=true;book.Activate();var sheet=(Excel.Worksheet)book.Worksheets.Add();sheet.Name="NavigationQA";sheet.Activate();
        sheet.Range["A1:C1"].Value2=new object[,]{{"Short",123456789.25,"Hidden column"}};
        sheet.Range["A20"].Value2="A much longer description outside the selected range";
        sheet.Range["B1"].NumberFormat="#,##0.00";sheet.Range["A:C"].ColumnWidth=3;sheet.Range["D:D"].ColumnWidth=17;
        Console.WriteLine("AUTOFIT_FIXTURE sheet="+sheet.Name+" range="+sheet.Range["C:C"].Address+" protected="+sheet.ProtectContents+" active="+excel.ActiveWorkbook.Name);
        sheet.Range["C:C"].EntireColumn.Hidden=true;var hiddenWidth=sheet.Range["C:C"].ColumnWidth;
        sheet.Range["A1:B1"].Select();Fit(excel);
        var selectedWidth=(double)sheet.Range["A:A"].ColumnWidth;
        Console.WriteLine("AUTOFIT_RESULT selection="+((Excel.Range)excel.Selection).Address+" A="+selectedWidth+" B="+sheet.Range["B:B"].ColumnWidth+" text="+sheet.Range["B1"].Text+" value="+sheet.Range["B1"].Value2);
        Check(!((string)sheet.Range["B1"].Text).Contains("#"),"AutoFit removes width overflow hashes");
        Check((double)sheet.Range["D:D"].ColumnWidth==17 && (bool)sheet.Range["C:C"].EntireColumn.Hidden,"Selected AutoFit leaves other columns and visibility unchanged");
        excel.Run("FormulaExplorer_Undo");Check((double)sheet.Range["A:A"].ColumnWidth==3 && (double)sheet.Range["B:B"].ColumnWidth==3,"AutoFit undo restores widths");
        sheet.Range["H6"].Select();Fit(excel);
        Check((double)sheet.Range["A:A"].ColumnWidth>selectedWidth && (bool)sheet.Range["C:C"].EntireColumn.Hidden,"Single cell AutoFit uses whole content area and preserves hidden columns");
        excel.Run("FormulaExplorer_Undo");Check((double)sheet.Range["A:A"].ColumnWidth==3 && Equals(hiddenWidth,sheet.Range["C:C"].ColumnWidth),"Whole-sheet AutoFit undo");
        sheet.Protect();Check(((string)excel.Run("FormulaExplorer_TryAutoFit")).StartsWith("REJECT:") && (double)sheet.Range["A:A"].ColumnWidth==3,"Protected sheet rejects AutoFit before changing widths");sheet.Unprotect();
        sheet.Range["C:C"].EntireColumn.Hidden=false;sheet.Range["A:AZ"].ColumnWidth=9;sheet.Range["A1:AZ200"].RowHeight=15;
        sheet.Range["4:53"].EntireRow.Hidden=true;sheet.Range["80:85"].RowHeight=30;
        sheet.Range["T93:U93"].Value2=new object[,]{{80054d,80054d}};
        var window=excel.ActiveWindow;window.ScrollRow=1;window.ScrollColumn=1;window.SplitRow=3;window.SplitColumn=10;window.FreezePanes=true;
        foreach(var zoom in new[]{70,100,125})
        {
            window.Zoom=zoom;window.ScrollRow=54;window.ScrollColumn=20;
            excel.Run("FormulaExplorer_Navigate","T93:U93");var pane=window.ActivePane;var visible=pane.VisibleRange;
            var ratio=((double)sheet.Range["T93"].Top+(double)sheet.Range["T93"].Height/2-(double)visible.Top)/(double)visible.Height;
            Check(ratio>=0.35 && ratio<=0.65,"Centered target with hidden/variable rows at zoom "+zoom+" ratio="+ratio.ToString("F3"));
            Check(window.ScrollColumn==20,"Centering preserves horizontal scroll at zoom "+zoom);
            Check((string)excel.Run("FormulaExplorer_TestViewRoundTrip","T150")=="OK","Frozen panes view restoration at zoom "+zoom);
            Marshal.ReleaseComObject(visible);Marshal.ReleaseComObject(pane);
            var scroll=window.ScrollRow;excel.Run("FormulaExplorer_Navigate","T2");Check(window.ScrollRow==scroll,"Frozen target keeps vertical scroll");
        }
        window.FreezePanes=false;window.SplitRow=0;window.SplitColumn=0;
        sheet.Range["4:53"].EntireRow.Hidden=false;window.ScrollRow=100;excel.Run("FormulaExplorer_Navigate","A2");Check(window.ScrollRow==1,"Top rows clamp to sheet start");
        window.SplitRow=10;window.SplitColumn=2;sheet.Range["D100"].Select();window.Panes[4].Activate();window.Panes[4].ScrollRow=70;
        excel.Run("FormulaExplorer_Navigate","D100");var split=window.ActivePane;var splitView=split.VisibleRange;
        var splitRatio=((double)sheet.Range["D100"].Top+(double)sheet.Range["D100"].Height/2-(double)splitView.Top)/(double)splitView.Height;
        Check(splitRatio>=0.35 && splitRatio<=0.65,"Independent split pane centers target");
        var restored=(string)excel.Run("FormulaExplorer_TestViewRoundTrip","D200");Check(restored=="OK","View restoration returns all split panes and selection: "+restored);
        for(var i=1;i<=3;i++){var pane=window.Panes[i];pane.Activate();var view=pane.VisibleRange;var cell=(Excel.Range)view.Cells[2,1];cell.Select();pane.Activate();var result=(string)excel.Run("FormulaExplorer_TestViewRoundTrip","D200");Check(result=="OK","Split view restoration from pane "+i+": "+result);Marshal.ReleaseComObject(cell);Marshal.ReleaseComObject(view);Marshal.ReleaseComObject(pane);}
        Marshal.ReleaseComObject(splitView);Marshal.ReleaseComObject(split);window.SplitRow=0;window.SplitColumn=0;window.Zoom=70;
        ((Excel.Worksheet)book.Worksheets["Model"]).Activate();sheet.Delete();Marshal.ReleaseComObject(window);Marshal.ReleaseComObject(sheet);
    }
}
