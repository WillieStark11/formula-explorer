using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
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
        CheckRangeNavigation(excel, sheet, window);
        ((Excel.Worksheet)book.Worksheets["Model"]).Activate();sheet.Delete();Marshal.ReleaseComObject(window);Marshal.ReleaseComObject(sheet);
    }

    private static void CheckRangeNavigation(Excel.Application app, Excel.Worksheet sheet, Excel.Window window)
    {
        const int pink = 0xFF99FF, blue = 0xFFCC66, baseline = 0x123456;
        string State() => (string)app.Run("FormulaExplorer_TraceState");
        int Color(string address) => Convert.ToInt32(sheet.Range[address].Interior.Color);
        string Selected() => ((Excel.Range)app.Selection).Address[false, false];
        string Active() => app.ActiveCell.Address[false, false];
        void Wait(Func<bool> ready, string condition)
        {
            var watch = Stopwatch.StartNew();
            while (watch.Elapsed.TotalSeconds < 10)
            {
                System.Windows.Forms.Application.DoEvents(); Thread.Sleep(35);
                try { if (ready()) return; }
                catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A)) { }
            }
            throw new Exception(condition + " · " + State() + " · " + Active() + "/" + Selected() + " · " + app.Run("FormulaExplorer_TraceFocus") + " · " + app.Run("FormulaExplorer_OverlayState"));
        }
        void Open(bool dependents)
        {
            app.Run(dependents ? "FormulaExplorer_Dependents" : "FormulaExplorer_Precedents");
            Wait(() => ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True"), "range trace opens");
        }
        void Close(int key)
        {
            app.Run("FormulaExplorer_TraceKey", key);
            Wait(() => State() == "closed", "close range trace");
            Check(((string)app.Run("FormulaExplorer_OverlayState")).Contains("temporary=0;"), "no remaining temporary fills");
        }
        window.ScrollRow = 1; window.ScrollColumn = 1;
        sheet.Range["A5:E6"].Interior.Color = baseline;
        sheet.Range["F5:H6"].Value2 = new object[,] { { 1d, 2d, 3d }, { 4d, 5d, 6d } };
        sheet.Range["A5"].Formula = "=F5"; sheet.Range["B6"].Formula = "=F6";
        sheet.Range["D5"].Formula = "=H5"; sheet.Range["E6"].Formula = "=H6";
        sheet.Range["A9"].Formula = "=B6"; sheet.Range["C9"].Formula = "=C6"; sheet.Range["E9"].Formula = "=E6";
        foreach (bool dependents in new[] { false, true })
        {
            app.Union(sheet.Range["A5:B6"], sheet.Range["D5:E6"]).Select();
            sheet.Range["E6"].Activate();
            var before = Selected();
            Check(((Excel.Range)app.Selection).Areas.Count == 2 && Active() == "E6", "selection includes two distinct areas and a non-first active cell");
            Open(dependents);
            Wait(() => Color("A5:B6") == pink && Color("D5:E6") == pink, "all selected cells are pink");
            Check(Color("C5:C6") == baseline, "the gap between areas remains untouched");
            if (dependents)
            {
                Wait(() => State().Contains("A9") && State().Contains("E9"), "dependents of both areas found");
                Check(!State().Contains("C9"), "no dependent from the unselected gap");
                app.Run("FormulaExplorer_TraceKey", 40);
                Wait(() => Active() == "A9" && Color("A9") == blue, "navigate to a dependent");
            }
            else
            {
                Wait(() => State().Contains("F5") && State().Contains("H6"), "precedents of both areas found");
                Check(!State().Contains("G5"), "precedents exclude the unselected gap");
            }
            Close(27);
            Check(Selected() == before && Active() == "E6", "Esc restores all areas and the original active cell");
            Check(Color("A5:E6") == baseline && Color("A9") != blue, "Esc restores all selected and inspected fills");
        }

        sheet.Range["G10"].Formula = "=F5+H5"; sheet.Range["G10"].Select();
        Open(false); app.Run("FormulaExplorer_TraceKey", 40);
        Wait(() => Color("F5") == blue && Color("H5") == blue, "two disjoint operands highlighted");
        Check(((Excel.Range)app.Selection).Areas.Count == 2 && Color("G5") != blue, "multi-area destination preserves gaps");
        Close(13);
        Check(((Excel.Range)app.Selection).Areas.Count == 2 && Color("F5") != blue && Color("H5") != blue,
            "Enter preserves the disjoint destination without temporary fills");

        window.SplitRow = 3; window.SplitColumn = 10; window.FreezePanes = true;
        sheet.Range["B2"].Formula = "=A1"; sheet.Range["T2"].Formula = "=A1";
        sheet.Range["B55"].Formula = "=A1"; sheet.Range["T55"].Formula = "=A1";
        app.Union(sheet.Range["B2"], sheet.Range["T2"], sheet.Range["B55"], sheet.Range["T55"]).Select();
        window.ScrollRow = 54; window.ScrollColumn = 20;
        Open(false);
        Wait(() => Color("B2") == pink && Color("T2") == pink && Color("B55") == pink && Color("T55") == pink,
            "all four frozen panes receive the source fill");
        Close(27);
        Check(Color("B2") != pink && Color("T2") != pink && Color("B55") != pink && Color("T55") != pink,
            "temporary fills removed from all four panes");
        window.FreezePanes = false; window.SplitRow = 0; window.SplitColumn = 0;
        window.ScrollRow = 1; window.ScrollColumn = 1;

        // The native ranges must follow structural edits even if no repaint runs
        // between the edit and closure. An address-based backup would miss B13.
        sheet.Range["B12"].Formula = "=A1"; sheet.Range["B12"].Interior.Color = baseline;
        sheet.Range["B12"].Select(); Open(false);
        Wait(() => Color("B12") == pink, "trace before row insertion");
        sheet.Range["11:11"].EntireRow.Insert();
        sheet.Name = "NavigationRenamed";
        Close(27);
        Check(Active() == "B13" && Color("B13") == baseline && Color("B12") != pink,
            "Esc follows an inserted row and renamed sheet without a stranded fill");
        Open(false);
        Wait(() => Color("B13") == pink, "trace before row deletion");
        sheet.Range["11:11"].EntireRow.Delete();
        Close(27);
        Check(Active() == "B12" && Color("B12") == baseline && Color("B13") != pink,
            "Esc follows the inspected cell after deleting a preceding row");
    }
}
