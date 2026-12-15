using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;

internal static class HighlightRegression
{
    public static void Run(Excel.Application excel, Excel.Workbook book)
    {
        var sheet = (Excel.Worksheet)book.Worksheets.Add(); sheet.Name = "HighlightQA";
        sheet.Range["A1:D5"].Value2 = new object[,] { {1d,10d,100d,"x"},{2d,20d,200d,"y"},{3d,30d,300d,"x"},{4d,40d,400d,"x"},{5d,50d,500d,"y"} };
        sheet.Range["F1:F3"].Value2 = new object[,] { {-100d},{60d},{60d} };
        sheet.Range["G1:G3"].Value2 = new object[,] { {new DateTime(2024,1,1).ToOADate()},{new DateTime(2025,1,1).ToOADate()},{new DateTime(2026,1,1).ToOADate()} };
        sheet.Range["H6"].Select();
        var cases = new Dictionary<string,string>
        {
            {"AVERAGEIFS(B1:B5,A1:A5,\">1\",D1:D5,\"x\")","B3:B4"},
            {"SUMIFS(B1:B5,A1:A5,\">1\",D1:D5,\"x\")","B3:B4"},
            {"COUNTIFS(A1:A5,\">1\",D1:D5,\"x\")","A3:A4"},
            {"SUMIF(D1:D5,\"x\",B1:B5)","B1;B3:B4"},
            {"SUMIF(D1:D5,\"x\",B1)","B1;B3:B4"},
            {"AVERAGEIF(D1:D5,\"x\",B1:B5)","B1;B3:B4"},
            {"COUNTIF(D1:D5,\"x\")","D1;D3:D4"},
            {"MINIFS(B1:B5,D1:D5,\"x\")","B1"}, {"MAXIFS(B1:B5,D1:D5,\"x\")","B4"},
            {"AVERAGEIFS(B1:B5,A1:A5,\">100\")",""},
            {"IF(A1=1,SUM(B1:B3),SUM(C1:C3))","B1:B3"},
            {"IF(A1=0,B1,C1)","C1"}, {"IFS(A1=0,B1,A1=1,C1)","C1"},
            {"IFERROR(1/0,B1)","B1"}, {"IFERROR(C1,B1)","C1"}, {"IFNA(NA(),B1)","B1"},
            {"CHOOSE(2,B1,C1)","C1"}, {"SWITCH(A1,1,B1,2,C1,D1)","B1"},
            {"INDEX(B1:C5,3,2)","C3"}, {"MATCH(3,A1:A5,0)","A3"}, {"XMATCH(3,A1:A5,0)","A3"},
            {"VLOOKUP(3,A1:C5,3,FALSE)","C3"}, {"HLOOKUP(10,A1:C5,3,FALSE)","B3"},
            {"XLOOKUP(3,A1:A5,C1:C5)","C3"}, {"OFFSET(A1,2,1)","B3"}, {"INDIRECT(\"B3\")","B3"},
            {"SUM(B1:B3)+C1","B1:B3;C1"}, {"YEAR(G1)","G1"},
            {"MIN(B1:B5)","B1"}, {"MAX(B1:B5)","B5"},
            {"COUNT(B1:B5,D1:D5)","B1:B5"}, {"COUNTA(B1:B5,D1:D5)","B1:B5;D1:D5"},
            {"COUNTBLANK(B1:B6)","B6"}, {"@INDEX(B1:C5,3,2)","C3"}
            ,{"FILTER(B1:B5,D1:D5=\"x\")","B1;B3:B4"}
            ,{"SUMPRODUCT((A1:A5>1)*(D1:D5=\"x\")*B1:B5)","B3:B4"}
            ,{"SUMPRODUCT(--(YEAR(G1:G3)=2025),F1:F3)","F2"}
        };
        foreach (var pair in cases)
        {
            var result = (string)excel.Run("FormulaExplorer_Highlight", "=" + pair.Key);
            if (!result.StartsWith("OK|", StringComparison.Ordinal) || !Cells(result.Substring(3)).SetEquals(Cells(pair.Value))) throw new Exception("Highlight " + pair.Key + " expected " + pair.Value + " actual " + result);
            Console.WriteLine("PASS highlight " + pair.Key + " => " + pair.Value);
        }
        var examples = Examples(); var unavailable = new List<string>();
        foreach (var function in FormulaExplorer.Core.FunctionCatalog.SafeToEvaluate.OrderBy(n=>n))
        {
            if (!examples.TryGetValue(function, out var args)) throw new Exception("Missing synthetic example: " + function);
            var formula = "=" + function + "(" + args + ")"; var native = sheet.Evaluate(formula);
            if (native is Excel.Range nativeRange) { var value = nativeRange.Value2; Marshal.ReleaseComObject(nativeRange); native = value; }
            if (FormulaExplorer.Core.ExcelValue.IsError(native) && (FormulaExplorer.Core.ExcelValue.ErrorCode(native) & 0xffff) == 2029) { unavailable.Add(function); continue; }
            var actual = (string)excel.Run("FormulaExplorer_Inspect", formula, "H6");
            var expected = Display(native); var got = actual.Split('|')[0].Trim();
            if (Normalize(got) != Normalize(expected)) throw new Exception("Native value mismatch " + formula + " expected=" + expected + " actual=" + actual);
        }
        Console.WriteLine("PASS native function examples=" + examples.Count + " unavailable in this Excel=" + string.Join(",", unavailable));
        sheet.Range["A1:AZ140"].RowHeight = 15; sheet.Range["4:53"].EntireRow.Hidden = true;
        sheet.Range["T93:U93"].Value2 = new object[,] { { 80054d,80054d } }; sheet.Range["T93"].Select();
        var window = excel.ActiveWindow; window.ScrollRow=1;window.ScrollColumn=1; window.SplitRow = 3; window.SplitColumn = 10; window.FreezePanes = true; window.ScrollRow = 78; window.ScrollColumn = 20;
        foreach (var zoom in new[]{70,85,100,125})
        {
            window.Zoom = zoom;
            foreach (var address in new[]{"T93", "T93:U93", "B2", "T2", "B93"})
            {
                sheet.Range["T95"].Select(); var target=sheet.Range[address];var original=target.Interior.Color;var adjacent=sheet.Range["T94"].Interior.Color;
                var result=(string)excel.Run("FormulaExplorer_TestHighlight",address);
                if(Convert.ToInt32(target.Interior.Color)!=0xFFCC66 || !Equals(adjacent,sheet.Range["T94"].Interior.Color))throw new Exception("Native fill zoom="+zoom+" "+address+" "+result);
                excel.Run("FormulaExplorer_TestHighlight","");if(!Equals(original,target.Interior.Color))throw new Exception("Fill restoration "+address);
                Console.WriteLine("PASS exact native fill and restore zoom="+zoom+" "+address);
            }
        }
        window.FreezePanes=false; window.SplitRow=0; window.SplitColumn=0; window.Zoom=100;
        window.ScrollRow=1;window.ScrollColumn=1;sheet.Range["H6"].Select();sheet.Range["B3"].Interior.ThemeColor=Excel.XlThemeColor.xlThemeColorAccent3;sheet.Range["B3"].Interior.TintAndShade=0.35;
        sheet.Range["B4"].Interior.Color=0x00FFFF;sheet.Range["B4"].Interior.Pattern=Excel.XlPattern.xlPatternGray25;sheet.Range["B4"].Interior.PatternColor=0x0000FF;
        var themed=sheet.Range["B3"].Interior.Color;var tint=(double)sheet.Range["B3"].Interior.TintAndShade;var patterned=sheet.Range["B4"].Interior.Pattern;book.Saved=true;
        excel.Run("FormulaExplorer_TestHighlight","B3:B4");if(!book.Saved)throw new Exception("Highlight dirtied saved workbook");
        excel.Run("FormulaExplorer_TestHighlight","");if(!Equals(themed,sheet.Range["B3"].Interior.Color)||Math.Abs((double)sheet.Range["B3"].Interior.TintAndShade-tint)>0.00001||!Equals(patterned,sheet.Range["B4"].Interior.Pattern))throw new Exception("Theme/tint/pattern restoration: before="+themed+","+tint+","+patterned+" after="+sheet.Range["B3"].Interior.Color+","+sheet.Range["B3"].Interior.TintAndShade+","+sheet.Range["B4"].Interior.Pattern);
        Console.WriteLine("PASS theme, tint, pattern and Saved restoration");
        excel.Run("FormulaExplorer_FormulaMap");if(Convert.ToInt32(sheet.Range["B1"].Interior.Color)!=0x71FFFF)throw new Exception("Formula Map number palette");
        excel.Run("FormulaExplorer_TestHighlight","B3:B4");excel.Run("FormulaExplorer_TestHighlight","");if(Convert.ToInt32(sheet.Range["B3"].Interior.Color)!=0x71FFFF)throw new Exception("Map must survive trace close");
        excel.Run("FormulaExplorer_FormulaMap");if(!Equals(themed,sheet.Range["B3"].Interior.Color))throw new Exception("Map must restore original fill");
        Console.WriteLine("PASS Arixcel map palette, map/trace layering and restoration");
        sheet.Range["B3"].Select();var numberFormat=sheet.Range["B3"].NumberFormat;
        excel.Run("FormulaExplorer_NumberFormat");excel.Run("FormulaExplorer_FormulaMap");((dynamic)excel).CommandBars.ExecuteMso("Undo");
        if(!Equals(numberFormat,sheet.Range["B3"].NumberFormat))throw new Exception("Native fills erased custom Undo registration");
        excel.Run("FormulaExplorer_FormulaMap");sheet.Range["H6"].Select();
        Console.WriteLine("PASS standard Excel Undo of number format after map painting");
        excel.Run("FormulaExplorer_TestHighlight","B3");sheet.Range["B3"].Interior.Color=0x123456;excel.Run("FormulaExplorer_TestHighlight","");
        if(Convert.ToInt32(sheet.Range["B3"].Interior.Color)!=0x123456)throw new Exception("User fill was overwritten on restore");
        Console.WriteLine("PASS user-applied new fill wins on restoration");
        sheet.Range["J1:K1"].Merge();sheet.Range["J1"].Interior.Color=0xAAFFAA;var mergedFill=sheet.Range["J1"].Interior.Color;
        excel.Run("FormulaExplorer_TestHighlight","J1:K1");excel.Run("FormulaExplorer_TestHighlight","");if(!Equals(mergedFill,sheet.Range["J1"].Interior.Color))throw new Exception("Merged fill restoration");
        Console.WriteLine("PASS merged-cell restoration");
        var savePath=Path.Combine(Path.GetTempPath(),"FormulaExplorer-native-save-"+Guid.NewGuid().ToString("N")+".xlsx");
        excel.Run("FormulaExplorer_TestHighlight","B3:B4");book.SaveAs(savePath,Excel.XlFileFormat.xlOpenXMLWorkbook);
        using(var savedFile=new FileStream(savePath,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
        using(var zip=new ZipArchive(savedFile,ZipArchiveMode.Read))
        {
            XDocument Xml(string path){using(var stream=zip.GetEntry(path)!.Open())return XDocument.Load(stream);}
            var ns=(XNamespace)"http://schemas.openxmlformats.org/spreadsheetml/2006/main";var rel=(XNamespace)"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            var workbookXml=Xml("xl/workbook.xml");var id=(string)workbookXml.Descendants(ns+"sheet").Single(s=>(string)s.Attribute("name")=="HighlightQA").Attribute(rel+"id")!;
            var target=(string)Xml("xl/_rels/workbook.xml.rels").Root!.Elements().Single(r=>(string)r.Attribute("Id")==id).Attribute("Target")!;
            var cells=Xml("xl/"+target.TrimStart('/'));var styles=Xml("xl/styles.xml");var fills=styles.Root!.Element(ns+"fills")!.Elements().ToArray();var xfs=styles.Root.Element(ns+"cellXfs")!.Elements().ToArray();
            foreach(var address in new[]{"B3","B4","H6"})
            {var cell=cells.Descendants(ns+"c").SingleOrDefault(c=>(string)c.Attribute("r")==address);var style=(int?)cell?.Attribute("s")??0;var fill=fills[(int)xfs[style].Attribute("fillId")!].ToString();if(fill.Contains("FF99FF")||fill.Contains("66CCFF"))throw new Exception("Temporary color persisted in "+address);}
        }
        excel.Run("FormulaExplorer_TestHighlight","");Console.WriteLine("PASS saved XLSX contains original fills while trace is active");
        Console.WriteLine("PERF "+excel.Run("FormulaExplorer_Performance"));
        // SaveCopyAs/disabled events cannot be protected by WorkbookBeforeSave; normal Save/SaveAs are tested here.
        ((Excel.Worksheet)book.Worksheets["Model"]).Activate(); sheet.Delete(); Marshal.ReleaseComObject(window); Marshal.ReleaseComObject(sheet);
    }
    private static string Normalize(string text) => text.Replace(" ","").Replace("\u00a0","");
    private static string Display(object? value)
    { if(value is Array a) return "<array " + a.GetLength(0) + " × " + (a.Rank>1?a.GetLength(1):1) + ">"; if(value is double d)return d.ToString("#,##0.##########",CultureInfo.CurrentCulture); if(value is bool b)return b?"TRUE":"FALSE"; if(FormulaExplorer.Core.ExcelValue.IsError(value))return FormulaExplorer.Core.ExcelValue.ErrorText(value); return Convert.ToString(value,CultureInfo.CurrentCulture)??""; }
    private static HashSet<string> Cells(string ranges)
    {
        var result=new HashSet<string>();
        foreach(var range in ranges.Split(new[]{';'},StringSplitOptions.RemoveEmptyEntries))
        { var m=Regex.Match(range,@"^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$"); if(!m.Success)throw new Exception("Invalid range "+range); int Col(string s){var n=0;foreach(var c in s)n=n*26+c-'A'+1;return n;} var c1=Col(m.Groups[1].Value); var r1=int.Parse(m.Groups[2].Value); var c2=m.Groups[3].Success?Col(m.Groups[3].Value):c1;var r2=m.Groups[4].Success?int.Parse(m.Groups[4].Value):r1;for(var r=r1;r<=r2;r++)for(var c=c1;c<=c2;c++)result.Add(r+":"+c); }
        return result;
    }
    private static Dictionary<string,string> Examples()
    {
        var d=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        void Add(string names,string args){foreach(var n in names.Split(' '))d[n]=args;}
        Add("ABS ACOS ASIN ATAN COS SIN TAN SQRT EXP LN LOG10 SIGN INT TRUNC ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL N T TYPE", "A1");
        Add("ATAN2 POWER MOD QUOTIENT LOG", "A2,A3"); Add("PI TRUE FALSE NA","");
        Add("ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR", "A3,2");
        Add("SUM PRODUCT SUMPRODUCT AVERAGE MIN MAX COUNT COUNTA COUNTBLANK MEDIAN STDEV STDEV.S STDEV.P VAR VAR.S VAR.P ROWS COLUMNS TRANSPOSE SORT UNIQUE", "B1:B5");
        Add("AGGREGATE","9,0,B1:B5");Add("SUBTOTAL","9,B1:B5");
        Add("IF","A1=1,B1,C1");Add("IFS","A1=1,B1,TRUE,C1");Add("IFERROR IFNA","B1,C1"); Add("AND OR XOR","A1=1,A2=2");Add("NOT","A1=1");Add("CHOOSE","A1,B1,C1");Add("SWITCH","A1,1,B1,C1");
        Add("SUMIF AVERAGEIF","D1:D5,\"x\",B1:B5");Add("COUNTIF","D1:D5,\"x\"");Add("SUMIFS AVERAGEIFS MINIFS MAXIFS","B1:B5,D1:D5,\"x\"");Add("COUNTIFS","D1:D5,\"x\"");
        Add("INDEX","B1:C5,3,2");Add("MATCH XMATCH","3,A1:A5,0");Add("LOOKUP","3,A1:A5,C1:C5");Add("VLOOKUP","3,A1:C5,3,FALSE");Add("HLOOKUP","10,A1:C5,3,FALSE");Add("XLOOKUP","3,A1:A5,C1:C5");Add("OFFSET","A1,2,1");Add("INDIRECT","\"B3\"");Add("ROW COLUMN","B3");
        Add("YEAR MONTH DAY HOUR MINUTE SECOND","G1");Add("DATE","2024,A1,A2");Add("TIME","A1,A2,A3");Add("DATEVALUE","\"2024-01-01\"");Add("DAYS DAYS360 NETWORKDAYS YEARFRAC","G1,G2");Add("EDATE EOMONTH WORKDAY","G1,A2");
        Add("LEFT RIGHT","D1,A1");Add("MID","D1,A1,A2");Add("LEN LOWER UPPER PROPER TRIM CLEAN","D1");Add("CONCATENATE CONCAT","D1,D2");Add("TEXTJOIN","\",\",TRUE,D1:D5");Add("SUBSTITUTE","D1,\"x\",\"y\"");Add("REPLACE","D1,1,1,\"z\"");Add("FIND SEARCH","\"x\",D1");Add("EXACT","D1,D2");Add("VALUE","\"123\"");Add("TEXT","B1,\"0.00\"");
        Add("NPV","0.1,F1:F3");Add("XNPV","0.1,F1:F3,G1:G3");Add("IRR","F1:F3");Add("XIRR","F1:F3,G1:G3");Add("MIRR","F1:F3,0.1,0.1");Add("PV FV PMT","0.1,10,-100");Add("IPMT PPMT","0.1,1,10,-100");Add("RATE","10,-20,100");Add("NPER","0.1,-20,100");Add("SLN","100,10,5");Add("DB DDB","100,10,5,1");Add("VDB","100,10,5,0,1");
        Add("FILTER","B1:B5,D1:D5=\"x\"");Add("SORTBY","B1:B5,A1:A5,-1");Add("SEQUENCE","3,1,1,1");Add("TAKE DROP","B1:B5,2");Add("CHOOSECOLS","B1:C5,2");Add("CHOOSEROWS","B1:C5,2");Add("HSTACK VSTACK","A1:A5,B1:B5");return d;
    }
}
