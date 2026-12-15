using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

internal static class FormulaAccuracyRegression
{
    // The test runner supplies and closes a disposable, unsaved workbook.
    public static void Run(Excel.Application excel, Excel.Workbook book)
    {
        var sheet = (Excel.Worksheet)book.Worksheets.Add();
        try
        {
            sheet.Activate();
            sheet.Range["A1:C5"].Value2 = new object[,] {
                { 1d, 10d, 100d }, { 2d, 20d, 200d }, { 3d, 30d, 300d },
                { 4d, 20d, 400d }, { 5d, 50d, 500d }
            };
            sheet.Range["D1:D5"].Value2 = new object[,] { { 1d }, { 2d }, { 0d }, { 1d }, { 0d } };
            sheet.Range["A7:E7"].Value2 = new object[,] { { 1d, 2d, 0d, 1d, 0d } };
            sheet.Range["A8:E8"].Value2 = new object[,] { { 10d, 20d, 30d, 20d, 50d } };
            sheet.Range["A9:E9"].Value2 = new object[,] { { 1d, 2d, 3d, 4d, 5d } };
            sheet.Range["A10:E10"].Value2 = new object[,] { { 10d, "text", 0d, 20d, 30d } };
            sheet.Range["D10"].ClearContents();
            sheet.Range["E10"].Formula = "=\"\"";
            sheet.Range["A12:D12"].Value2 = new object[,] { { 0d, -100d, 60d, 65d } };
            sheet.Range["A13:D13"].Value2 = new object[,] { {
                new DateTime(2023,1,1).ToOADate(), new DateTime(2024,1,1).ToOADate(),
                new DateTime(2025,1,1).ToOADate(), new DateTime(2026,1,1).ToOADate()
            } };
            sheet.Range["H6"].Select();

            string Inspect(string formula) => (string)excel.Run("FormulaExplorer_Inspect", "=" + formula, "H6");
            string Highlight(string formula) => (string)excel.Run("FormulaExplorer_Highlight", "=" + formula);
            void Expect(string formula, string expected)
            {
                var result = Highlight(formula);
                if (!result.StartsWith("OK|", StringComparison.Ordinal) || !Cells(result.Substring(3)).SetEquals(Cells(expected)))
                    throw new Exception("Address mismatch " + formula + " expected=" + expected + " actual=" + result);
            }
            void CheckNative(string formula)
            {
                var actual = Inspect(formula).Split('|')[0].Trim();
                var expected = sheet.Evaluate("=" + formula);
                if (!(expected is double value) || !double.TryParse(actual, NumberStyles.Number, CultureInfo.CurrentCulture, out var got)
                    || Math.Abs(got - value) > 1e-8 * Math.Max(1, Math.Abs(value)))
                    throw new Exception("Value mismatch " + formula + " expected=" + expected + " actual=" + actual);
            }
            // Position must come from the lookup vector: the returned 20 occurs twice.
            Expect("LOOKUP(2,1/(D1:D5>0),B1:B5)", "B4");
            Expect("IFERROR(LOOKUP(2,1/(A7:E7>0),A8:E8),C1)", "D8");
            Expect("IFERROR(LOOKUP(2,1/(A7:E7>2),A8:E8),C1)", "C1");
            Expect("LOOKUP(3.5,A1:C5)", "C3");
            Expect("LOOKUP(3.5,A9:E10)", "C10");
            Expect("LOOKUP(3,A1:A5,B1:B5)", "B3");
            Expect("MATCH(\"B\",{\"A\",\"B\",\"C\"},0)", "");
            Expect("INDEX(A1:C5,MATCH(3,A1:A5,0),2)", "B3");
            foreach (var formula in new[] { "VLOOKUP(2,A1:B5,3,FALSE)", "HLOOKUP(2,A9:E10,3,FALSE)" })
            {
                var actual = Highlight(formula);
                if (!actual.Contains("#REF!") || !actual.EndsWith("|", StringComparison.Ordinal))
                    throw new Exception("Invalid index pointed outside lookup table " + formula + " " + actual);
            }
            Expect("SUMIF(A9:E9,\">0\",A10)", "A10;C10");
            Expect("AVERAGEIFS(A10:E10,A9:E9,\">0\")", "A10;C10");
            Expect("SUMPRODUCT(--(A7:E7=D1),A8:E8)", "A8;D8");
            Expect("SUMPRODUCT(--(A7:E7>0),--(A9:E9>1),A8:E8)", "B8;D8");
            Expect("SUMPRODUCT(--(A7:E7=D1))", "A7;D7");
            Expect("SUMPRODUCT(--(D1:D5=D1),B1:B5)", "B1;B4");
            Expect("FILTER(A8:E8,A7:E7=D1)", "A8;D8");
            Expect("SUM(INDEX(A8:E8,1,2):E8)", "B8:E8");
            Expect("SUM(A8:INDEX(A8:E8,1,4))", "A8:D8");
            Expect("SUM(INDEX(A8:E8,1,2):INDEX(A8:E8,1,4))", "B8:D8");
            const string xirr = "XIRR(INDEX(A12:D12,1,2):D12,INDEX(A13:D13,1,2):D13,0.1)";
            Expect(xirr, "B12:D12;B13:D13");
            Expect("XNPV(0.1,B12:D12,B13:D13)", "B12:D12;B13:D13");
            Expect("IRR(B12:D12)", "B12:D12");
            Expect("MIRR(B12:D12,0.1,0.12)", "B12:D12");
            Expect("NPV(0.1,C12:D12)+B12", "C12:D12;B12");
            foreach (var formula in new[] { xirr, "IRR(B12:D12)", "MIRR(B12:D12,0.1,0.12)", "NPV(0.1,C12:D12)+B12", "XNPV(0.1,B12:D12,B13:D13)",
                "LOOKUP(2,1/(D1:D5>0),B1:B5)", "MATCH(\"B\",{\"A\",\"B\",\"C\"},0)", "AVERAGEIFS(A10:E10,A9:E9,\">0\")" })
                CheckNative(formula);
            Console.WriteLine("PASS lookup, criteria, SUMPRODUCT, dynamic ranges and financial values");
        }
        finally { Marshal.ReleaseComObject(sheet); }
    }

    private static HashSet<string> Cells(string addresses)
    {
        var result = new HashSet<string>();
        foreach (var address in addresses.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var m = Regex.Match(address, @"^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$");
            if (!m.Success) throw new Exception("Invalid test address " + address);
            int Column(string name) => name.Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);
            var r1 = int.Parse(m.Groups[2].Value); var c1 = Column(m.Groups[1].Value);
            var r2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : r1;
            var c2 = m.Groups[3].Success ? Column(m.Groups[3].Value) : c1;
            if ((long)(r2 - r1 + 1) * (c2 - c1 + 1) > 1000) throw new Exception("Unexpected range size " + address);
            for (var r = r1; r <= r2; r++)
                for (var c = c1; c <= c2; c++) result.Add(r + "," + c);
        }
        return result;
    }
}
