using System;
using System.IO;
using System.Diagnostics;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using Excel = Microsoft.Office.Interop.Excel;

internal static class ArithmeticComparison
{
    internal static readonly string[,] Cases = {
        {"Соседние ссылки", "=C4+B4"}, {"Вычитание", "=C4-B4"}, {"Умножение", "=C4*B4"},
        {"Деление", "=C4/B4"}, {"Степень", "=B4^D4"}, {"Ссылка и число", "=B4+1"},
        {"Через столбец", "=B4+D4"}, {"Три слагаемых", "=B4+C4+D4"}, {"Приоритет", "=B4+C4*D4"},
        {"Со скобками", "=(B4+C4)*D4"}, {"Унарный минус", "=-B4"}, {"Процент", "=B4%"},
        {"Повтор ссылки", "=B4+B4"}, {"Другой лист", "=B4+Branches!B14"}, {"Функция", "=SUM(B4:C4)+D4"},
        {"Только числа", "=2+3"}, {"Сравнение", "=C4>B4"}, {"Конкатенация", "=B4&C4"},
        {"Произведение с числом", "=B4*2"}, {"Абсолютные ссылки", "=$C$4+$B$4"},
        {"Соседние строки", "=B4+B5"}, {"Деление на ноль", "=B4/E4"}, {"Оператор в IF", "=IF(B4>0,C4+B4,0)"}
    };
    internal static Excel.Workbook Open(Excel.Application app,string artifacts)
    {
        var path = Path.Combine(artifacts,"FormulaExplorer-TraceComparison-0.5.5.xlsx");
        if (File.Exists(path)) return app.Workbooks.Open(path, UpdateLinks:0, ReadOnly:true, AddToMru:false);
        var book = app.Workbooks.Open(Path.Combine(artifacts,"FormulaExplorer-TraceComparison.xlsx"), UpdateLinks:0, ReadOnly:true, AddToMru:false);
        try
        {
            var sheet=(Excel.Worksheet)book.Worksheets.Add(After:book.Worksheets[book.Worksheets.Count]);
            sheet.Name="Arithmetic";
            sheet.Range["A1:F1"].Merge();sheet.Range["A1"].Value2="Арифметика • сравнение дерева формулы";
            sheet.Range["A2:F2"].Merge();sheet.Range["A2"].Value2="Выберите результат в столбце F. Ctrl+Tab — Formula Explorer, Ctrl+Q — Arixcel.";
            sheet.Range["A4"].Value2="Входные значения";sheet.Range["B4:E4"].Value2=new object[,]{{30d,60d,2d,0d}};sheet.Range["B5"].Value2=10d;
            sheet.Range["A7"].Value2="Проверка";sheet.Range["B7"].Value2="Формула";sheet.Range["F7"].Value2="Результат";
            for(int i=0;i<Cases.GetLength(0);i++)
            {
                var r=i+8;sheet.Range["A"+r].Value2=Cases[i,0];
                sheet.Range["B"+r+":E"+r].Merge();sheet.Range["B"+r].Value2="'"+Cases[i,1];sheet.Range["F"+r].Formula=Cases[i,1];
            }
            sheet.Range["A:A"].ColumnWidth=29;sheet.Range["B:F"].ColumnWidth=15;
            foreach(var band in new[]{"A1:F1","A7:F7"}) {sheet.Range[band].Interior.Color=0x593317;sheet.Range[band].Font.Color=0xffffff;sheet.Range[band].Font.Bold=true;}
            sheet.Range["B4:E4"].Interior.Color=0xEFE2CA;sheet.Range["F8:F30"].Interior.Color=0xDCEFE3;
            sheet.Activate();sheet.Range["F8"].Select();sheet.Calculate();
            app.ActiveWindow.ScrollColumn=1;app.ActiveWindow.ScrollRow=1;
            book.SaveAs(path,Excel.XlFileFormat.xlOpenXMLWorkbook);return book;
        }
        catch {book.Close(false);throw;}
    }

    // First-level labels transcribed from Arixcel Explore Precedents on this workbook.
    private static readonly string[] Expected = {
        "C4+B4", "C4|-B4", "C4|B4", "C4|B4", "B4|D4", "B4|1", "B4+D4", "B4+C4+D4",
        "B4|C4*D4", "B4+C4|D4", "-B4", "B4%", "B4+B4", "B4|Branches!B14", "SUM(B4:C4)+D4",
        "2|3", "C4|B4", "B4|C4", "B4|2", "$C$4+$B$4", "B4+B5", "B4|E4", "IF"
    };

    internal static void Check(Excel.Application app, Excel.Workbook book, bool baseline)
    {
        string State() => (string)app.Run("FormulaExplorer_TraceState");
        string Wait(Func<string, bool> condition)
        {
            var timer = Stopwatch.StartNew();
            while (timer.Elapsed.TotalSeconds < 10)
            {
                try { var state = State(); if (condition(state)) return state; }
                catch (System.Runtime.InteropServices.COMException e) when (e.ErrorCode == unchecked((int)0x80010001) || e.ErrorCode == unchecked((int)0x8001010A)) { }
                Thread.Sleep(20);
            }
            throw new TimeoutException(State() + " | " + app.Run("FormulaExplorer_Diagnostics"));
        }
        bool RowsMatch(string tree, int depth, string[] labels)
        {
            var rows = Regex.Split(tree, @";(?=\d+:)").Where(r => r.StartsWith(depth + ":")).ToArray();
            return rows.Length == labels.Length && rows.Zip(labels, (row, label) => row.StartsWith(depth + ":" + label + ":")).All(ok => ok);
        }
        void Inspect(string sheetName, string address, string expected, string location = "", string expanded = "")
        {
            var sheet = (Excel.Worksheet)book.Worksheets[sheetName];
            sheet.Activate(); sheet.Range[address].Select(); app.Run("FormulaExplorer_Precedents");
            var tree = Wait(s => s.Contains(";1:"));
            Console.WriteLine(sheetName + "!" + address + "  " + tree);
            if (!baseline)
            {
                if (!RowsMatch(tree, 1, expected.Split('|')) || tree.Contains(";2:") || location.Length > 0 && !tree.EndsWith(":" + location))
                    throw new Exception("Unexpected initial tree: " + tree);
                if (address == "F9" && !tree.Contains(";1:-B4:(30,00):B4")) throw new Exception("Wrong subtraction sign: " + tree);
                if (address == "D14" && !tree.Contains(";1:C14+B14:90,00:B14:C14")) throw new Exception(tree);
                if (address == "D14")
                {
                    Wait(s => ((string)app.Run("FormulaExplorer_TraceFocus")).Contains("visible=True"));
                    Wait(s => Equals(app.Run("DepthTest_TraceView", "snapshot"), "OK"));
                }
                if (address == "F31" && !tree.Contains(";1:-(B4^2):(900,00):")) throw new Exception(tree);
                if (address == "F14")
                {
                    int Color(string refText) => Convert.ToInt32(sheet.Range[refText].Interior.Color);
                    var original = Color("C4");
                    app.Run("FormulaExplorer_TraceKey", 40);
                    Wait(s => Color("B4") == 0xFFCC66 && Color("D4") == 0xFFCC66);
                    if (Color("C4") != original) throw new Exception("Gap in B4;D4 was highlighted");
                    Console.WriteLine("  Selected B4 and D4, original fill retained in C4");
                }
                if (expanded.Length > 0)
                {
                    app.Run("FormulaExplorer_TraceKey", 40);
                    app.Run("FormulaExplorer_TraceKey", 39);
                    tree = Wait(s => s.Contains(";2:"));
                    if (!RowsMatch(tree, 2, expanded.Split('|'))) throw new Exception("Unexpected expanded tree: " + tree);
                    Console.WriteLine("  Expanded  " + tree);
                }
            }
            app.Run("FormulaExplorer_TraceKey", 27); Wait(s => s == "closed");
        }
        for (int i = 0; i < Expected.Length; i++)
        {
            int row = i + 8;
            string location = row == 8 || row == 27 ? "B4:C4" : row == 14 ? "B4;D4" :
                row == 15 || row == 22 ? "B4:D4" : row == 28 ? "B4:B5" : row == 18 || row == 19 || row == 20 ? "B4" : "";
            string expanded = row == 15 ? "B4|C4|D4" : row == 20 ? "B4|B4" : row == 22 ? "SUM|D4" :
                row == 30 ? "B4>0|C4+B4|0" : "";
            Inspect("Arithmetic", "F" + row, Expected[i], location, expanded);
        }
        Inspect("Branches", "D14", "C14+B14", "B14:C14", "C14|B14");
        if (!baseline)
        {
            var sheet = (Excel.Worksheet)book.Worksheets["Arithmetic"];
            sheet.Range["F31"].Formula = "=C4-B4^2";
            Inspect("Arithmetic", "F31", "C4|-(B4^2)");
        }
        Console.WriteLine(baseline ? "Baseline captured for 24 formulas" : "PASS: 23 arithmetic cases and Branches!D14");
    }
}
