using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using FormulaExplorer.Core;

internal static partial class Program
{
    private static int _assertions;
    private static readonly FormulaAdapter Parser = new FormulaAdapter();
    private static void Check(bool condition, string message) { _assertions++; if (!condition) throw new Exception(message); }
    private static ParseResult Parse(string formula) { var result = Parser.Parse(formula); Check(result.Complete, formula + ": " + result.Error); return result; }
    private static int Main(string[] args)
    {
        try
        {
            ParseTests(); Console.WriteLine("PASS parser / spans / references");
            MetadataTests(); Console.WriteLine("PASS metadata / names / tables / 3D");
            CandidateTests(); Console.WriteLine("PASS conservative target filtering");
            SelectionDependencyTests(); Console.WriteLine("PASS mixed selections / formula families / dependency diagnostics");
            MapTests(); Console.WriteLine("PASS map / exact formula normalization");
            SettingsTests(); Console.WriteLine("PASS shortcuts / persistence");
            CriteriaTests(); Console.WriteLine("PASS criteria / wildcards");
            MemoryIndexTests(); IndexTests(); Console.WriteLine("PASS disk index / range queries / invalidation");
            var snapshotArgument = Array.IndexOf(args, "--reparse-index"); if (snapshotArgument >= 0) ReparseIndex(args[snapshotArgument + 1]);
            if (args.Contains("--benchmark")) Benchmark(args.Contains("--million") ? 1000000 : 100000);
            Console.WriteLine("PASS " + _assertions + " assertions"); return 0;
        }
        catch (Exception e) { Console.Error.WriteLine("FAIL " + e); return 1; }
    }
    private static void ReparseIndex(string path)
    {
        using (var connection = new Microsoft.Data.Sqlite.SqliteConnection(new Microsoft.Data.Sqlite.SqliteConnectionStringBuilder { DataSource = path, Mode = Microsoft.Data.Sqlite.SqliteOpenMode.ReadOnly, Pooling = false }.ToString()))
        {
            connection.Open(); using (var command = connection.CreateCommand())
            {
                command.CommandText = "SELECT t.text,c.row,c.col FROM cells c JOIN templates t ON t.id=c.template"; var count = 0; var failures = 0; using (var reader = command.ExecuteReader()) while (reader.Read())
                    { count++; try { var formula = Parser.FromR1C1(reader.GetString(0), reader.GetInt32(1), reader.GetInt32(2)); if (!Parser.Parse(formula).Complete) failures++; } catch (Exception) { failures++; } }
                Check(failures == 0, "Real workbook snapshot parse failures: " + failures); Console.WriteLine("PASS real workbook snapshot: " + count + " formulas, 0 syntax failures");
            }
        }
    }
    private static void CandidateTests()
    {
        var target=new CellRef("main.xlsx","Sheet1",2,2).AsRange(); var other=new CellRef("main.xlsx","Sheet2",3,3);
        foreach(var formula in new[]{"=SUM(A1:B10)","=IF(A1>0,A2,0)","='Sheet3'!B2", "=\"Sheet1!B2\"", "=SUM(1:3)","=TRUE", "=1.2E3", "=LOG10(A1)"})
            Check(!ReferenceCandidateFilter.MayReference(new FormulaCell(other,formula),target),"Unrelated formula rejected: "+formula);
        foreach(var formula in new[]{"=Sheet1!B2", "='Sheet1'!B2", "=SUM(Sheet1:Sheet3!B2)", "=SUM('Sheet1:Sheet3'!B2)", "=SUM(A1:B3!C5)", "=SUM(1:3!A1)", "=Rate", "=Table1[Amount]", "=INDIRECT(\"Sheet1!B2\")", "=OFFSET(A1,1,1)", "=CUSTOM(A1)", "=A1#", "='[Other.xlsx]Data'!A1", "=LET(x,1,x)", "=XFE1", "=A1048577"})
            Check(ReferenceCandidateFilter.MayReference(new FormulaCell(other,formula),target),"Full analysis retained: "+formula);
        Check(ReferenceCandidateFilter.MayReference(new FormulaCell(target.First,"=A1"),target),"Same sheet is never filtered out");
        var quoted=new CellRef("main.xlsx","A'B",2,2).AsRange();
        Check(ReferenceCandidateFilter.MayReference(new FormulaCell(other,"='A''B'!B2"),quoted),"Escaped sheet name retained");
        var resolver=new MetadataResolver(Books(),Parser);
        foreach(var formula in new[]{"=A1", "=SUM(A1:B5)","=Sheet1!B2", "=SUM(Sheet1:Sheet3!B2)", "=Rate", "=Table1[Amount]", "=INDEX(A1:B5,2,2)", "=IFERROR(Sheet3!B2,0)", "=SUM(1:3)", "=SUM(B:D)", "=INDIRECT(\"Sheet1!B2\")", "=CUSTOM(A1)", "='[Other.xlsx]Data'!A1"})
        {
            var source=new FormulaCell(other,formula);var analyzed=resolver.Analyze(source);
            Check(ReferenceCandidateFilter.MayReference(source,target) || (analyzed.Problem==null && analyzed.Dynamic.Count==0 && !analyzed.References.Any(r=>r.Intersect(target)!=null)), "Candidate filter agrees with full resolver: "+formula);
        }
    }
    private static void ParseTests()
    {
        const string sample = "=IF(H$1>YEAR('SMB Calc'!$F$12),\"\",AVERAGEIFS('SMB Calc'!$L91:$BP91,'SMB Calc'!$L$1:$BP$1,H$1,'SMB Calc'!$L$2:$BP$2,\"<=\"&'SMB Calc'!$F$12))";
        var parsed = Parse(sample); Check(parsed.Root.Name == "IF", "IF root"); Check(parsed.Root.Children.Count == 3, "IF arguments");
        foreach (var n in parsed.Root.Walk()) Check(sample.Substring(n.Start, n.Length) == n.Text, "Exact source spans: " + n.Text);
        Check(parsed.Root.Walk().Count(n => n.Kind == ExprKind.Reference) == 7, "7 references in sample");
        foreach (var formula in new[] { "=SUM(A:A)", "=SUM(1:3)", "=$A1+A$1+$A$1+A1", "='A''B'!A1", "=SUM(Sheet1:Sheet3!B2)", "=SUM(A1,B2:C3)", "=A1 B1", "={1,2;3,4}", "=IF(TRUE,,1)", "=IFERROR(1/0,0)", "=SUM(Table1[Amount])", "=Table1[@Amount]", "=INDEX(A1:C5,2,3)", "=A1#", "=@A1:A5", "=XLOOKUP(A1,B1:B5,C1:C5)", "=LET(x,A1,x+1)", "=SUM('[Other.xlsx]Data'!A1:A3)", "=[Book2]Sheet1!A1", "='C:\\Folder\\[Other.xlsx]Data'!A1", "=\"[book.xlsx]Sheet!A1\"" })
        { var p = Parse(formula); foreach (var n in p.Root.Walk()) Check(n.Start >= 0 && n.Start + n.Length <= formula.Length && formula.Substring(n.Start, n.Length) == n.Text, "Span in " + formula); }
        var column = Parse("=SUM(B:D)").Root.Children[0]; Check(column.R1 == 1 && column.R2 == 1048576 && column.C1 == 2 && column.C2 == 4, "Whole columns stay rectangular");
        var row = Parse("=SUM(2:7)").Root.Children[0]; Check(row.C1 == 1 && row.C2 == 16384 && row.R1 == 2 && row.R2 == 7, "Whole rows");
        var external = Parse("='[Other.xlsx]Data'!$A$5").Root; Check(external.Book == "Other.xlsx" && external.Sheet == "Data" && external.R1 == 5, "External workbook adaptation");
        Check(!Parser.Parse("=SUM(").Complete, "Malformed formula is partial");
        foreach (var formula in new[] { "=@INDEX($F$57:$F$59,$F$237)", "=MAX(0,(L153-L240)/@INDEX($F$57:$F$59,$F$237)-L239)", "=1+@INDEX(A1:A3,2)+SUM(A1,@INDEX(B1:B3,1))", "=SUM(Table1[@Amount])+LEN(\"@INDEX(A1,1)+\")", "='A@B+C'!A1+@INDEX(A1:A3,1)" })
        {
            var p = Parse(formula); foreach (var node in p.Root.Walk()) Check(formula.Substring(node.Start, node.Length) == node.Text, "Implicit operator source span");
            var normalized = Parser.NormalizeR1C1(formula, 6, 8); Check(!normalized.StartsWith("!unparsed:"), "Implicit intersection normalizes");
            Check(Parser.FromR1C1(normalized, 6, 8) == formula, "Implicit intersection survives R1C1 roundtrip: " + formula);
        }
        Check(Parse("=@INDEX(A1:A3,2)").Root.Name == "ImplicitIntersection", "Live @function creates implicit intersection node");
        Check(Parse("=LOG10(A1)").Root.Name == "LOG10" && !Parse("=LOG10(A1)").Root.IsExternal, "LOG10 is a built-in, not a cell-held callable");
        Check(Parse("=A1(2)").Root.IsExternal, "Cell-held callable is not evaluated as a built-in");
        Check(Parser.NormalizeR1C1("=@INDEX(A1:A3,2)", 6, 8) != Parser.NormalizeR1C1("=+INDEX(A1:A3,2)", 6, 8), "Implicit intersection differs from unary plus");
    }
    private static List<BookMetadata> Books()
    {
        var book = new BookMetadata { Id = "main.xlsx", Name = "main.xlsx" }; book.Sheets.AddRange(new[] { "Sheet1", "Sheet2", "Sheet3" });
        book.Names.Add(new NameMetadata { Name = "Rate", Formula = "=Sheet1!$B$2" }); book.Names.Add(new NameMetadata { Name = "Rate", Sheet = "Sheet2", Formula = "=Sheet2!$C$3" });
        book.Names.Add(new NameMetadata { Name = "Cycle", Formula = "=Cycle" });
        var table = new TableMetadata { Name = "Table1", Range = new RangeRef(book.Id, "Sheet1", 1, 1, 10, 2), HeaderRows = 1, TotalRows = 1 }; table.Columns.AddRange(new[] { "Key", "Amount" }); book.Tables.Add(table);
        var other = new BookMetadata { Id = "C:\\Other.xlsx", Name = "Other.xlsx" }; other.Sheets.Add("Data"); return new List<BookMetadata> { book, other };
    }
    private static void MetadataTests()
    {
        var resolver = new MetadataResolver(Books(), Parser); var cell = new CellRef("main.xlsx", "Sheet1", 3, 3);
        var three = resolver.Resolve(Parse("=Sheet1:Sheet3!A1").Root, cell); Check(three.Ranges.Count == 3, "3D range expands sheets only");
        Check(resolver.Resolve(Parse("=Rate").Root, cell).Ranges.Single().First.Equals(new CellRef("main.xlsx", "Sheet1", 2, 2)), "Workbook name");
        Check(resolver.Resolve(Parse("=Rate").Root, new CellRef("main.xlsx", "Sheet2", 1, 1)).Ranges.Single().First.Equals(new CellRef("main.xlsx", "Sheet2", 3, 3)), "Sheet-local name shadows workbook name");
        Check(resolver.Resolve(Parse("=Cycle").Root, cell).Problem != null, "Cyclic names terminate");
        var table = resolver.Resolve(Parse("=Table1[Amount]").Root, cell).Ranges.Single(); Check(table.R1 == 2 && table.R2 == 9 && table.C1 == 2, "Table excludes headers and totals");
        var current = resolver.Resolve(Parse("=Table1[@Amount]").Root, cell).Ranges.Single(); Check(current.R1 == 3 && current.R2 == 3 && current.C1 == 2, "This row");
        var ext = resolver.Resolve(Parse("='[Other.xlsx]Data'!B4").Root, cell); Check(ext.Ranges.Single().Book == "C:\\Other.xlsx", "Open workbook resolution");
        Check(resolver.Resolve(Parse("='[Closed.xlsx]Data'!B4").Root, cell).Problem != null, "Closed workbook explicitly unresolved");
        var dyn = resolver.Analyze(new FormulaCell(cell, "=INDIRECT(A1)")); Check(dyn.Dynamic.Count == 1 && dyn.References.Count == 1, "Static and dynamic dependencies kept separate");
        Check(resolver.Analyze(new FormulaCell(cell, "=MyUdf(A1)")).Problem != null, "Unknown UDF prevents false completeness");
        Check(resolver.Analyze(new FormulaCell(cell, "=SUM(A1#)")).Dynamic.Count == 1, "Spilled reference must be resolved dynamically");
        Check(Parser.FromR1C1("=R[-1]C", 6, 8) == "=H5", "Relative R1C1 origin");
    }
    private static void MapTests()
    {
        var a = Parser.NormalizeR1C1("=A1+$B$1", 1, 3); var b = Parser.NormalizeR1C1("=B1+$B$1", 1, 4); Check(a == b, "Copied right normalizes");
        Check(a != Parser.NormalizeR1C1("=B1+$C$1", 1, 4), "Absolute reference differences preserved");
        Check(Parser.NormalizeR1C1("=A1+2", 1, 3) != Parser.NormalizeR1C1("=B1+3", 1, 4), "Literal differences preserved");
        Check(MapClassifier.Classify(2d, "=B1", "RC[-1]", "RC[-1]", null, false, Parser) == MapCategory.CopiedAcross, "Across map");
        Check(MapClassifier.Classify(2d, "=B1", "RC[-1]", "RC[-1]", "RC[-1]", false, Parser) == MapCategory.CopiedBoth, "Both map");
        Check(MapClassifier.Classify(2d, "=Sheet2!B1", null, null, null, false, Parser) == MapCategory.CrossSheet, "Cross-sheet map");
        Check(MapClassifier.Classify(2d, "=1+1", null, null, null, false, Parser) == MapCategory.NoReferences, "Quasi-input map");
        Check(MapClassifier.Classify(null, null, null, null, null, false, Parser) == MapCategory.Empty, "Empty map");
        Check(MapClassifier.Classify(5d, null, null, null, null, true, Parser) == MapCategory.Validation, "Validation map");
    }
    private static void SettingsTests()
    {
        Check(Shortcut.Parse("Ctrl+Shift+Tab")!.OnKey() == "^+{TAB}", "Ctrl Shift Tab"); Check(Shortcut.Parse("Ctrl+Alt+F")!.OnKey() == "^%f", "Ctrl Alt F"); Check(Shortcut.Parse("") == null, "Disabled shortcut");
        Check(Shortcut.Validate(UserSettings.Defaults()) == null, "Default bindings valid"); Check(UserSettings.Defaults()["AutoFitColumns"]=="Ctrl+Shift+W","AutoFit default shortcut"); var duplicate = UserSettings.Defaults(); duplicate["ExactPaste"] = "Ctrl+Tab"; Check(Shortcut.Validate(duplicate) != null, "Duplicate bindings rejected");
        foreach (var key in new[] { "Alt+Tab", "Alt+F4", "Ctrl+Alt+Delete", "Q", "Ctrl+Ctrl+A" }) { var rejected = false; try { Shortcut.Parse(key); } catch (ArgumentException) { rejected = true; } Check(rejected, "Reserved or malformed shortcut " + key); }
        var temp = Path.Combine(Path.GetTempPath(), "FormulaExplorer-tests-" + Guid.NewGuid().ToString("N") + ".json"); try { new UserSettings().Save(temp); Check(UserSettings.Load(temp).Shortcuts["ExactPaste"] == "Ctrl+Alt+F", "Settings round trip"); var legacy=new UserSettings();legacy.Shortcuts.Remove("AutoFitColumns");legacy.Shortcuts["Precedents"]="Ctrl+Shift+W";legacy.Save(temp);var upgraded=UserSettings.Load(temp);Check(upgraded.Shortcuts["Precedents"]=="Ctrl+Shift+W" && upgraded.Shortcuts["AutoFitColumns"]=="" && Shortcut.Validate(upgraded.Shortcuts)==null,"New shortcut preserves existing user binding on collision"); } finally { if (File.Exists(temp)) File.Delete(temp); }
        var defaults=new UserSettings();Check(defaults.WindowWidth==620 && defaults.WindowHeight==280 && defaults.FormulaPanelHeight==34,"Compact initial window and formula panel");
        try { new UserSettings { GroupDependentsBySheet = true }.Save(temp); Check(UserSettings.Load(temp).GroupDependentsBySheet, "Sheet grouping survives restart"); } finally { if (File.Exists(temp)) File.Delete(temp); }
        Check(defaults.Shortcuts["Precedents"] == "Ctrl+Tab" && defaults.Shortcuts["Dependents"] == "Ctrl+Shift+Tab", "Ctrl+Tab explores formula; Shift reverses dependency direction");
        try
        {
            var old = new UserSettings { Version = 1, WindowLeft = 77, WindowWidth = 500 };
            old.Shortcuts["Precedents"] = "Ctrl+Shift+Tab"; old.Shortcuts["Dependents"] = "Ctrl+Tab"; old.Save(temp);
            var migrated = UserSettings.Load(temp);
            Check(migrated.Shortcuts["Precedents"] == "Ctrl+Tab" && migrated.Shortcuts["Dependents"] == "Ctrl+Shift+Tab" && migrated.Version == 2, "Old standard pair migrates to Explore Precedents on Ctrl+Tab");
            Check(migrated.WindowLeft == 77 && migrated.WindowWidth == 500 && migrated.Shortcuts["ExactPaste"] == "Ctrl+Alt+F", "Shortcut migration preserves window and other commands");
            migrated.Save(temp); Check(UserSettings.Load(temp).Shortcuts["Precedents"] == "Ctrl+Tab", "Shortcut migration is idempotent");
            old.Shortcuts["Precedents"] = "Ctrl+Q"; old.Save(temp);
            Check(UserSettings.Load(temp).Shortcuts["Precedents"] == "Ctrl+Q" && UserSettings.Load(temp).Shortcuts["Dependents"] == "Ctrl+Tab", "Custom trace bindings are preserved together");
            old.Shortcuts["Precedents"] = ""; old.Save(temp); Check(UserSettings.Load(temp).Shortcuts["Precedents"] == "", "Disabled command stays disabled");
            old.Version = 2; old.Shortcuts["Precedents"] = "Ctrl+Shift+Tab"; old.Save(temp);
            Check(UserSettings.Load(temp).Shortcuts["Precedents"] == "Ctrl+Shift+Tab", "Explicit reverse pair in new settings is preserved");
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
        try { var settings=new UserSettings{WindowWidth=420,WindowHeight=210,WindowLeft=111,WindowTop=222};settings.Save(temp);var loaded=UserSettings.Load(temp);Check(loaded.WindowWidth==420 && loaded.WindowHeight==210 && loaded.WindowLeft==111 && loaded.WindowTop==222,"User window size and position survive restart");settings.WindowLayoutVersion=2;settings.Save(temp);loaded=UserSettings.Load(temp);Check(loaded.WindowWidth==620 && loaded.WindowHeight==280 && loaded.WindowLeft==111,"Compact migration preserves user location"); } finally {if(File.Exists(temp))File.Delete(temp);}
    }
    private static void CriteriaTests()
    {
        Check(CriteriaMatcher.Matches("5", 5d), "Numeric equality matches numeric-looking text"); Check(!CriteriaMatcher.Matches("5", ">1"), "Numeric inequality excludes text"); Check(!CriteriaMatcher.Matches(null, 0d), "Zero criterion excludes truly blank cells");
        Check(!CriteriaMatcher.Matches(5d, "*"), "Wildcard excludes numeric cells"); Check(CriteriaMatcher.Matches(ExcelValue.Error("#N/A"), "#N/A"), "Error criterion"); Check(ExcelValue.IsError(unchecked((int)0x800A07FA)), "COM error HRESULT recognized"); Check(DisplayValue.Format(unchecked((int)0x800A07FA)) == "#N/A", "COM error display");
        Check(MapClassifier.Classify(unchecked((int)0x800A07FA), "=NA()", null, null, null, false, Parser) == MapCategory.Error, "Error formulas map as errors");
        Check(CriteriaMatcher.Matches(5d, ">=5"), ">="); Check(!CriteriaMatcher.Matches(4d, ">=5"), ">= rejects"); Check(CriteriaMatcher.Matches("Apple", "a*"), "Wildcard case insensitive"); Check(CriteriaMatcher.Matches("a*b", "a~*b"), "Escaped wildcard"); Check(!CriteriaMatcher.Matches("acb", "a~*b"), "Escaped wildcard literal"); Check(CriteriaMatcher.Matches(null, "="), "Empty criterion"); Check(CriteriaMatcher.Matches("x", "<>"), "Nonblank");
    }
    private static void MemoryIndexTests()
    {
        using (var index = DependencyIndex.CreateInMemory()) using (var isolated = DependencyIndex.CreateInMemory())
        {
            Check(index.IsInMemory && index.Path == "", "Memory index has no filesystem path");
            var resolver = new MetadataResolver(Books(), Parser);
            var row = resolver.Analyze(new FormulaCell(new CellRef("main.xlsx", "Sheet1", 1, 2), "=SUM(A:A)"));
            index.AddBatch(new[] { row });
            Check(System.Threading.Tasks.Task.Run(() => index.Dependents(new CellRef("main.xlsx", "Sheet1", 999999, 1).AsRange()).Count).Result == 1, "Shared RAM index supports worker queries and whole columns");
            Check(isolated.CountCells() == 0, "Separate RAM indexes never share workbook content");
            index.Reset(); Check(index.CountCells() == 0 && index.Dependents(row.Source.Cell.AsRange()).Count == 0, "RAM index reset clears cells and edges");
        }
    }
    private static void IndexTests()
    {
        var folder = Path.Combine(Path.GetTempPath(), "FormulaExplorer-tests-" + Guid.NewGuid().ToString("N"));
        try
        {
            using (var index = new DependencyIndex(Path.Combine(folder, "index.db")))
            {
                var resolver = new MetadataResolver(Books(), Parser); var rows = new[] { new FormulaCell(new CellRef("main.xlsx", "Sheet2", 1, 1), "=Sheet1!A1+SUM(Sheet1!B:B)"), new FormulaCell(new CellRef("main.xlsx", "Sheet3", 5, 5), "=SUM(Sheet1!A1:C10)"), new FormulaCell(new CellRef("C:\\Other.xlsx", "Data", 2, 2), "='[main.xlsx]Sheet1'!B7") }.Select(resolver.Analyze).ToList();
                index.AddBatch(rows); Check(index.CountCells() == 3, "Index rows"); var target = new CellRef("main.xlsx", "Sheet1", 7, 2); Check(index.Dependents(target.AsRange()).Count == 3, "Cross-sheet and cross-workbook reverse range query");
                Check(index.Dependents(new CellRef("main.xlsx", "Sheet1", 1000000, 2).AsRange()).Count == 1, "Whole column without expansion");
                Check(index.Dependents(target.AsRange(), 1, 1).Count == 1, "Pagination"); index.RemoveRange(new CellRef("main.xlsx", "Sheet2", 1, 1).AsRange()); Check(index.Dependents(target.AsRange()).Count == 2, "Delete stale dependency and rectangle"); index.Reset(); Check(index.CountCells() == 0, "Reset");
            }
        }
        finally { if (Directory.Exists(folder)) Directory.Delete(folder, true); }
    }
    private static void Benchmark(int count)
    {
        var folder = Path.Combine(Path.GetTempPath(), "FormulaExplorer-bench-" + Guid.NewGuid().ToString("N")); var clock = Stopwatch.StartNew(); var resolver = new MetadataResolver(Books(), Parser);
        try
        {
            using (var index = DependencyIndex.CreateInMemory())
            {
                for (var start = 1; start <= count; start += 2048)
                {
                    var batch = new List<IndexedFormula>(); for (var i = start; i < Math.Min(count + 1, start + 2048); i++) batch.Add(resolver.Analyze(new FormulaCell(new CellRef("main.xlsx", "Sheet1", i, 3), "=A" + i + "+B" + i, "=RC[-2]+RC[-1]")));
                    index.AddBatch(batch); if (start % 100352 == 1) Console.WriteLine("BENCH " + Math.Min(count, start + 2047) + " / " + count);
                }
                var indexing = clock.Elapsed.TotalSeconds; var timings = new List<double>(); for (var i = 0; i < 100; i++) { clock.Restart(); var results = index.Dependents(new CellRef("main.xlsx", "Sheet1", 1 + i * 7919 % count, 1).AsRange()); Check(results.Count == 1, "Benchmark result"); timings.Add(clock.Elapsed.TotalMilliseconds); }
                timings.Sort(); Console.WriteLine("BENCH formulas=" + count + " index_seconds=" + indexing.ToString("F2", System.Globalization.CultureInfo.InvariantCulture) + " query_p95_ms=" + timings[94].ToString("F2", System.Globalization.CultureInfo.InvariantCulture) + " private_mb=" + (Process.GetCurrentProcess().PrivateMemorySize64 / 1048576) + " database_mb=" + (index.IsInMemory ? 0 : new FileInfo(index.Path).Length / 1048576));
            }
        }
        finally { if (Directory.Exists(folder)) Directory.Delete(folder, true); }
    }
}
