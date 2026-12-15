using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using FormulaExplorer.Core;

internal static partial class Program
{
    private static void SelectionDependencyTests()
    {
        const string book = "main.xlsx";
        const string sheet = "Sheet1";
        RangeRef Box(int r1, int c1, int r2, int c2) => new RangeRef(book, sheet, r1, c1, r2, c2);
        var target = Box(14, 2, 15, 2);
        var first = Box(14, 2, 14, 2);
        var third = Box(16, 2, 16, 2);
        var selection = new DependencyTargets(new[] { third, first, first });
        var same = new DependencyTargets(new[] { first, third });
        Check(selection.Equals(same) && selection.GetHashCode() == same.GetHashCode(), "Query cache ignores selection order and duplicates");
        Check(selection.Overlaps(Box(15, 2, 16, 2)) && !selection.Overlaps(Box(15, 2, 15, 2)), "The gap in a multi-area selection stays empty");
        Check(!selection.Overlaps(new RangeRef(book, "Sheet2", 14, 2, 14, 2)), "Ranges on different sheets do not intersect");
        var random = new Random(211);
        RangeRef RandomBox() { var row = random.Next(1, 1500); var col = random.Next(1, 500); return Box(row, col, row + random.Next(75), col + random.Next(10)); }
        var blocks = Enumerable.Range(0, 100).Select(_ => RandomBox()).ToList();
        var many = new DependencyTargets(blocks);
        for (int i = 0; i < 250; i++)
        {
            var reference = RandomBox();
            Check(many.Overlaps(reference) == blocks.Any(area => area.Intersect(reference) != null), "Area filter matches exhaustive intersection");
        }
        var all = Box(1, 1, 1048576, 16384);
        var cross = DependentRanges.Union(new[] { Box(1, 1, 1048576, 1), Box(1, 1, 1, 16384), first }, CancellationToken.None);
        Check(cross.Sum(r => r.Count) == 1048576L + 16384 && cross.Count == 4, "A:A plus 1:1 with one extra cell stays rectangular and exact");
        var complete = DependentRanges.Union(new[] { all, target, first, third, all }, CancellationToken.None);
        Check(complete.Count == 1 && complete[0].Equals(all), "A whole sheet and contained cells merge without expansion");
        var merged = DependentRanges.Union(new[] { Box(1, 1, 2, 2), Box(2, 2, 3, 3), new RangeRef(book, "Sheet2", 1, 1, 3, 3) }, CancellationToken.None);
        Check(merged.Select(r => r.Address).SequenceEqual(new[] { "A1:B1", "A2:C2", "B3:C3", "A1:C3" }), "Overlapping rectangles retain holes and separate sheets");
        for (int sample = 0; sample < 20; sample++)
        {
            var input = Enumerable.Range(0, 15).Select(_ => Box(random.Next(1, 11), random.Next(1, 11), random.Next(1, 11), random.Next(1, 11))).ToList();
            var union = DependentRanges.Union(input, CancellationToken.None);
            for (int row = 1; row <= 10; row++) for (int col = 1; col <= 10; col++)
            {
                var cell = new CellRef(book, sheet, row, col);
                Check(union.Count(r => r.Contains(cell)) == (input.Any(r => r.Contains(cell)) ? 1 : 0), "Union is disjoint and covers exactly the original cells");
            }
        }

        var resolver = new MetadataResolver(Books(), Parser);
        IndexedFormula Analyze(int row, int col, string text, string name = sheet) =>
            resolver.Analyze(new FormulaCell(new CellRef(book, name, row, col), text, Parser.NormalizeR1C1(text, row, col), true));

        var sum = Analyze(20, 1, "=SUMIF(A1:A5,\">0\",B1)");
        var average = Analyze(21, 1, "=AVERAGEIF(Sheet2!A1:C3,\">0\",Sheet1!B2)");
        Check(sum.References.Contains(Box(1, 2, 5, 2)) && sum.Dynamic.Count == 0, "SUMIF follows the resized output range");
        Check(average.References.Contains(Box(2, 2, 4, 4)), "AVERAGEIF resizes in both dimensions on the output sheet");
        Check(Analyze(22, 1, "=SUMIF(A1:A5,1,B1048576)").Problem != null, "Out-of-bounds result range is diagnosed");
        Check(Analyze(23, 1, "=SUMIF(A1:A5,1,INDEX(B1:C5,1,2))").Dynamic.Any(MetadataResolver.IsConditionalRange), "Computed sum range needs actual coordinates");
        foreach (var text in new[] { "=SUM(A1:INDEX(A3:A5,2))", "=SUM(INDEX(A3:A5,2):A7)", "=SUM(A1:OFFSET(A1,4,0))" })
        {
            var analyzed = Analyze(24, 1, text);
            Check(analyzed.Dynamic.Any(n => n.Name == "Range") && analyzed.References.Count >= 2, "Resolve dynamic span and retain structural links " + text);
        }
        foreach (var text in new[] { "=SUM(A1:INDEX(A1:A5,2))", "=SUM(INDEX(A1:A5,2):A5)", "=SUM(INDEX(A1:A5,1):INDEX(A1:A5,3))" })
        {
            var analyzed = Analyze(25, 1, text);
            Check(analyzed.Dynamic.Count == 0 && analyzed.References.Contains(Box(1, 1, 5, 1)), "Covered INDEX endpoints need no Excel calls " + text);
        }
        var lookup = Analyze(75, 8, "=IFERROR(LOOKUP(2,1/(Sheet2!C7:C26>0),Sheet2!B7:B26),Sheet3!D10)");
        Check(lookup.Problem == null && lookup.References.Count == 3 && lookup.Dynamic.Count == 0, "LOOKUP vector expression keeps all three references without a warning");

        using (var index = DependencyIndex.CreateInMemory())
        {
            var rows = new List<IndexedFormula>();
            for (int row = 14; row <= 16; row++)
            {
                rows.Add(Analyze(row, 3, "=B" + row + "*2"));
                rows.Add(Analyze(row, 4, "=C" + row + "+B" + row));
                rows.Add(Analyze(row, 3, "=Sheet1!B" + row, "Sheet2"));
            }
            rows.Add(Analyze(7, 2, "=SUM(Sheet1!B10:B33)+Sheet1!B14", "Sheet3"));
            rows.Add(Analyze(1, 5, "='[Closed.xlsx]Data'!A1+H1"));
            rows.Add(sum); rows.Add(average); rows.Add(lookup);
            index.AddBatch(rows);
            Check(index.Dependents(Box(5, 2, 5, 2)).Contains(sum.Source.Cell), "Reverse lookup finds the implicit SUMIF output");
            var contiguous = index.Query(new DependencyTargets(new[] { target }), 0, 100, true);
            var groups = DependentRanges.Group(contiguous.Cells, CancellationToken.None, contiguous.Templates);
            Check(contiguous.WarningCount == 0, "Unrelated closed workbook does not invalidate this query");
            Check(contiguous.Cells.Count == 7 && groups.Select(g => g.Address).SequenceEqual(new[] { "C14:C15", "D14:D15", "C14:C15", "B7" }), "Different R1C1 formulas stay in separate groups");
            var single = index.Query(new DependencyTargets(new[] { first }), 0, 100, false);
            Check(single.Templates.Count == 0 && DependentRanges.Group(single.Cells, CancellationToken.None, single.Templates)[0].Address == "C14:D14", "Single-cell queries retain compact grouping");
            var scattered = index.Query(selection, 0, 100, false);
            Check(scattered.Cells.Count == 7 && scattered.Cells.All(c => c.Row != 15), "Multi-area lookup neither fills holes nor repeats a dependent");
            Check(index.Query(selection, 3, 2, false).Cells.SequenceEqual(scattered.Cells.Skip(3).Take(2)), "Paginate after removing duplicates");
            var warnings = index.Query(new DependencyTargets(new[] { Box(1, 8, 1, 8) }), 0, 100, true);
            Check(warnings.WarningCount == 1 && warnings.Warnings[0].Contains("Sheet1!E1") && warnings.Warnings[0].Contains("Closed.xlsx"), "Related incomplete references identify cell and cause");
            index.AddBatch(new[] { Analyze(9, 6, "=HiddenLinks(B14)") });
            var udf = index.Query(selection, 0, 1, true);
            Check(udf.WarningCount == 1 && udf.Warnings[0].Contains("Sheet1!F9") && udf.Warnings[0].Contains("HIDDENLINKS"), "Potential hidden links show their source even outside the first page");
            var other = index.Query(new DependencyTargets(new[] { third }), 0, 100, true);
            Check(other.WarningCount == 1 && other.Warnings[0].Contains("Возможная связь"), "Unverified UDF is distinguished from a confirmed hit");
        }
    }
}
