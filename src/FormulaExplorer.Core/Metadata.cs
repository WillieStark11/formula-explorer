using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Parser;

namespace FormulaExplorer.Core
{
    public sealed class BookMetadata
    {
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public List<string> Sheets { get; } = new List<string>();
        public List<NameMetadata> Names { get; } = new List<NameMetadata>();
        public List<TableMetadata> Tables { get; } = new List<TableMetadata>();
    }
    public sealed class NameMetadata
    {
        public string Name { get; set; } = "";
        public string? Sheet { get; set; }
        public string Formula { get; set; } = "";
        public string? FormulaR1C1 { get; set; }
        public List<RangeRef> Resolved { get; } = new List<RangeRef>();
    }
    public sealed class TableMetadata
    {
        public string Name { get; set; } = "";
        public RangeRef Range { get; set; } = null!;
        public int HeaderRows { get; set; } = 1;
        public int TotalRows { get; set; }
        public List<string> Columns { get; } = new List<string>();
    }
    public sealed class MetadataResolver
    {
        private readonly IReadOnlyList<BookMetadata> _books;
        private readonly FormulaAdapter _parser;
        public MetadataResolver(IReadOnlyList<BookMetadata> books, FormulaAdapter parser) { _books = books; _parser = parser; }
        public Resolution Resolve(Expr node, CellRef origin) => Resolve(node, origin, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        public Tuple<string, CellRef>? Definition(Expr node, CellRef origin)
        {
            var book = FindBook(node.Book ?? origin.Book);
            if (book == null) return null; var sheet = node.Sheet ?? origin.Sheet;
            var name = book.Names.FirstOrDefault(n => n.Sheet != null && Eq(n.Sheet, sheet) && Eq(n.Name, node.Name)) ?? book.Names.FirstOrDefault(n => n.Sheet == null && Eq(n.Name, node.Name));
            if (name == null) return null;
            try
            {
                var formula = String.IsNullOrEmpty(name.FormulaR1C1) ? name.Formula : _parser.FromR1C1(name.FormulaR1C1!, origin.Row, origin.Col);
                return Tuple.Create(formula, new CellRef(book.Id, sheet, origin.Row, origin.Col));
            }
            catch (ClosedXML.Parser.ParsingException) { return null; }
        }
        private BookMetadata? FindBook(string id) => _books.FirstOrDefault(b => Eq(b.Id, id) || Eq(b.Name, System.IO.Path.GetFileName(id)));
        private Resolution Resolve(Expr node, CellRef origin, HashSet<string> visited)
        {
            var result = new Resolution();
            var book = _books.FirstOrDefault(b => StringComparer.OrdinalIgnoreCase.Equals(b.Id, node.Book ?? origin.Book) || node.Book != null && StringComparer.OrdinalIgnoreCase.Equals(b.Name, System.IO.Path.GetFileName(node.Book)));
            if (book == null) { result.Problem = "Книга закрыта: " + (node.Book ?? origin.Book); return result; }
            var sheet = node.Sheet ?? origin.Sheet;
            if (node.Kind == ExprKind.Reference)
            {
                var from = book.Sheets.FindIndex(s => StringComparer.OrdinalIgnoreCase.Equals(s, sheet));
                var to = node.LastSheet == null ? from : book.Sheets.FindIndex(s => StringComparer.OrdinalIgnoreCase.Equals(s, node.LastSheet));
                if (from < 0 || to < 0) { result.Problem = "Лист недоступен: " + sheet; return result; }
                for (var i = Math.Min(from, to); i <= Math.Max(from, to); i++) result.Ranges.Add(new RangeRef(book.Id, book.Sheets[i], node.R1, node.C1, node.R2, node.C2));
            }
            else if (node.Kind == ExprKind.Name)
            {
                var name = book.Names.FirstOrDefault(n => n.Sheet != null && Eq(n.Sheet, sheet) && Eq(n.Name, node.Name)) ?? book.Names.FirstOrDefault(n => n.Sheet == null && Eq(n.Name, node.Name));
                if (name == null) { result.Problem = "Имя не найдено: " + node.Name; return result; }
                if (name.Resolved.Count > 0) { result.Ranges.AddRange(name.Resolved); return result; }
                var key = book.Id + "|" + sheet + "|" + node.Name;
                if (!visited.Add(key)) { result.Problem = "Циклическое имя: " + node.Name; return result; }
                var definition = Definition(node, origin);
                if (definition == null)
                {
                    result.Problem = "Не удалось разобрать определение имени " + node.Name;
                    result.MayHideReferences = true;
                    visited.Remove(key);
                    return result;
                }
                var parsed = _parser.Parse(definition.Item1);
                if (!parsed.Complete) { result.Problem = parsed.Error; result.MayHideReferences = true; }
                foreach (var child in parsed.Root.Walk().Where(IsReference))
                {
                    var r = Resolve(child, new CellRef(book.Id, sheet, origin.Row, origin.Col), visited);
                    result.Ranges.AddRange(r.Ranges);
                    if (r.Problem != null) result.Problem = r.Problem;
                    result.NeedsEvaluation |= r.NeedsEvaluation;
                    result.MayHideReferences |= r.MayHideReferences;
                }
                result.NeedsEvaluation |= parsed.Root.HasDynamicReferences;
                if (parsed.Root.Walk().Any(n => n.Kind == ExprKind.Function && (n.IsExternal || !FunctionCatalog.HasKnownDependencies(n.Name))))
                { result.Problem = "Имя содержит неподдерживаемую функцию: " + node.Name; result.MayHideReferences = true; }
                visited.Remove(key);
            }
            else if (node.Kind == ExprKind.Structured)
            {
                var table = node.Table == null ? book.Tables.FirstOrDefault(t => t.Range.Contains(origin)) : book.Tables.FirstOrDefault(t => Eq(t.Name, node.Table));
                if (table == null) { result.Problem = "Таблица не найдена: " + node.Table; return result; }
                var r = table.Range; var first = String.IsNullOrEmpty(node.FirstColumn) ? 0 : table.Columns.FindIndex(s => Eq(s, node.FirstColumn));
                var last = String.IsNullOrEmpty(node.LastColumn) ? (String.IsNullOrEmpty(node.FirstColumn) ? table.Columns.Count - 1 : first) : table.Columns.FindIndex(s => Eq(s, node.LastColumn));
                if (first < 0 || last < 0) { result.Problem = "Столбец таблицы не найден"; return result; }
                var flags = (StructuredReferenceArea)node.StructureFlags;
                if (flags.HasFlag(StructuredReferenceArea.ThisRow))
                { if (origin.Row < r.R1 + table.HeaderRows || origin.Row > r.R2 - table.TotalRows) result.Problem = "Ссылка на текущую строку вне данных таблицы"; else result.Ranges.Add(new RangeRef(r.Book, r.Sheet, origin.Row, r.C1 + first, origin.Row, r.C1 + last)); return result; }
                if (flags.HasFlag(StructuredReferenceArea.All)) result.Ranges.Add(new RangeRef(r.Book, r.Sheet, r.R1, r.C1 + first, r.R2, r.C1 + last));
                else
                {
                    if (flags == StructuredReferenceArea.None || flags.HasFlag(StructuredReferenceArea.Data))
                        if (r.R1 + table.HeaderRows <= r.R2 - table.TotalRows) result.Ranges.Add(new RangeRef(r.Book, r.Sheet, r.R1 + table.HeaderRows, r.C1 + first, r.R2 - table.TotalRows, r.C1 + last));
                    if (flags.HasFlag(StructuredReferenceArea.Headers) && table.HeaderRows > 0) result.Ranges.Add(new RangeRef(r.Book, r.Sheet, r.R1, r.C1 + first, r.R1 + table.HeaderRows - 1, r.C1 + last));
                    if (flags.HasFlag(StructuredReferenceArea.Totals) && table.TotalRows > 0) result.Ranges.Add(new RangeRef(r.Book, r.Sheet, r.R2 - table.TotalRows + 1, r.C1 + first, r.R2, r.C1 + last));
                }
            }
            return result;
        }
        public IndexedFormula Analyze(FormulaCell cell)
        {
            var parsed = _parser.Parse(cell.Formula); var indexed = new IndexedFormula { Source = cell };
            if (parsed.Error != null) indexed.Report("Не удалось разобрать формулу. " + parsed.Error, true);
            foreach (var node in parsed.Root.Walk())
            {
                if (IsReference(node))
                {
                    var result = Resolve(node, cell.Cell);
                    indexed.References.AddRange(result.Ranges);
                    if (result.Problem != null) indexed.Report(result.Problem, result.MayHideReferences);
                    if (result.NeedsEvaluation) indexed.Dynamic.Add(node);
                }
                if (node.Kind == ExprKind.Function && (node.Name == "INDIRECT" || node.Name == "OFFSET")) indexed.Dynamic.Add(node);
                if (node.Kind == ExprKind.Unary && node.Name == "SpillRange") indexed.Dynamic.Add(node);
                // A1:INDEX(A3:A5,2) includes A2, which neither endpoint mentions.
                // Also keep the explicit structural inputs of INDEX, OFFSET etc.
                if (node.Kind == ExprKind.Binary && node.Name == "Range" && !CoveredByExplicitRange(node, cell.Cell))
                    indexed.Dynamic.Add(node);
                if (node.Kind != ExprKind.Function) continue;
                if (node.IsExternal || !FunctionCatalog.HasKnownDependencies(node.Name))
                    indexed.Report("Не поддерживается анализ функции " + node.Name, true);
                else if (IsConditionalRange(node)) AddConditionalRange(indexed, node);
            }
            return indexed;
        }

        private bool CoveredByExplicitRange(Expr range, CellRef origin)
        {
            // A1:INDEX(A1:A5,n) can never introduce a structural dependency
            // outside A1:A5. Avoid Excel calls (including unused IF branches)
            // only when the explicit operands prove containment.
            RangeRef? Bounds(Expr operand)
            {
                if (operand.Kind == ExprKind.Function && operand.Name == "INDEX" && !operand.IsExternal && operand.Children.Count > 0)
                    operand = operand.Children[0];
                if (operand.Kind != ExprKind.Reference || operand.LastSheet != null) return null;
                var resolved = Resolve(operand, origin);
                return resolved.Ranges.Count == 1 ? resolved.Ranges[0] : null;
            }
            if (range.Children.Count != 2) return false;
            var a = Bounds(range.Children[0]);
            var b = Bounds(range.Children[1]);
            if (a == null || b == null) return false;
            var common = a.Intersect(b);
            return common != null && (common.Equals(a) || common.Equals(b));
        }

        public static bool IsConditionalRange(Expr node) => node.Kind == ExprKind.Function
            && (node.Name == "SUMIF" || node.Name == "AVERAGEIF") && node.Children.Count >= 3;

        private void AddConditionalRange(IndexedFormula indexed, Expr node)
        {
            // Excel resizes the third argument from its upper-left corner to
            // the dimensions of the criteria range. Avoid Excel calls for A1s.
            var criteria = node.Children[0];
            var output = node.Children[2];
            if (output.Kind == ExprKind.Blank) return;
            if (IsReference(criteria) && IsReference(output))
            {
                var test = Resolve(criteria, indexed.Source.Cell);
                var source = Resolve(output, indexed.Source.Cell);
                if (!test.NeedsEvaluation && !source.NeedsEvaluation)
                {
                    if (test.Ranges.Count == 1 && source.Ranges.Count == 1)
                        AddConditionalOutput(indexed, test.Ranges[0], source.Ranges[0]);
                    return;
                }
            }
            indexed.Dynamic.Add(node);
        }

        public static void AddConditionalOutput(IndexedFormula indexed, RangeRef criteria, RangeRef output)
        {
            var row = output.R1 + criteria.R2 - criteria.R1;
            var col = output.C1 + criteria.C2 - criteria.C1;
            if (row > 1048576 || col > 16384)
            {
                indexed.Report("Диапазон результата выходит за границы листа", false);
                return;
            }
            if (row > output.R2 || col > output.C2)
                indexed.References.Add(new RangeRef(output.Book, output.Sheet, output.R1, output.C1, row, col));
        }
        public static bool IsReference(Expr n) => n.Kind == ExprKind.Reference || n.Kind == ExprKind.Name || n.Kind == ExprKind.Structured;
        private static bool Eq(string? a, string? b) => StringComparer.OrdinalIgnoreCase.Equals(a, b);
    }
}
