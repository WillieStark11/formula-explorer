using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Parser;

namespace FormulaExplorer.Core
{
    public sealed class FormulaAdapter
    {
        public ParseResult Parse(string formula)
        {
            var context = Normalize(formula);
            try { return new ParseResult { Formula = formula, Root = FormulaParser<object?, Expr, ParseContext>.CellFormulaA1(context.Normalized, context, new Factory()) }; }
            catch (Exception ex) when (ex is ParsingException || ex is ArgumentException || ex is InvalidOperationException)
            { return new ParseResult { Formula = formula, Error = ex.Message, Root = new Expr { Kind = ExprKind.Unsupported, Text = formula, Length = formula.Length } }; }
        }
        public string NormalizeR1C1(string formula, int row, int col)
        {
            var c = Normalize(formula);
            try
            {
                var converted = FormulaConverter.ToR1C1(c.Normalized, row, col);
                foreach (var pair in c.Books) converted = converted.Replace("[" + pair.Key + "]", "[" + pair.Value + "]");
                return RestoreImplicitOperators(converted, c.ImplicitPluses);
            }
            catch (ParsingException) { return "!unparsed:" + formula; }
        }
        public string FromR1C1(string formula, int row, int col)
        {
            var c = Normalize(formula); var converted = FormulaConverter.ToA1(c.Normalized, row, col);
            foreach (var pair in c.Books) converted = converted.Replace("[" + pair.Key + "]", "[" + pair.Value + "]"); return "=" + RestoreImplicitOperators(converted, c.ImplicitPluses);
        }
        private static ParseContext Normalize(string formula)
        {
            var c = new ParseContext { Original = formula };
            var text = new StringBuilder(); var map = new List<int>(); var inText = false; var inSheet = false; var brackets = 0; var plus = 0;
            var start = formula.StartsWith("=", StringComparison.Ordinal) ? 1 : 0;
            for (var i = start; i < formula.Length; i++)
            {
                var ch = formula[i];
                if (ch == '\"')
                {
                    if (inText && i + 1 < formula.Length && formula[i + 1] == '\"') { text.Append("\"\""); map.Add(i); map.Add(++i); continue; }
                    inText = !inText;
                }
                if (!inText && ch == '\'') inSheet = !inSheet;
                // The OOXML parser accepts @references but not Excel's live @FUNCTION syntax.
                // Unary + has the same syntactic extent. Preserve the original source map and
                // restore the implicit-intersection node in the AST factory below.
                if (!inText && !inSheet && brackets == 0 && (ch == '@' || ch == '+'))
                { if (ch == '@') { c.ImplicitPluses.Add(plus); ch = '+'; } plus++; }
                if (!inText && ch == '[')
                {
                    var close = formula.IndexOf(']', i + 1);
                    if (close > i)
                    {
                        var candidate = formula.Substring(i + 1, close - i - 1);
                        var tail = formula.Substring(close + 1);
                        if (!candidate.Contains("[") && Regex.IsMatch(tail, @"^[^!(),+*/&=<>\[\]]*!"))
                        {
                            var prefix = "";
                            // Excel's live formula includes a closed workbook's directory; OOXML stores that in the link table.
                            var quote = text.ToString().LastIndexOf('\'');
                            if (quote >= 0)
                            {
                                var preceding = text.ToString(quote + 1, text.Length - quote - 1);
                                if (preceding.IndexOf('\\') >= 0 || preceding.IndexOf('/') >= 0)
                                { prefix = preceding; text.Remove(quote + 1, text.Length - quote - 1); map.RemoveRange(quote + 1, map.Count - quote - 1); }
                            }
                            var id = c.Books.Count + 1; c.Books[id] = prefix + candidate;
                            var replace = "[" + id + "]";
                            for (var j = 0; j < replace.Length; j++) { text.Append(replace[j]); map.Add(j == replace.Length - 1 ? close : i); }
                            i = close; continue;
                        }
                    }
                }
                if (!inText && !inSheet) { if (ch == '[') brackets++; else if (ch == ']') brackets = Math.Max(0, brackets - 1); }
                text.Append(ch); map.Add(i);
            }
            map.Add(formula.Length); c.Normalized = text.ToString(); c.Map = map.ToArray(); return c;
        }
        private static string RestoreImplicitOperators(string converted, HashSet<int> implicitPluses)
        {
            if (implicitPluses.Count == 0) return converted;
            var chars = converted.ToCharArray(); var inText = false; var inSheet = false; var brackets = 0; var plus = 0;
            for (var i = 0; i < chars.Length; i++)
            {
                var ch = chars[i]; if (ch == '"' && !inSheet) inText = !inText; if (ch == '\'' && !inText) inSheet = !inSheet;
                if (inText || inSheet) continue;
                if (ch == '[') brackets++;
                else if (ch == ']') brackets--;
                else if (ch == '+' && brackets == 0) { if (implicitPluses.Contains(plus)) chars[i] = '@'; plus++; }
            }
            return new string(chars);
        }
        private sealed class ParseContext
        {
            public string Original = "", Normalized = "";
            public int[] Map = Array.Empty<int>();
            public Dictionary<int, string> Books = new Dictionary<int, string>();
            public HashSet<int> ImplicitPluses = new HashSet<int>();
            public Expr Node(ExprKind kind, SymbolRange s)
            {
                var start = Map[Math.Min(s.Start, Map.Length - 1)]; var end = Map[Math.Min(s.End, Map.Length - 1)];
                return new Expr { Kind = kind, Start = start, Length = Math.Max(0, end - start), Text = Original.Substring(start, Math.Max(0, end - start)) };
            }
        }
        private sealed class Factory : IAstFactory<object?, Expr, ParseContext>
        {
            private Expr Literal(ParseContext c, SymbolRange s, object? value, ExprKind kind = ExprKind.Literal) { var n = c.Node(kind, s); n.Literal = value; return n; }
            private Expr Ref(ParseContext c, SymbolRange s, ReferenceArea a, string? sheet = null, string? last = null, int? book = null)
            {
                var n = c.Node(ExprKind.Reference, s); n.Sheet = sheet; n.LastSheet = last; n.Book = book.HasValue ? (c.Books.TryGetValue(book.Value, out var b) ? b : "[" + book + "]") : null;
                n.R1 = a.First.IsColumn ? 1 : a.First.RowValue; n.R2 = a.Second.IsColumn ? 1048576 : a.Second.RowValue;
                n.C1 = a.First.IsRow ? 1 : a.First.ColumnValue; n.C2 = a.Second.IsRow ? 16384 : a.Second.ColumnValue; return n;
            }
            private Expr Func(ParseContext c, SymbolRange s, string name, IReadOnlyList<Expr> args, bool external = false)
            { var n = c.Node(ExprKind.Function, s); n.Name = name.Replace("_xlfn.", "").Replace("_xlws.", "").ToUpperInvariant(); n.Children = args.ToList(); if (external) n.Book = "<external function>"; return n; }
            private Expr NameNode(ParseContext c, SymbolRange s, string name, string? sheet = null, int? book = null)
            { var n = c.Node(ExprKind.Name, s); n.Name = name; n.Sheet = sheet; if (book.HasValue) n.Book = c.Books.TryGetValue(book.Value, out var b) ? b : "[" + book + "]"; return n; }
            private Expr Structure(ParseContext c, SymbolRange s, string? table, StructuredReferenceArea flags, string? first, string? last, int? book = null)
            {
                if (first != null && first.StartsWith("@", StringComparison.Ordinal)) { first = first.Substring(1); if (last != null && last.StartsWith("@", StringComparison.Ordinal)) last = last.Substring(1); flags = StructuredReferenceArea.ThisRow; }
                var n = c.Node(ExprKind.Structured, s); n.Table = table; n.StructureFlags = (int)flags; n.FirstColumn = first; n.LastColumn = last; if (book.HasValue) n.Book = c.Books.TryGetValue(book.Value, out var b) ? b : "[" + book + "]"; return n;
            }
            public object LogicalValue(ParseContext c, SymbolRange s, bool v) => v;
            public object NumberValue(ParseContext c, SymbolRange s, double v) => v;
            public object TextValue(ParseContext c, SymbolRange s, string v) => v;
            public object ErrorValue(ParseContext c, SymbolRange s, ReadOnlySpan<char> v) => ExcelValue.Error(v.ToString());
            public Expr ArrayNode(ParseContext c, SymbolRange s, int rows, int cols, IReadOnlyList<object?> values)
            { var a = new object?[rows, cols]; for (var r = 0; r < rows; r++) for (var col = 0; col < cols; col++) a[r, col] = values[r * cols + col]; return Literal(c, s, a, ExprKind.Array); }
            public Expr BlankNode(ParseContext c, SymbolRange s) => Literal(c, s, null, ExprKind.Blank);
            public Expr LogicalNode(ParseContext c, SymbolRange s, bool v) => Literal(c, s, v);
            public Expr ErrorNode(ParseContext c, SymbolRange s, ReadOnlySpan<char> v) => Literal(c, s, ExcelValue.Error(v.ToString()), ExprKind.Error);
            public Expr NumberNode(ParseContext c, SymbolRange s, double v) => Literal(c, s, v);
            public Expr TextNode(ParseContext c, SymbolRange s, string v) => Literal(c, s, v);
            public Expr Reference(ParseContext c, SymbolRange s, ReferenceArea a) => Ref(c, s, a);
            public Expr SheetReference(ParseContext c, SymbolRange s, string sheet, ReferenceArea a) => Ref(c, s, a, sheet);
            public Expr BangReference(ParseContext c, SymbolRange s, ReferenceArea a) => Ref(c, s, a);
            public Expr Reference3D(ParseContext c, SymbolRange s, string first, string last, ReferenceArea a) => Ref(c, s, a, first, last);
            public Expr ExternalSheetReference(ParseContext c, SymbolRange s, int book, string sheet, ReferenceArea a) => Ref(c, s, a, sheet, null, book);
            public Expr ExternalReference3D(ParseContext c, SymbolRange s, int book, string first, string last, ReferenceArea a) => Ref(c, s, a, first, last, book);
            public Expr Function(ParseContext c, SymbolRange s, ReadOnlySpan<char> name, IReadOnlyList<Expr> args) => Func(c, s, name.ToString(), args);
            public Expr Function(ParseContext c, SymbolRange s, string sheet, ReadOnlySpan<char> name, IReadOnlyList<Expr> args) => Func(c, s, name.ToString(), args, true);
            public Expr ExternalFunction(ParseContext c, SymbolRange s, int book, string sheet, ReadOnlySpan<char> name, IReadOnlyList<Expr> args) => Func(c, s, name.ToString(), args, true);
            public Expr ExternalFunction(ParseContext c, SymbolRange s, int book, ReadOnlySpan<char> name, IReadOnlyList<Expr> args) => Func(c, s, name.ToString(), args, true);
            public Expr CellFunction(ParseContext c, SymbolRange s, RowCol cell, IReadOnlyList<Expr> args)
            { var name = cell.GetDisplayStringA1(); return Func(c, s, name, args, !FunctionCatalog.SafeToEvaluate.Contains(name)); }
            public Expr StructureReference(ParseContext c, SymbolRange s, StructuredReferenceArea a, string? first, string? last) => Structure(c, s, null, a, first, last);
            public Expr StructureReference(ParseContext c, SymbolRange s, string table, StructuredReferenceArea a, string? first, string? last) => Structure(c, s, table, a, first, last);
            public Expr ExternalStructureReference(ParseContext c, SymbolRange s, int book, string table, StructuredReferenceArea a, string? first, string? last) => Structure(c, s, table, a, first, last, book);
            public Expr Name(ParseContext c, SymbolRange s, string name) => NameNode(c, s, name);
            public Expr SheetName(ParseContext c, SymbolRange s, string sheet, string name) => NameNode(c, s, name, sheet);
            public Expr BangName(ParseContext c, SymbolRange s, string name) => NameNode(c, s, name);
            public Expr ExternalName(ParseContext c, SymbolRange s, int book, string name) => NameNode(c, s, name, null, book);
            public Expr ExternalSheetName(ParseContext c, SymbolRange s, int book, string sheet, string name) => NameNode(c, s, name, sheet, book);
            public Expr BinaryNode(ParseContext c, SymbolRange s, BinaryOperation op, Expr left, Expr right)
            { var n = c.Node(ExprKind.Binary, s); n.Name = op.ToString(); n.Children.Add(left); n.Children.Add(right); return n; }
            public Expr Unary(ParseContext c, SymbolRange s, UnaryOperation op, Expr value)
            { var n = c.Node(ExprKind.Unary, s); n.Name = n.Text.TrimStart().StartsWith("@", StringComparison.Ordinal) ? "ImplicitIntersection" : op.ToString(); n.Children.Add(value); return n; }
            public Expr Nested(ParseContext c, SymbolRange s, Expr value)
            { var n = c.Node(ExprKind.Nested, s); n.Children.Add(value); return n; }
        }
    }
}
