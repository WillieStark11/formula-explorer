using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace FormulaExplorer.Core
{
    public enum AnalysisState { Stale, Indexing, Ready, Partial, Paused }
    public enum ExprKind { Blank, Literal, Error, Reference, Name, Structured, Function, Binary, Unary, Array, Nested, Unsupported }
    public sealed class CellRef : IEquatable<CellRef>
    {
        public string Book { get; }
        public string Sheet { get; }
        public int Row { get; }
        public int Col { get; }
        public CellRef(string book, string sheet, int row, int col) { Book = book; Sheet = sheet; Row = row; Col = col; }
        public string Address => ColumnName(Col) + Row.ToString(CultureInfo.InvariantCulture);
        public string Location => "[" + System.IO.Path.GetFileName(Book) + "]" + Sheet + "!" + Address;
        public RangeRef AsRange() => new RangeRef(Book, Sheet, Row, Col, Row, Col);
        public bool Equals(CellRef? other) => other != null && Row == other.Row && Col == other.Col && StringComparer.OrdinalIgnoreCase.Equals(Book, other.Book) && StringComparer.OrdinalIgnoreCase.Equals(Sheet, other.Sheet);
        public override bool Equals(object? obj) => Equals(obj as CellRef);
        public override int GetHashCode() => StringComparer.OrdinalIgnoreCase.GetHashCode(Book) ^ StringComparer.OrdinalIgnoreCase.GetHashCode(Sheet) ^ Row * 397 ^ Col;
        public override string ToString() => Location;
        public static string ColumnName(int col) { var s = ""; while (col > 0) { col--; s = (char)('A' + col % 26) + s; col /= 26; } return s; }
    }
    public sealed class RangeRef : IEquatable<RangeRef>
    {
        public string Book { get; }
        public string Sheet { get; }
        public int R1 { get; }
        public int C1 { get; }
        public int R2 { get; }
        public int C2 { get; }
        public RangeRef(string book, string sheet, int r1, int c1, int r2, int c2)
        {
            Book = book; Sheet = sheet; R1 = Math.Min(r1, r2); C1 = Math.Min(c1, c2); R2 = Math.Max(r1, r2); C2 = Math.Max(c1, c2);
            if (R1 < 1 || C1 < 1 || R2 > 1048576 || C2 > 16384) throw new ArgumentOutOfRangeException(nameof(r1));
        }
        public CellRef First => new CellRef(Book, Sheet, R1, C1);
        public long Count => (long)(R2 - R1 + 1) * (C2 - C1 + 1);
        public string Address => First.Address + (Count == 1 ? "" : ":" + CellRef.ColumnName(C2) + R2);
        public string Location => "[" + System.IO.Path.GetFileName(Book) + "]" + Sheet + "!" + Address;
        public bool Contains(CellRef c) => SameSheet(c.Book, c.Sheet) && c.Row >= R1 && c.Row <= R2 && c.Col >= C1 && c.Col <= C2;
        public bool SameSheet(string book, string sheet) => StringComparer.OrdinalIgnoreCase.Equals(Book, book) && StringComparer.OrdinalIgnoreCase.Equals(Sheet, sheet);
        public RangeRef? Intersect(RangeRef r) => !SameSheet(r.Book, r.Sheet) || Math.Max(R1, r.R1) > Math.Min(R2, r.R2) || Math.Max(C1, r.C1) > Math.Min(C2, r.C2) ? null : new RangeRef(Book, Sheet, Math.Max(R1, r.R1), Math.Max(C1, r.C1), Math.Min(R2, r.R2), Math.Min(C2, r.C2));
        public bool Equals(RangeRef? r) => r != null && SameSheet(r.Book, r.Sheet) && R1 == r.R1 && C1 == r.C1 && R2 == r.R2 && C2 == r.C2;
        public override bool Equals(object? o) => Equals(o as RangeRef);
        public override int GetHashCode() => First.GetHashCode() ^ R2 * 31 ^ C2;
        public override string ToString() => Location;
    }
    public sealed class Expr
    {
        public ExprKind Kind { get; set; }
        public string Text { get; set; } = "";
        public string Name { get; set; } = "";
        public int Start { get; set; }
        public int Length { get; set; }
        public object? Literal { get; set; }
        public List<Expr> Children { get; set; } = new List<Expr>();
        public string? Book { get; set; }
        public string? Sheet { get; set; }
        public string? LastSheet { get; set; }
        public int R1 { get; set; }
        public int C1 { get; set; }
        public int R2 { get; set; }
        public int C2 { get; set; }
        public string? Table { get; set; }
        public string? FirstColumn { get; set; }
        public string? LastColumn { get; set; }
        public int StructureFlags { get; set; }
        public bool IsExternal => Book != null;
        public IEnumerable<Expr> Walk() { yield return this; foreach (var c in Children) foreach (var n in c.Walk()) yield return n; }
        public bool HasDynamicReferences => Walk().Any(x => x.Kind == ExprKind.Function && (x.Name == "INDIRECT" || x.Name == "OFFSET")
            || x.Kind == ExprKind.Unary && x.Name == "SpillRange" || x.Kind == ExprKind.Binary && x.Name == "Range");
    }
    public sealed class ParseResult
    {
        public string Formula { get; set; } = "";
        public Expr Root { get; set; } = new Expr();
        public string? Error { get; set; }
        public bool Complete => Error == null;
    }
    public sealed class FormulaCell
    {
        public CellRef Cell { get; }
        public string Formula { get; }
        public string Template { get; }
        public bool ConfirmedFormula { get; }
        public FormulaCell(CellRef cell, string formula, string template = "", bool confirmedFormula = false) { Cell = cell; Formula = formula; Template = template; ConfirmedFormula = confirmedFormula; }
    }
    public sealed class IndexedFormula
    {
        public FormulaCell Source { get; set; } = null!;
        public List<RangeRef> References { get; } = new List<RangeRef>();
        public List<Expr> Dynamic { get; } = new List<Expr>();
        public string? Problem { get; set; }
        public bool MayHideReferences { get; private set; }
        public void Report(string message, bool mayHideReferences)
        {
            if (Problem == null || mayHideReferences && !MayHideReferences) Problem = message;
            MayHideReferences |= mayHideReferences;
        }
    }
    public sealed class Resolution
    {
        public List<RangeRef> Ranges { get; } = new List<RangeRef>();
        public string? Problem { get; set; }
        public bool NeedsEvaluation { get; set; }
        public bool MayHideReferences { get; set; }
    }
    public static class DisplayValue
    {
        public static string Format(object? value)
        {
            if (value == null) return "";
            if (value is Array a) return "<array " + a.GetLength(0) + " × " + (a.Rank > 1 ? a.GetLength(1) : 1) + ">";
            if (value is bool b) return b ? "TRUE" : "FALSE";
            if (value is double d) return d.ToString("#,##0.##########", CultureInfo.CurrentCulture);
            if (ExcelValue.IsError(value)) return ExcelValue.ErrorText(value);
            return Convert.ToString(value, CultureInfo.CurrentCulture) ?? "";
        }
        public static string ExcelError(int code)
        {
            switch (code & 0xFFFF) { case 2000: return "#NULL!"; case 2007: return "#DIV/0!"; case 2015: return "#VALUE!"; case 2023: return "#REF!"; case 2029: return "#NAME?"; case 2036: return "#NUM!"; case 2042: return "#N/A"; case 2045: return "#SPILL!"; default: return "#ERROR!"; }
        }
    }
}
