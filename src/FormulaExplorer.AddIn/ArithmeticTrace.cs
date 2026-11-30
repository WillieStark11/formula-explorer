using System;
using System.Collections.Generic;
using System.Linq;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    internal static class ArithmeticTrace
    {
        internal static Expr Unwrap(Expr expr)
        {
            while (expr.Kind == ExprKind.Nested && expr.Children.Count == 1) expr = expr.Children[0];
            return expr;
        }

        private static bool IsSum(Expr expr) => expr.Kind == ExprKind.Binary && expr.Name == "Addition";

        internal static List<RangeRef>? Group(Expr expr, CellRef context, EvaluationService evaluation)
        {
            if (!IsSum(expr)) return null;
            var ranges = new List<RangeRef>();
            bool Collect(Expr term, bool allowRange)
            {
                term = Unwrap(term);
                if (IsSum(term)) return term.Children.All(child => Collect(child, false));
                if (term.Kind == ExprKind.Function && term.Name == "SUM" && !term.IsExternal && term.Children.Count > 0)
                    return term.Children.All(child => Collect(child, true));
                if (term.Kind != ExprKind.Reference) return false;
                var targets = evaluation.References(term, context);
                if (targets.Count != 1 || !allowRange && targets[0].Count != 1) return false;
                var target = targets[0];
                if (ranges.Count > 0 && !ranges[0].SameSheet(target.Book, target.Sheet)) return false;
                ranges.Add(target);
                return true;
            }
            if (!Collect(expr, false) || ranges.Count == 0) return null;
            // Merge only where the union is a rectangle. Never enumerate cells in a SUM range.
            return Merge(Merge(ranges.Distinct(), true), false).OrderBy(r => r.R1).ThenBy(r => r.C1).ToList();
        }

        private static IEnumerable<RangeRef> Merge(IEnumerable<RangeRef> ranges, bool horizontal)
        {
            var bands = ranges.GroupBy(r => horizontal ? (r.R1, r.R2) : (r.C1, r.C2));
            foreach (var band in bands)
            {
                RangeRef? run = null;
                foreach (var r in band.OrderBy(r => horizontal ? r.C1 : r.R1))
                {
                    if (run != null && (horizontal ? r.C1 <= run.C2 + 1 : r.R1 <= run.R2 + 1))
                        run = new RangeRef(r.Book, r.Sheet, run.R1, run.C1, Math.Max(run.R2, r.R2), Math.Max(run.C2, r.C2));
                    else
                    {
                        if (run != null) yield return run;
                        run = r;
                    }
                }
                if (run != null) yield return run;
            }
        }

        internal static IEnumerable<Expr> Operands(Expr expr, string formula, bool flattenSum)
        {
            foreach (var child in expr.Children)
            {
                var operand = Unwrap(child);
                if (flattenSum && IsSum(operand))
                {
                    foreach (var term in Operands(operand, formula, true)) yield return term;
                }
                else if (expr.Name == "Subtraction" && child == expr.Children[1])
                {
                    var leftEnd = expr.Children[0].Start + expr.Children[0].Length;
                    int sign = formula.IndexOf('-', leftEnd, child.Start - leftEnd);
                    if (sign < 0) { yield return operand; continue; }
                    var length = child.Start + child.Length - sign;
                    yield return new Expr { Kind = ExprKind.Unary, Name = "Minus", Start = sign, Length = length,
                        Text = formula.Substring(sign, length), Children = new List<Expr> { child } };
                }
                else yield return operand;
            }
        }
    }
}
