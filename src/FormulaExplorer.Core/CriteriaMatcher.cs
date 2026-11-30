using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace FormulaExplorer.Core
{
    public static class CriteriaMatcher
    {
        public static bool Matches(object? value, object? criterion)
        {
            if (criterion == null) criterion = 0d;
            var text = ExcelValue.IsError(criterion) ? ExcelValue.ErrorText(criterion) : Convert.ToString(criterion, CultureInfo.InvariantCulture) ?? ""; var op = "="; var explicitOperator = false;
            foreach (var candidate in new[] { "<=", ">=", "<>", "=", "<", ">" }) if (text.StartsWith(candidate, StringComparison.Ordinal)) { op = candidate; text = text.Substring(candidate.Length); explicitOperator = true; break; }
            if (text.Length == 0 && explicitOperator && (op == "=" || op == "<>")) return op == "=" ? value == null : value != null;
            int comparison;
            if (TryNumber(text, out var number))
            {
                if (ExcelValue.IsError(value)) return op == "<>";
                if (value is double || value is int || value is decimal) comparison = Convert.ToDouble(value, CultureInfo.InvariantCulture).CompareTo(number);
                else if (op == "=" && value is string numericText && TryNumber(numericText, out var numericValue)) comparison = numericValue.CompareTo(number);
                else return op == "<>";
            }
            else
            {
                var actual = ExcelValue.IsError(value) ? ExcelValue.ErrorText(value) : Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
                if ((op == "=" || op == "<>") && (text.IndexOf('*') >= 0 || text.IndexOf('?') >= 0 || text.IndexOf('~') >= 0))
                { if (!(value is string)) return op == "<>"; var pattern = new StringBuilder("^"); for (var i = 0; i < text.Length; i++) { if (text[i] == '~' && i + 1 < text.Length) pattern.Append(Regex.Escape(text[++i].ToString())); else if (text[i] == '*') pattern.Append(".*"); else if (text[i] == '?') pattern.Append('.'); else pattern.Append(Regex.Escape(text[i].ToString())); } pattern.Append('$'); var match = Regex.IsMatch(actual, pattern.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(50)); return op == "=" ? match : !match; }
                comparison = StringComparer.OrdinalIgnoreCase.Compare(actual, text);
            }
            switch (op) { case "<": return comparison < 0; case ">": return comparison > 0; case "<=": return comparison <= 0; case ">=": return comparison >= 0; case "<>": return comparison != 0; default: return comparison == 0; }
        }
        private static bool TryNumber(string text, out double value) => Double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value) || Double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out value);
    }
}
