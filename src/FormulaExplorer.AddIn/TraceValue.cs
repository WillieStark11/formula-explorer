using System;
using System.Globalization;
using System.Text;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    // Presentation only. Criteria, diagnostics and comparisons use the original values.
    internal static class TraceValue
    {
        private static readonly CultureInfo Russian = CultureInfo.GetCultureInfo("ru-RU");

        internal static string Format(object? value)
        {
            if (value is double number) return Number(number, false);
            if (value is string text && text.Length == 0) return "\"\"";
            return value is Array ? "<array>" : DisplayValue.Format(value);
        }

        internal static string Format(CellSnapshot snapshot)
        {
            if (!(snapshot.Value is double value)) return snapshot.Text;
            var format = snapshot.NumberFormat;
            if (format == "General" || format.Length == 0) return Number(value, false);
            var symbols = Section(format, value);
            if (symbols.IndexOfAny(new[] { 'd', 'm', 'y', 'h', 's' }) >= 0)
                return snapshot.Text;
            var percent = symbols.Contains("%");
            if (percent) value *= 100;
            // Each trailing comma scales the displayed value by another thousand.
            var last = symbols.LastIndexOfAny(new[] { '0', '#', '?' });
            for (var i = last + 1; last >= 0 && i < symbols.Length && symbols[i] == ','; i++) value /= 1000;
            return Number(value, percent);
        }

        private static string Number(double value, bool percent)
        {
            var digits = Math.Abs(value).ToString("N2", Russian).Replace('\u00a0', ' ').Replace('\u202f', ' ');
            var amount = digits + (percent ? "%" : "");
            return value < 0 && digits != "0,00" ? "(" + amount + ")" : amount;
        }

        private static string Section(string format, double value)
        {
            var result = new StringBuilder();
            var section = 0;
            var target = value < 0 ? 1 : value == 0 ? 2 : 0;
            var quoted = false;
            string? positive = null;
            for (var i = 0; i < format.Length; i++)
            {
                var ch = char.ToLowerInvariant(format[i]);
                if (ch == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (ch == '\\' || ch == '_' || ch == '*') { i++; continue; }
                if (ch == '[')
                {
                    var end = format.IndexOf(']', i + 1);
                    if (end < 0) break;
                    var code = format.Substring(i + 1, end - i - 1).ToLowerInvariant();
                    if (code == "h" || code == "hh" || code == "m" || code == "mm" || code == "s" || code == "ss") result.Append(code);
                    i = end;
                }
                else if (ch == ';')
                {
                    if (target == section) break;
                    if (section == 0) positive = result.ToString();
                    section++;
                    result.Clear();
                }
                else result.Append(ch);
            }
            return section < target && positive != null ? positive : result.ToString();
        }
    }
}
