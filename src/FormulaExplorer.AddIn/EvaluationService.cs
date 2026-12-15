using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Reflection;
using System.Threading.Tasks;
using System.Windows.Threading;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    internal sealed class Evaluated
    {
        public object? Value;
        public string? Problem;
        public List<RangeRef> Ranges = new List<RangeRef>();
        public bool Available => Problem == null;
    }
    internal sealed class SemanticDetail
    {
        public string Label = "";
        public string Info = "";
        public List<RangeRef> Ranges = new List<RangeRef>();
        public int ActiveArgument = -1;
        public bool IsResult;
        public FilterPageSource? PagedFilter;
    }
    internal sealed class TraceSelection
    {
        public List<RangeRef> Ranges = new List<RangeRef>();
        public string? Problem;
    }
    internal sealed class EvaluationService
    {
        private readonly ExcelGateway _excel;
        private readonly FormulaAdapter _parser;
        private MetadataResolver _resolver;
        private Dictionary<string, Evaluated>? _cache;
        private readonly Dictionary<string, List<SemanticDetail>> _detailCache = new Dictionary<string, List<SemanticDetail>>(StringComparer.Ordinal);
        private long _cacheRevision = -1;
        private void EnsureCurrent()
        {
            if (_cacheRevision == _excel.MutationRevision) return;
            _cache?.Clear();
            _detailCache.Clear();
            _cacheRevision = _excel.MutationRevision;
        }
        // Whitelist prevents arbitrary UDF/XLM/network/volatile execution during inspection.
        public EvaluationService(ExcelGateway excel, FormulaAdapter parser, MetadataResolver resolver) { _excel = excel; _parser = parser; _resolver = resolver; }
        public void SetResolver(MetadataResolver resolver) { _resolver = resolver; _cacheRevision = -1; }
        public EvaluationService CreateSession() => new EvaluationService(_excel, _parser, _resolver) { _cache = new Dictionary<string, Evaluated>(StringComparer.Ordinal) };
        public bool CanEvaluate(Expr expression) => !expression.Walk().Any(n => n.Kind == ExprKind.Unsupported || n.Kind == ExprKind.Function && (n.IsExternal || !FunctionCatalog.SafeToEvaluate.Contains(n.Name)));
        public Tuple<string, CellRef>? Definition(Expr expr, CellRef context) => _resolver.Definition(expr, context);
        public Evaluated Evaluate(Expr expr, CellRef context, bool values = true, int depth = 0)
        {
            if (_cache == null) return EvaluateCore(expr, context, values, depth);
            EnsureCurrent();
            var key = context.Location + "\0" + values + "\0" + expr.Text;
            if (_cache.TryGetValue(key, out var cached)) return cached;
            var result = EvaluateCore(expr, context, values, depth);
            if (!(result.Value is Array array) || array.Length <= 4096)
            { if (_cache.Count >= 512) _cache.Clear(); _cache[key] = result; }
            return result;
        }
        private Evaluated EvaluateCore(Expr expr, CellRef context, bool values, int depth)
        {
            if (depth > 100) return new Evaluated { Problem = "Слишком глубокое выражение" };
            if (expr.Kind == ExprKind.Literal || expr.Kind == ExprKind.Blank || expr.Kind == ExprKind.Array) return new Evaluated { Value = expr.Literal };
            if (expr.Kind == ExprKind.Error) return new Evaluated { Value = expr.Literal };
            if (expr.Kind == ExprKind.Name)
            {
                var definition = _resolver.Definition(expr, context); if (definition == null) return new Evaluated { Problem = "Имя недоступно: " + expr.Name };
                var parsed = _parser.Parse(definition.Item1); return parsed.Complete ? Evaluate(parsed.Root, definition.Item2, values, depth + 1) : new Evaluated { Problem = parsed.Error };
            }
            if (MetadataResolver.IsReference(expr))
            {
                var r = _resolver.Resolve(expr, context); var result = new Evaluated { Ranges = r.Ranges, Problem = r.Problem };
                if (r.Ranges.Count == 1 && values)
                { if (r.Ranges[0].Count > 100000) result.Value = "<range " + r.Ranges[0].Count.ToString("N0") + ">"; else try { result.Value = _excel.Value(r.Ranges[0]); } catch (Exception e) when (e is COMException || e is InvalidOperationException) { result.Problem = e.Message; } }
                if (r.Ranges.Count > 1) result.Value = "<" + r.Ranges.Count + " ranges>";
                return result;
            }
            if (!CanEvaluate(expr)) return new Evaluated { Problem = "Частичный анализ: пользовательская, неподдерживаемая или volatile-функция" };
            try
            {
                if (expr.Kind == ExprKind.Nested) return Evaluate(expr.Children[0], context, values, depth + 1);
                if (expr.Kind == ExprKind.Binary && expr.Name == "Range" && expr.Children.Count == 2)
                    return EvaluateRange(expr, context, values, depth);
                if (expr.Kind == ExprKind.Unary && expr.Name == "ImplicitIntersection" && expr.Children.Count == 1)
                {
                    var result = Evaluate(expr.Children[0], context, true, depth + 1); if (result.Ranges.Count != 1) return result; var range = result.Ranges[0];
                    var row = range.R1 == range.R2 ? range.R1 : context.Row; var col = range.C1 == range.C2 ? range.C1 : context.Col;
                    if (row < range.R1 || row > range.R2 || col < range.C1 || col > range.C2) return new Evaluated { Value = new ErrorWrapper(unchecked((int)0x800A07DF)) };
                    var target = new RangeRef(range.Book, range.Sheet, row, col, row, col); return new Evaluated { Ranges = new List<RangeRef> { target }, Value = values ? _excel.Value(target) : null };
                }
                if (expr.Kind == ExprKind.Function && expr.Name == "INDIRECT")
                {
                    if (expr.Children.Count == 0) return new Evaluated { Problem = "Нет адреса INDIRECT" };
                    var address = Evaluate(expr.Children[0], context, true, depth + 1); if (!address.Available || !(address.Value is string reference)) return new Evaluated { Problem = address.Problem ?? "INDIRECT ожидает текстовый адрес" };
                    if (expr.Children.Count > 1) { var style = Evaluate(expr.Children[1], context, true, depth + 1); if (!style.Available) return style; if (!Convert.ToBoolean(style.Value, CultureInfo.InvariantCulture)) reference = _parser.FromR1C1(reference, context.Row, context.Col); }
                    var target = _parser.Parse(reference.StartsWith("=") ? reference : "=" + reference); if (!target.Complete || !MetadataResolver.IsReference(target.Root)) return new Evaluated { Problem = "INDIRECT не разрешён в ссылку" };
                    return Evaluate(target.Root, context, values, depth + 1);
                }
                var text = ContextualText(expr, context);
                if (text != null && text.Length <= 254)
                {
                    var sheet = _excel.Sheet(context.Book, context.Sheet); object? value = null;
                    try { value = sheet.Evaluate("=" + text); if (value is Excel.Range range) { try { return new Evaluated { Ranges = new List<RangeRef> { _excel.Ref(range) }, Value = values && Convert.ToDouble(range.CountLarge) <= 100000 ? range.Value2 : "<range>" }; } finally { Com.Release(range); } } return new Evaluated { Value = value }; }
                    finally { Com.Release(sheet); }
                }
                // Reduce long expressions bottom-up; never write helper cells to the workbook.
                if (expr.Kind == ExprKind.Function)
                {
                    if (expr.Name == "IF" && expr.Children.Count >= 2)
                    { var condition = Evaluate(expr.Children[0], context, true, depth + 1); if (!condition.Available || ExcelValue.IsError(condition.Value)) return condition; var branch = Convert.ToBoolean(condition.Value, CultureInfo.InvariantCulture) ? 1 : 2; return branch < expr.Children.Count ? Evaluate(expr.Children[branch], context, values, depth + 1) : new Evaluated { Value = false }; }
                    if ((expr.Name == "IFERROR" || expr.Name == "IFNA") && expr.Children.Count == 2)
                    { var first = Evaluate(expr.Children[0], context, true, depth + 1); if (!first.Available) return first; var error = ExcelValue.IsError(first.Value) && (expr.Name == "IFERROR" || (ExcelValue.ErrorCode(first.Value) & 0xFFFF) == 2042); return error ? Evaluate(expr.Children[1], context, values, depth + 1) : first; }
                    var native = InvokeWorksheetFunction(expr, context, depth); if (native.Available) return native;
                    var args = new List<string>(); foreach (var c in expr.Children)
                    { var v = Evaluate(c, context, true, depth + 1); if (!v.Available) return v; var literal = ToExcel(v); if (literal == null) return new Evaluated { Problem = "Промежуточный массив слишком велик для Evaluate" }; args.Add(literal); }
                    text = expr.Name + "(" + string.Join(",", args) + ")";
                }
                else if (expr.Kind == ExprKind.Binary || expr.Kind == ExprKind.Unary)
                {
                    text = expr.Text; foreach (var c in expr.Children.OrderByDescending(c => c.Start))
                    { var v = Evaluate(c, context, true, depth + 1); var literal = ToExcel(v); if (literal == null || !v.Available) return new Evaluated { Problem = v.Problem ?? "Недоступное промежуточное значение" }; text = text.Remove(c.Start - expr.Start, c.Length).Insert(c.Start - expr.Start, "(" + literal + ")"); }
                }
                if (text != null && text.Length <= 254) { var sheet = _excel.Sheet(context.Book, context.Sheet); try { return new Evaluated { Value = sheet.Evaluate("=" + text) }; } finally { Com.Release(sheet); } }
                return new Evaluated { Problem = "Выражение превышает предел Evaluate; промежуточное значение недоступно" };
            }
            catch (Exception e) when (e is COMException || e is InvalidOperationException || e is ArgumentException || e is InvalidCastException || e is FormatException || e is OverflowException) { return new Evaluated { Problem = e.Message }; }
        }
        private Evaluated InvokeWorksheetFunction(Expr expr, CellRef context, int depth)
        {
            var acquired = new List<object>(); object? function = null;
            try
            {
                var args = new object?[expr.Children.Count];
                for (var i = 0; i < args.Length; i++)
                {
                    var value = Evaluate(expr.Children[i], context, true, depth + 1); if (!value.Available) return value;
                    if (value.Ranges.Count == 1) { var range = _excel.Range(value.Ranges[0]); acquired.Add(range); args[i] = range; }
                    else if (value.Ranges.Count > 1) return new Evaluated { Problem = "Несмежные диапазоны не поддерживаются этим вызовом" };
                    else args[i] = value.Value ?? Type.Missing;
                }
                function = _excel.App.WorksheetFunction;
                if (args.Length > 30 && (expr.Name == "SUM" || expr.Name == "PRODUCT" || expr.Name == "COUNT" || expr.Name == "COUNTA"))
                {
                    double accumulator = expr.Name == "PRODUCT" ? 1 : 0;
                    for (var start = 0; start < args.Length; start += 30)
                    { var part = args.Skip(start).Take(30).ToArray(); var partial = typeof(Excel.WorksheetFunction).InvokeMember(expr.Name, BindingFlags.InvokeMethod | BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Instance | BindingFlags.OptionalParamBinding, null, function, part, CultureInfo.GetCultureInfo(1033)); var number = Convert.ToDouble(partial, CultureInfo.InvariantCulture); if (expr.Name == "PRODUCT") accumulator *= number; else accumulator += number; }
                    return new Evaluated { Value = accumulator };
                }
                var result = typeof(Excel.WorksheetFunction).InvokeMember(expr.Name.Replace('.', '_'), BindingFlags.InvokeMethod | BindingFlags.IgnoreCase | BindingFlags.Public | BindingFlags.Instance | BindingFlags.OptionalParamBinding, null, function, args, CultureInfo.GetCultureInfo(1033));
                return new Evaluated { Value = result };
            }
            catch (Exception ex) when (ex is COMException || ex is MissingMethodException || ex is TargetInvocationException || ex is ArgumentException)
            { Log.WriteThrottled("WorksheetFunction " + expr.Name, ex); return new Evaluated { Problem = "Не удалось вычислить функцию через WorksheetFunction: " + expr.Name }; }
            finally { foreach (var range in acquired) Com.Release(range); Com.Release(function); }
        }
        private string? ContextualText(Expr expr, CellRef context)
        {
            if (expr.Walk().Any(n => n.Kind == ExprKind.Name)) return null; // Never evaluate a hidden UDF through a defined name.
            var text = expr.Text;
            foreach (var n in expr.Walk().Where(n => n.Kind == ExprKind.Structured || n.Kind == ExprKind.Reference || n.Kind == ExprKind.Function && n.Children.Count == 0 && (n.Name == "ROW" || n.Name == "COLUMN")).OrderByDescending(n => n.Start))
            {
                if (n.Kind == ExprKind.Function) { text = text.Remove(n.Start - expr.Start, n.Length).Insert(n.Start - expr.Start, (n.Name == "ROW" ? context.Row : context.Col).ToString(CultureInfo.InvariantCulture)); continue; }
                var r = _resolver.Resolve(n, context); if (r.Problem != null || r.Ranges.Count != 1) return null;
                // Worksheet.Evaluate runs on the context sheet. Local qualifiers avoid
                // exceeding its character limit just by opening a long-named workbook.
                var target = r.Ranges[0];
                var replacement = !StringComparer.OrdinalIgnoreCase.Equals(target.Book, context.Book) ? Qualified(target)
                    : StringComparer.OrdinalIgnoreCase.Equals(target.Sheet, context.Sheet) ? target.Address
                    : "'" + target.Sheet.Replace("'", "''") + "'!" + target.Address;
                text = text.Remove(n.Start - expr.Start, n.Length).Insert(n.Start - expr.Start, replacement);
            }
            return text;
        }
        public static string Qualified(RangeRef r) => "'[" + System.IO.Path.GetFileName(r.Book).Replace("'", "''") + "]" + r.Sheet.Replace("'", "''") + "'!" + r.Address;
        private static string? ToExcel(Evaluated v)
        {
            if (v.Ranges.Count == 1) return Qualified(v.Ranges[0]); if (v.Ranges.Count > 1) return null;
            if (v.Value == null) return "0"; if (ExcelValue.IsError(v.Value)) return ExcelValue.ErrorText(v.Value); if (v.Value is bool b) return b ? "TRUE" : "FALSE";
            if (v.Value is double d) return d.ToString("R", CultureInfo.InvariantCulture);
            if (v.Value is string s) return "\"" + s.Replace("\"", "\"\"") + "\""; return null;
        }
        public List<SemanticDetail> Details(Expr node, CellRef context)
        {
            if (_cache == null || node.Kind != ExprKind.Function) return BuildDetails(node, context);
            EnsureCurrent();
            var key = context.Location + "\0" + node.Text;
            if (_detailCache.TryGetValue(key, out var cached)) return cached;
            var result = BuildDetails(node, context);
            if (result.Count > 0 && result.Sum(d => d.Ranges.Count) <= 4096)
            {
                if (_detailCache.Count >= 64) _detailCache.Clear();
                _detailCache[key] = result;
            }
            return result;
        }
        private List<SemanticDetail> BuildDetails(Expr node, CellRef context)
        {
            var result = new List<SemanticDetail>(); if (node.Kind != ExprKind.Function) return result;
            var args = node.Children;
            void Choose(int index)
            {
                if (index >= 0 && index < args.Count)
                    result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = index, Ranges = References(args[index], context) });
            }
            bool? Condition(int index)
            {
                var value = Evaluate(args[index], context);
                if (!value.Available || ExcelValue.IsError(value.Value) || value.Value is Array) return null;
                try { return Convert.ToBoolean(value.Value, CultureInfo.InvariantCulture); }
                catch (Exception ex) when (ex is FormatException || ex is InvalidCastException) { return null; }
            }
            if (node.Name == "IF" && args.Count >= 2)
            {
                var test = Condition(0);
                if (test.HasValue) Choose(test.Value ? 1 : 2);
            }
            else if (node.Name == "IFS")
            {
                for (int i = 0; i + 1 < args.Count; i += 2)
                {
                    var test = Condition(i);
                    if (test == null) break;
                    if (test.Value) { Choose(i + 1); break; }
                }
            }
            else if ((node.Name == "IFERROR" || node.Name == "IFNA") && args.Count >= 2)
            {
                var value = Evaluate(args[0], context);
                if (value.Available && !(value.Value is Array))
                {
                    var useFallback = ExcelValue.IsError(value.Value) &&
                        (node.Name == "IFERROR" || (ExcelValue.ErrorCode(value.Value) & 0xFFFF) == 2042);
                    Choose(useFallback ? 1 : 0);
                }
            }
            else if (node.Name == "CHOOSE" && args.Count >= 2)
            {
                var value = Evaluate(args[0], context);
                if (value.Available && value.Value is double d && d >= 1 && d < args.Count) Choose((int)d);
            }
            else if (node.Name == "SWITCH" && args.Count >= 3)
            {
                // A failed or unknown test is different from a non-matching test.
                // Do not suggest the default branch when the selector itself is an error.
                var value = Evaluate(args[0], context);
                if (!value.Available || ExcelValue.IsError(value.Value) || value.Value is Array) return result;
                for (var i = 1; i + 1 < args.Count; i += 2)
                {
                    var test = Evaluate(args[i], context);
                    if (!test.Available || ExcelValue.IsError(test.Value) || test.Value is Array) return result;
                    var match = test.Value is string left && value.Value is string right
                        ? StringComparer.OrdinalIgnoreCase.Equals(left, right) : Equals(test.Value, value.Value);
                    if (match) { Choose(i + 1); return result; }
                }
                if (args.Count % 2 == 0) Choose(args.Count - 1);
            }
            if (IsLookup(node.Name))
            {
                var target = LookupTarget(node, context);
                if (target.Ranges.Count > 0 || target.Problem != null)
                    result.Add(new SemanticDetail { Label = "Фактически выбранные ячейки", IsResult = true, Ranges = target.Ranges, Info = target.Problem ?? "" });
                // A position in a constant array is a value, with no worksheet target.
            }
            if (IsConditionalAggregate(node.Name)) result.AddRange(FilterDetails(node, context));
            return result;
        }
        public List<RangeRef> References(Expr expr, CellRef context) => expr.Walk().Where(MetadataResolver.IsReference).SelectMany(n => _resolver.Resolve(n, context).Ranges).Distinct().ToList();
        private static bool IsLookup(string name) =>
            name == "INDEX" || name == "OFFSET" || name == "INDIRECT" || name == "LOOKUP" ||
            name == "XLOOKUP" || name == "VLOOKUP" || name == "HLOOKUP" || name == "MATCH" || name == "XMATCH";
        private static bool IsConditionalAggregate(string name) =>
            name == "SUMIF" || name == "SUMIFS" || name == "COUNTIF" || name == "COUNTIFS" ||
            name == "AVERAGEIF" || name == "AVERAGEIFS" || name == "MINIFS" || name == "MAXIFS";

        // Opening a row may need its Location immediately. Do not start a page
        // read or walk the entire expression tree to populate that column.
        internal bool TryGetSelection(Expr expr, CellRef context, out TraceSelection selection)
        {
            selection = new TraceSelection();
            if (expr.Kind == ExprKind.Reference || expr.Kind == ExprKind.Structured ||
                expr.Kind == ExprKind.Binary && expr.Name == "Range" || expr.Kind == ExprKind.Unary && expr.Name == "ImplicitIntersection")
            {
                var target = Evaluate(expr, context, false);
                selection.Ranges = target.Ranges;
                selection.Problem = target.Problem;
                return true;
            }
            if (expr.Kind != ExprKind.Function) return false;
            if (IsLookup(expr.Name))
            {
                var detail = Details(expr, context).FirstOrDefault();
                if (detail != null)
                {
                    selection.Ranges = detail.Ranges;
                    if (detail.Info.Length > 0) selection.Problem = detail.Info;
                }
                return true;
            }
            if (!IsConditionalAggregate(expr.Name) || expr.Name == "MINIFS" || expr.Name == "MAXIFS") return false;
            var combined = Details(expr, context).FirstOrDefault(d => d.Label.StartsWith("Все условия", StringComparison.Ordinal));
            if (combined == null || combined.PagedFilter != null) return false;
            selection.Ranges = combined.Ranges;
            return true;
        }
        public async Task<TraceSelection> SelectionFor(Expr expr, CellRef context, int depth = 0)
        {
            if (depth > 64) return new TraceSelection { Problem = "Слишком глубокая цепочка выделения" };
            if (expr.Kind == ExprKind.Name)
            { var definition = Definition(expr, context); return definition == null ? new TraceSelection { Problem = "Имя недоступно" } : await SelectionFor(_parser.Parse(definition.Item1).Root, definition.Item2, depth + 1); }
            if (TryGetSelection(expr, context, out var direct)) return direct;
            if (expr.Kind == ExprKind.Function)
            {
                if (expr.Name == "FILTER" || expr.Name == "SUMPRODUCT")
                { var filtered = ArraySelection(expr, context); if (filtered != null) return filtered; }
                if (new[] { "IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH" }.Contains(expr.Name))
                { var branch = Details(expr, context).FirstOrDefault(d => d.ActiveArgument >= 0); return branch == null ? new TraceSelection() : await SelectionFor(expr.Children[branch.ActiveArgument], context, depth + 1); }
                if (IsConditionalAggregate(expr.Name))
                {
                    var combined = Details(expr, context).FirstOrDefault(d => d.Label.StartsWith("Все условия", StringComparison.Ordinal));
                    if (combined == null) return new TraceSelection { Problem = "Не удалось определить ячейки результата" };
                    var selection = new TraceSelection { Ranges = combined.Ranges };
                    if (combined.PagedFilter != null) { var page = await combined.PagedFilter.Read(0); selection.Ranges = page.Ranges; if (page.HasMore) selection.Problem = "Показана первая порция совпадений; продолжение — в ветви «Все условия»"; }
                    if (expr.Name == "MINIFS" || expr.Name == "MAXIFS") { var value = Evaluate(expr, context).Value; if (selection.Ranges.Any(r => r.Count > 4096)) selection.Problem = "Подсветка экстремума ограничена первой порцией диапазона"; selection.Ranges = MatchingValues(selection.Ranges, v => v is double number && Equals(number, value)); }
                    return selection;
                }
            }
            var result = new TraceSelection();
            foreach (var child in expr.Children) { var part = await SelectionFor(child, context, depth + 1); result.Ranges.AddRange(part.Ranges); result.Problem = result.Problem ?? part.Problem; }
            result.Ranges = result.Ranges.Distinct().ToList();
            if (expr.Kind == ExprKind.Function && (expr.Name == "MIN" || expr.Name == "MAX"))
            { var value = Evaluate(expr, context); if (result.Ranges.Any(r => r.Count > 4096)) result.Problem = "Подсветка экстремума ограничена первой порцией диапазона"; result.Ranges = MatchingValues(result.Ranges, v => v is double number && Equals(number, value.Value)); }
            if (expr.Kind == ExprKind.Function && new[] { "COUNT", "COUNTA", "COUNTBLANK" }.Contains(expr.Name))
            { if (result.Ranges.Any(r => r.Count > 4096)) result.Problem = "Подсветка ограничена первой порцией диапазона"; result.Ranges = MatchingValues(result.Ranges, v => expr.Name == "COUNT" ? v is double : expr.Name == "COUNTBLANK" ? v == null || v is string text && text.Length == 0 : v != null); }
            return result;
        }
        private TraceSelection? ArraySelection(Expr expr, CellRef context)
        {
            var masks = new List<Array>();
            var outputs = new List<RangeRef>();
            var factors = new List<Expr>();
            var maskSources = new List<RangeRef>();
            Expr Unwrap(Expr n)
            {
                while ((n.Kind == ExprKind.Nested || n.Kind == ExprKind.Unary && (n.Name == "Minus" || n.Name == "Plus"))
                    && n.Children.Count == 1) n = n.Children[0];
                return n;
            }
            bool IsMask(Expr n)
            {
                n = Unwrap(n);
                if (n.Kind != ExprKind.Binary) return false;
                if (n.Name == "Addition") return n.Children.All(IsMask);
                return n.Name == "Equal" || n.Name == "NotEqual" || n.Name == "LessThan" ||
                    n.Name == "GreaterThan" || n.Name == "LessOrEqualThan" || n.Name == "GreaterOrEqualThan";
            }
            void Split(Expr n)
            {
                var u = Unwrap(n);
                if (u.Kind == ExprKind.Binary && u.Name == "Multiplication")
                    foreach (var c in u.Children) Split(c);
                else factors.Add(n);
            }

            const string limit = "Подсветка фильтра массива доступна для диапазонов до 4096 ячеек";
            if (expr.Name == "FILTER" && expr.Children.Count >= 2)
            {
                var target = Evaluate(expr.Children[0], context, false);
                if (target.Ranges.Any(r => r.Count > 4096)) return new TraceSelection { Problem = limit };
                var include = Evaluate(expr.Children[1], context);
                if (!(include.Value is Array mask)) return null;
                masks.Add(mask);
                outputs.AddRange(target.Ranges);
            }
            else
            {
                foreach (var child in expr.Children) Split(child);
                if (!factors.Any(IsMask)) return null;
                foreach (var factor in factors)
                {
                    if (!IsMask(factor))
                    {
                        // A computed range contributes its actual span, not the
                        // original INDEX input and both of the boundary arguments.
                        if (TryGetSelection(Unwrap(factor), context, out var direct))
                        {
                            if (direct.Problem != null) return direct;
                            outputs.AddRange(direct.Ranges);
                        }
                        else outputs.AddRange(References(factor, context));
                        continue;
                    }
                    var sources = References(factor, context);
                    if (sources.Any(r => r.Count > 4096)) return new TraceSelection { Problem = limit };
                    var value = Evaluate(factor, context);
                    if (!value.Available || ExcelValue.IsError(value.Value))
                        return new TraceSelection { Problem = value.Problem ?? ExcelValue.ErrorText(value.Value) };
                    if (value.Value is Array mask)
                    {
                        masks.Add(mask);
                        // For a count such as SUMPRODUCT(--(A1:A5=D1)), D1 is
                        // a criterion, not a row in the output.
                        maskSources.AddRange(sources.Where(r => r.Count == mask.Length));
                    }
                    else if (value.Value is bool flag && !flag || value.Value is double number && number == 0)
                        return new TraceSelection();
                }
                if (masks.Count == 0) return null;
                if (outputs.Count == 0) outputs.AddRange(maskSources);
            }
            var result = new TraceSelection();
            foreach (var range in outputs.Distinct())
            {
                if (range.Count > 4096) { result.Problem = limit; continue; }
                var rows = range.R2 - range.R1 + 1; var cols = range.C2 - range.C1 + 1;
                // Worksheet.Evaluate can marshal a horizontal vector as a
                // one-dimensional SAFEARRAY, unlike Range.Value2. Keep the
                // COM lower bound and broadcast along the matching axis.
                var invalid = masks.FirstOrDefault(m => m.Rank == 1
                    ? m.Length != 1 && m.Length != cols && m.Length != rows
                    : m.Rank != 2 || m.GetLength(0) != rows && m.GetLength(0) != 1 ||
                      m.GetLength(1) != cols && m.GetLength(1) != 1);
                if (invalid != null)
                {
                    var size = string.Join("×", Enumerable.Range(0, invalid.Rank).Select(invalid.GetLength));
                    result.Problem = $"Размер фильтра массива ({size}) не совпадает с диапазоном ({rows}×{cols})";
                    continue;
                }
                var selected = new bool[(int)range.Count];
                for (var r = 0; r < rows; r++)
                for (var c = 0; c < cols; c++)
                {
                    var keep = true;
                    foreach (var mask in masks)
                    {
                        var value = mask.Rank == 1
                            ? mask.GetValue(mask.GetLowerBound(0) + (mask.Length == 1 ? 0 : mask.Length == cols ? c : r))
                            : mask.GetValue(mask.GetLowerBound(0) + (mask.GetLength(0) == 1 ? 0 : r),
                                mask.GetLowerBound(1) + (mask.GetLength(1) == 1 ? 0 : c));
                        if (ExcelValue.IsError(value)) return new TraceSelection { Problem = ExcelValue.ErrorText(value) };
                        keep &= value is bool b ? b : value is double d && d != 0;
                    }
                    selected[r * cols + c] = keep;
                }
                result.Ranges.AddRange(CompressMask(range, selected));
            }
            return result;
        }
        private List<RangeRef> MatchingValues(IEnumerable<RangeRef> ranges, Func<object?, bool> match)
        {
            var result = new List<RangeRef>();
            foreach (var source in ranges)
            {
                var widthLimit = Math.Min(4096, source.C2 - source.C1 + 1); var rowsLimit = Math.Max(1, 4096 / widthLimit);
                var range = source.Count <= 4096 ? source : new RangeRef(source.Book, source.Sheet, source.R1, source.C1, Math.Min(source.R2, source.R1 + rowsLimit - 1), source.C1 + widthLimit - 1);
                var values = _excel.Value(range); var mask = new bool[(int)range.Count]; var width = range.C2 - range.C1 + 1;
                for (var i = 0; i < mask.Length; i++) mask[i] = match(ExcelGateway.At(values, i / width, i % width));
                result.AddRange(CompressMask(range, mask));
            }
            return result;
        }
        private Evaluated LookupTarget(Expr node, CellRef context)
        {
            if (node.Name == "OFFSET" || node.Name == "INDIRECT" || node.Name == "INDEX") return Evaluate(node, context, false);
            var a = node.Children;
            try
            {
                if ((node.Name == "MATCH" || node.Name == "XMATCH") && a.Count >= 2)
                {
                    var match = Evaluate(node, context);
                    if (!(match.Value is double pos)) return MatchFailure(match);
                    var lookup = Evaluate(a[1], context, false);
                    if (lookup.Ranges.Count == 1) return Slice(lookup.Ranges[0], (int)pos, lookup.Ranges[0].R1 == lookup.Ranges[0].R2);
                    return new Evaluated { Value = pos, Problem = lookup.Problem };
                }
                if (node.Name == "LOOKUP" && (a.Count == 2 || a.Count == 3)) return VectorLookup(a, context);
                if (node.Name == "XLOOKUP" && a.Count >= 3)
                {
                    var match = "XMATCH(" + a[0].Text + "," + a[1].Text + "," + (a.Count > 4 ? a[4].Text : "0") + "," + (a.Count > 5 ? a[5].Text : "1") + ")";
                    var index = Evaluate(_parser.Parse("=" + match).Root, context);
                    if (!(index.Value is double d))
                    {
                        if (a.Count > 3 && a[3].Kind != ExprKind.Blank && (ExcelValue.ErrorCode(index.Value) & 0xFFFF) == 2042)
                            return Evaluate(a[3], context, false);
                        return MatchFailure(index);
                    }
                    var range = Evaluate(a[2], context, false);
                    var look = Evaluate(a[1], context, false);
                    if (range.Ranges.Count == 1 && look.Ranges.Count == 1)
                    {
                        var input = look.Ranges[0]; var output = range.Ranges[0];
                        var horizontal = input.R1 == input.R2;
                        if (horizontal ? input.C2 - input.C1 != output.C2 - output.C1 : input.R2 - input.R1 != output.R2 - output.R1)
                            return new Evaluated { Problem = "#VALUE! Размеры диапазонов не совпадают" };
                        return Slice(output, (int)d, horizontal);
                    }
                    return new Evaluated { Problem = range.Problem ?? look.Problem };
                }
                if ((node.Name == "VLOOKUP" || node.Name == "HLOOKUP") && a.Count >= 3)
                {
                    var table = Evaluate(a[1], context, false);
                    var column = Evaluate(a[2], context);
                    if (table.Ranges.Count != 1 || !(column.Value is double k)) return new Evaluated { Problem = "Диапазон поиска или индекс недоступен" };
                    var r = table.Ranges[0]; var horizontal = node.Name == "HLOOKUP";
                    var item = Math.Truncate(k);
                    if (item < 1) return new Evaluated { Problem = "#VALUE! Индекс должен быть положительным" };
                    if (item > (horizontal ? r.R2 - r.R1 + 1 : r.C2 - r.C1 + 1))
                        return new Evaluated { Problem = "#REF! Индекс за границами таблицы" };
                    var lookup = horizontal ? new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R1, r.C2) : new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R2, r.C1);
                    var approximate = true;
                    if (a.Count >= 4)
                    {
                        var mode = Evaluate(a[3], context);
                        if (!mode.Available || ExcelValue.IsError(mode.Value)) return MatchFailure(mode);
                        approximate = Convert.ToBoolean(mode.Value, CultureInfo.InvariantCulture);
                    }
                    var expression = "=MATCH(" + a[0].Text + "," + Qualified(lookup) + "," + (approximate ? "1" : "0") + ")";
                    var match = Evaluate(_parser.Parse(expression).Root, context);
                    if (!(match.Value is double m)) return MatchFailure(match);
                    var row = r.R1 + (int)(horizontal ? item : m) - 1;
                    var col = r.C1 + (int)(horizontal ? m : item) - 1;
                    return new Evaluated { Ranges = new List<RangeRef> { new RangeRef(r.Book, r.Sheet, row, col, row, col) } };
                }
            }
            catch (Exception e) when (e is ArgumentException || e is COMException || e is InvalidOperationException || e is FormatException || e is InvalidCastException || e is OverflowException)
            { return new Evaluated { Problem = e.Message }; }
            return new Evaluated { Problem = "Не удалось разрешить результат поиска" };
        }

        private static Evaluated MatchFailure(Evaluated match)
        {
            var problem = match.Problem;
            if (problem == null && ExcelValue.IsError(match.Value)) problem = ExcelValue.ErrorText(match.Value);
            return new Evaluated { Problem = problem ?? "Не удалось определить позицию" };
        }

        private Evaluated VectorLookup(List<Expr> args, CellRef context)
        {
            // Let Excel resolve the position, including approximate matches, duplicate
            // values and errors in LOOKUP(2,1/(test),result). Matching the final value
            // in the result vector instead would choose the wrong cell on ties.
            var source = Evaluate(args[args.Count - 1], context, false);
            if (source.Ranges.Count != 1) return new Evaluated { Problem = source.Problem };
            var output = source.Ranges[0];
            var horizontal = output.C2 - output.C1 > output.R2 - output.R1;
            var input = args[1].Text;
            if (args.Count == 2)
            {
                // In array form Excel searches the first row/column and returns
                // the corresponding position on the last row/column.
                var r = output;
                input = Qualified(horizontal ? new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R1, r.C2)
                    : new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R2, r.C1));
                output = horizontal ? new RangeRef(r.Book, r.Sheet, r.R2, r.C1, r.R2, r.C2)
                    : new RangeRef(r.Book, r.Sheet, r.R1, r.C2, r.R2, r.C2);
            }
            else if (output.R1 != output.R2 && output.C1 != output.C2)
                return new Evaluated { Problem = "LOOKUP ожидает строку или столбец результата" };
            var positions = horizontal ? "COLUMN(A1:" + CellRef.ColumnName((int)output.Count) + "1)" :
                "ROW(A1:A" + output.Count.ToString(CultureInfo.InvariantCulture) + ")";
            var formula = _parser.Parse("=LOOKUP(" + args[0].Text + "," + input + "," + positions + ")");
            if (!formula.Complete) return new Evaluated { Problem = formula.Error };
            var index = Evaluate(formula.Root, context);
            if (!(index.Value is double position)) return MatchFailure(index);
            return Slice(output, (int)position, horizontal);
        }

        private Evaluated EvaluateRange(Expr expr, CellRef context, bool values, int depth)
        {
            // Dynamic endpoints such as INDEX(...):BN282 form one rectangle.
            // Do not enumerate the original INDEX array or just the endpoints.
            var first = Evaluate(expr.Children[0], context, false, depth + 1);
            var last = Evaluate(expr.Children[1], context, false, depth + 1);
            foreach (var endpoint in new[] { first, last })
            {
                if (!endpoint.Available || ExcelValue.IsError(endpoint.Value)) return endpoint;
                if (endpoint.Ranges.Count != 1) return new Evaluated { Problem = "Не удалось определить границы диапазона" };
            }
            var left = first.Ranges[0]; var right = last.Ranges[0];
            if (!left.SameSheet(right.Book, right.Sheet)) return new Evaluated { Value = ExcelValue.Error("#REF!") };
            var span = new RangeRef(left.Book, left.Sheet, Math.Min(left.R1, right.R1), Math.Min(left.C1, right.C1),
                Math.Max(left.R2, right.R2), Math.Max(left.C2, right.C2));
            var result = new Evaluated { Ranges = new List<RangeRef> { span } };
            if (values) result.Value = span.Count <= 100000 ? _excel.Value(span) : "<range " + span.Count.ToString("N0") + ">";
            return result;
        }
        private static Evaluated Slice(RangeRef r, int position, bool horizontal)
        { if (position < 1 || position > (horizontal ? r.C2 - r.C1 + 1 : r.R2 - r.R1 + 1)) return new Evaluated { Problem = "Индекс вне диапазона" }; return new Evaluated { Ranges = new List<RangeRef> { horizontal ? new RangeRef(r.Book, r.Sheet, r.R1, r.C1 + position - 1, r.R2, r.C1 + position - 1) : new RangeRef(r.Book, r.Sheet, r.R1 + position - 1, r.C1, r.R1 + position - 1, r.C2) } }; }
        private IEnumerable<SemanticDetail> FilterDetails(Expr node, CellRef context)
        {
            var a = node.Children; var count = node.Name.StartsWith("COUNT", StringComparison.Ordinal); var single = node.Name == "SUMIF" || node.Name == "COUNTIF" || node.Name == "AVERAGEIF";
            var start = count || single ? 0 : 1; var filters = new List<Tuple<RangeRef, object?>>();
            for (var i = start; i + 1 < a.Count; i += 2)
            {
                if (single && i > 0) break;
                var r = Evaluate(a[i], context, false); var criterion = Evaluate(a[i + 1], context);
                if (r.Ranges.Count != 1 || !criterion.Available) { yield return new SemanticDetail { Label = "Фильтры", Info = "Не удалось разрешить диапазон или критерий" }; yield break; }
                filters.Add(Tuple.Create(r.Ranges[0], criterion.Value));
            }
            if (filters.Count == 0) yield break;
            var baseRange = filters[0].Item1;
            RangeRef output = baseRange;
            if (!count)
            {
                var r = Evaluate(single && a.Count >= 3 ? a[2] : a[0], context, false);
                if (r.Ranges.Count != 1) { yield return new SemanticDetail { Label = "Фильтры", Info = "Не удалось разрешить диапазон результата" }; yield break; }
                output = r.Ranges[0];
            }
            if (filters.Any(f => f.Item1.R2 - f.Item1.R1 != baseRange.R2 - baseRange.R1 || f.Item1.C2 - f.Item1.C1 != baseRange.C2 - baseRange.C1))
            { yield return new SemanticDetail { Label = "Фильтры", Info = "Размеры диапазонов не совпадают" }; yield break; }
            if (single && !count)
            {
                var lastRow = output.R1 + baseRange.R2 - baseRange.R1; var lastColumn = output.C1 + baseRange.C2 - baseRange.C1;
                if (lastRow > 1048576 || lastColumn > 16384) { yield return new SemanticDetail { Label = "Фильтры", Info = "Диапазон результата выходит за границы листа" }; yield break; }
                output = new RangeRef(output.Book, output.Sheet, output.R1, output.C1, lastRow, lastColumn);
            }
            if (output.R2 - output.R1 != baseRange.R2 - baseRange.R1 || output.C2 - output.C1 != baseRange.C2 - baseRange.C1)
            { yield return new SemanticDetail { Label = "Фильтры", Info = "Размеры диапазонов не совпадают" }; yield break; }
            var numericOnly = node.Name == "AVERAGEIF" || node.Name == "AVERAGEIFS" || node.Name == "SUMIF" || node.Name == "SUMIFS";
            if (baseRange.Count > 4096)
            {
                for (var f = 0; f < filters.Count; f++) yield return new SemanticDetail { Label = "Filter " + (f + 1), Info = DisplayValue.Format(filters[f].Item2), PagedFilter = new FilterPageSource(_excel, new List<Tuple<RangeRef, object?>> { filters[f] }, filters[f].Item1) };
                yield return new SemanticDetail { Label = "Все условия: выбранные ячейки", IsResult = true, Info = "Раскройте для поиска порциями", PagedFilter = new FilterPageSource(_excel, filters, output, numericOnly) };
                yield break;
            }
            var masks = new List<bool[]>();
            object? outputValues = null;
            for (var f = 0; f < filters.Count; f++)
            {
                var filter = filters[f]; var values = _excel.Value(filter.Item1); var mask = new bool[(int)baseRange.Count]; var chosen = new List<RangeRef>();
                if (numericOnly && filter.Item1.Equals(output)) outputValues = values;
                var width = baseRange.C2 - baseRange.C1 + 1;
                for (var j = 0; j < mask.Length; j++) mask[j] = CriteriaMatcher.Matches(ExcelGateway.At(values, j / width, j % width), filter.Item2);
                masks.Add(mask); chosen = CompressMask(filter.Item1, mask);
                yield return new SemanticDetail { Label = "Filter " + (f + 1), Info = DisplayValue.Format(filter.Item2), Ranges = chosen };
            }
            var combined = new bool[(int)baseRange.Count]; for (var i = 0; i < combined.Length; i++) combined[i] = masks.All(m => m[i]);
            if (numericOnly && Array.IndexOf(combined, true) >= 0)
                FilterPageSource.ApplyNumericFilter(combined, outputValues ?? _excel.Value(output), output.C2 - output.C1 + 1);
            yield return new SemanticDetail { Label = "Все условия: выбранные ячейки", IsResult = true, Ranges = CompressMask(output, combined) };
        }
        private static List<RangeRef> CompressMask(RangeRef range, bool[] mask)
        {
            var result = new List<RangeRef>(); var width = range.C2 - range.C1 + 1;
            if (width == 1)
            {
                for (int i = 0; i < mask.Length; i++)
                {
                    if (!mask[i]) continue;
                    int first = i;
                    while (i + 1 < mask.Length && mask[i + 1]) i++;
                    result.Add(new RangeRef(range.Book, range.Sheet, range.R1 + first, range.C1, range.R1 + i, range.C1));
                }
                return result;
            }
            for (var row = 0; row <= range.R2 - range.R1; row++) for (var col = 0; col < width; col++)
                { if (!mask[row * width + col]) continue; var start = col; while (col + 1 < width && mask[row * width + col + 1]) col++; result.Add(new RangeRef(range.Book, range.Sheet, range.R1 + row, range.C1 + start, range.R1 + row, range.C1 + col)); }
            return result;
        }
        public static string ArgumentName(string function, int index)
        {
            string[]? names = null;
            switch (function)
            {
                case "LOOKUP": names = new[] { "lookup_value", "lookup_vector", "result_vector" }; break;
                case "NPV": return index == 0 ? "rate" : "value" + index;
                case "XNPV": names = new[] { "rate", "values", "dates" }; break;
                case "IRR": names = new[] { "values", "guess" }; break;
                case "XIRR": names = new[] { "values", "dates", "guess" }; break;
                case "MIRR": names = new[] { "values", "finance_rate", "reinvest_rate" }; break;
                case "IF": names = new[] { "logical_test", "value_if_true", "value_if_false" }; break;
                case "YEAR": case "MONTH": case "DAY": names = new[] { "serial_number" }; break;
                case "IFERROR": case "IFNA": names = new[] { "value", "value_if_error" }; break;
                case "INDEX": names = new[] { "array", "row_num", "column_num", "area_num" }; break;
                case "MATCH": names = new[] { "lookup_value", "lookup_array", "match_type" }; break;
                case "XMATCH": names = new[] { "lookup_value", "lookup_array", "match_mode", "search_mode" }; break;
                case "VLOOKUP": case "HLOOKUP": names = new[] { "lookup_value", "table_array", "index_num", "range_lookup" }; break;
                case "XLOOKUP": names = new[] { "lookup_value", "lookup_array", "return_array", "if_not_found", "match_mode", "search_mode" }; break;
                case "OFFSET": names = new[] { "reference", "rows", "cols", "height", "width" }; break;
                case "INDIRECT": names = new[] { "ref_text", "a1" }; break;
            }
            if (names != null && index < names.Length) return names[index];
            if (function == "SUMIFS" || function == "AVERAGEIFS" || function == "MINIFS" || function == "MAXIFS") return index == 0 ? "result_range" : index % 2 == 1 ? "criteria_range" + ((index + 1) / 2) : "criteria" + (index / 2);
            if (function == "COUNTIFS") return index % 2 == 0 ? "criteria_range" + (index / 2 + 1) : "criteria" + (index / 2 + 1);
            return "argument " + (index + 1);
        }
    }
}
