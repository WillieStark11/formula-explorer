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
        private long _cacheRevision = -1;
        // Whitelist prevents arbitrary UDF/XLM/network/volatile execution during inspection.
        public EvaluationService(ExcelGateway excel, FormulaAdapter parser, MetadataResolver resolver) { _excel = excel; _parser = parser; _resolver = resolver; }
        public void SetResolver(MetadataResolver resolver) => _resolver = resolver;
        public EvaluationService CreateSession() => new EvaluationService(_excel, _parser, _resolver) { _cache = new Dictionary<string, Evaluated>(StringComparer.Ordinal) };
        public bool CanEvaluate(Expr expression) => !expression.Walk().Any(n => n.Kind == ExprKind.Unsupported || n.Kind == ExprKind.Function && (n.IsExternal || !FunctionCatalog.SafeToEvaluate.Contains(n.Name)));
        public Tuple<string, CellRef>? Definition(Expr expr, CellRef context) => _resolver.Definition(expr, context);
        public Evaluated Evaluate(Expr expr, CellRef context, bool values = true, int depth = 0)
        {
            if (_cache == null) return EvaluateCore(expr, context, values, depth);
            if (_cacheRevision != _excel.MutationRevision) { _cache.Clear(); _cacheRevision = _excel.MutationRevision; }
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
            catch (Exception e) when (e is COMException || e is InvalidOperationException || e is ArgumentException) { return new Evaluated { Problem = e.Message }; }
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
                var replacement = Qualified(r.Ranges[0]); text = text.Remove(n.Start - expr.Start, n.Length).Insert(n.Start - expr.Start, replacement);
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
            var result = new List<SemanticDetail>(); if (node.Kind != ExprKind.Function) return result;
            var args = node.Children;
            if (node.Name == "IF" && args.Count >= 2)
            {
                var v = Evaluate(args[0], context); if (v.Available && !(ExcelValue.IsError(v.Value))) try { var chosen = Convert.ToBoolean(v.Value, CultureInfo.InvariantCulture) ? 1 : 2; if (chosen < args.Count) result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = chosen, Ranges = References(args[chosen], context) }); } catch (FormatException) { }
            }
            else if (node.Name == "IFS")
            { for (var i = 0; i + 1 < args.Count; i += 2) { var v = Evaluate(args[i], context); if (!v.Available || ExcelValue.IsError(v.Value)) break; try { if (Convert.ToBoolean(v.Value, CultureInfo.InvariantCulture)) { result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = i + 1, Ranges = References(args[i + 1], context) }); break; } } catch (FormatException) { break; } } }
            else if (node.Name == "IFERROR" || node.Name == "IFNA")
            { if (args.Count >= 2) { var v = Evaluate(args[0], context); if (v.Available) { var error = ExcelValue.IsError(v.Value) && (node.Name == "IFERROR" || (ExcelValue.ErrorCode(v.Value) & 0xFFFF) == 2042); result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = error ? 1 : 0, Ranges = References(args[error ? 1 : 0], context) }); } } }
            else if (node.Name == "CHOOSE" && args.Count >= 2)
            { var v = Evaluate(args[0], context); if (v.Value is double d && d >= 1 && d < args.Count) { var i = (int)d; result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = i, Ranges = References(args[i], context) }); } }
            else if (node.Name == "SWITCH" && args.Count >= 3)
            { var v = Evaluate(args[0], context); if (v.Available) { var selected = -1; for (var i = 1; i + 1 < args.Count; i += 2) { var test = Evaluate(args[i], context); if (test.Available && (test.Value is string left && v.Value is string right ? StringComparer.OrdinalIgnoreCase.Equals(left, right) : Equals(test.Value, v.Value))) { selected = i + 1; break; } } if (selected < 0 && args.Count % 2 == 0) selected = args.Count - 1; if (selected >= 0) result.Add(new SemanticDetail { Label = "Выбранная ветвь", ActiveArgument = selected, Ranges = References(args[selected], context) }); } }
            if (new[] { "INDEX", "OFFSET", "INDIRECT", "XLOOKUP", "VLOOKUP", "HLOOKUP", "MATCH", "XMATCH" }.Contains(node.Name))
            { var target = LookupTarget(node, context); result.Add(new SemanticDetail { Label = "Фактически выбранные ячейки", Ranges = target.Ranges, Info = target.Problem ?? "" }); }
            if (new[] { "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MINIFS", "MAXIFS" }.Contains(node.Name)) result.AddRange(FilterDetails(node, context));
            return result;
        }
        public List<RangeRef> References(Expr expr, CellRef context) => expr.Walk().Where(MetadataResolver.IsReference).SelectMany(n => _resolver.Resolve(n, context).Ranges).Distinct().ToList();
        public async Task<TraceSelection> SelectionFor(Expr expr, CellRef context, int depth = 0)
        {
            if (depth > 64) return new TraceSelection { Problem = "Слишком глубокая цепочка выделения" };
            if (expr.Kind == ExprKind.Name)
            { var definition = Definition(expr, context); return definition == null ? new TraceSelection { Problem = "Имя недоступно" } : await SelectionFor(_parser.Parse(definition.Item1).Root, definition.Item2, depth + 1); }
            if (MetadataResolver.IsReference(expr) || expr.Name == "ImplicitIntersection")
            { var value = Evaluate(expr, context, false); return new TraceSelection { Ranges = value.Ranges, Problem = value.Problem }; }
            if (expr.Kind == ExprKind.Function)
            {
                if (expr.Name == "FILTER" || expr.Name == "SUMPRODUCT")
                { var filtered = ArraySelection(expr, context); if (filtered != null) return filtered; }
                if (new[] { "INDEX", "MATCH", "XMATCH", "VLOOKUP", "HLOOKUP", "XLOOKUP", "OFFSET", "INDIRECT" }.Contains(expr.Name))
                { var target = LookupTarget(expr, context); return new TraceSelection { Ranges = target.Ranges, Problem = target.Problem }; }
                if (new[] { "IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH" }.Contains(expr.Name))
                { var branch = Details(expr, context).FirstOrDefault(d => d.ActiveArgument >= 0); return branch == null ? new TraceSelection() : await SelectionFor(expr.Children[branch.ActiveArgument], context, depth + 1); }
                if (new[] { "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MINIFS", "MAXIFS" }.Contains(expr.Name))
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
            var masks=new List<Array>();var outputs=new List<RangeRef>();var factors=new List<Expr>();
            Expr Unwrap(Expr n){while((n.Kind==ExprKind.Nested || n.Kind==ExprKind.Unary) && n.Children.Count==1)n=n.Children[0];return n;}
            bool Comparison(Expr n)=>n.Kind==ExprKind.Binary && new[]{"Equal","NotEqual","LessThan","GreaterThan","LessOrEqualThan","GreaterOrEqualThan"}.Contains(n.Name);
            void Split(Expr n){var u=Unwrap(n);if(u.Kind==ExprKind.Binary && u.Name=="Multiplication"){foreach(var c in u.Children)Split(c);}else factors.Add(n);}
            if(expr.Name=="FILTER" && expr.Children.Count>=2)
            { var include=Evaluate(expr.Children[1],context);if(!(include.Value is Array mask))return null;masks.Add(mask);outputs.AddRange(Evaluate(expr.Children[0],context,false).Ranges); }
            else
            {
                foreach(var child in expr.Children)Split(child);
                foreach(var factor in factors)
                {if(Comparison(Unwrap(factor))){var value=Evaluate(factor,context);if(value.Value is Array mask)masks.Add(mask);else if(value.Value is bool flag && !flag || value.Value is double number && number==0)return new TraceSelection();}else outputs.AddRange(References(factor,context));}
                if(masks.Count==0)return null;
                if(outputs.Count==0)outputs.AddRange(factors.SelectMany(f=>References(f,context)));
            }
            var result=new TraceSelection();
            foreach(var range in outputs.Distinct())
            {
                if(range.Count>4096){result.Problem="Подсветка фильтра массива доступна для диапазонов до 4096 ячеек";continue;}
                var rows=range.R2-range.R1+1;var cols=range.C2-range.C1+1;var selected=new bool[(int)range.Count];
                for(var r=0;r<rows;r++)for(var c=0;c<cols;c++)
                {
                    var keep=true;
                    foreach(var mask in masks)
                    {
                        if(mask.Rank!=2 || mask.GetLength(0)!=rows && mask.GetLength(0)!=1 || mask.GetLength(1)!=cols && mask.GetLength(1)!=1){result.Problem="Размер фильтра массива не совпадает с диапазоном";keep=false;break;}
                        var value=mask.GetValue(mask.GetLowerBound(0)+(mask.GetLength(0)==1?0:r),mask.GetLowerBound(1)+(mask.GetLength(1)==1?0:c));
                        keep &= value is bool b?b:value is double d && d!=0;
                    }
                    selected[r*cols+c]=keep;
                }
                result.Ranges.AddRange(CompressMask(range,selected));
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
                if (node.Name == "MATCH" || node.Name == "XMATCH")
                { var match = Evaluate(node, context); var lookup = Evaluate(a[1], context, false); if (match.Value is double pos && lookup.Ranges.Count == 1) return Slice(lookup.Ranges[0], (int)pos, lookup.Ranges[0].R1 == lookup.Ranges[0].R2); return new Evaluated { Problem = match.Problem ?? "Совпадение не найдено" }; }
                if (node.Name == "XLOOKUP" && a.Count >= 3)
                {
                    var match = "XMATCH(" + a[0].Text + "," + a[1].Text + "," + (a.Count > 4 ? a[4].Text : "0") + "," + (a.Count > 5 ? a[5].Text : "1") + ")";
                    var index = Evaluate(_parser.Parse("=" + match).Root, context); var range = Evaluate(a[2], context, false);
                    var look = Evaluate(a[1], context, false);
                    if (index.Value is double d && range.Ranges.Count == 1 && look.Ranges.Count == 1) return Slice(range.Ranges[0], (int)d, look.Ranges[0].R1 == look.Ranges[0].R2);
                    return new Evaluated { Problem = index.Problem ?? "Совпадение не найдено" };
                }
                if ((node.Name == "VLOOKUP" || node.Name == "HLOOKUP") && a.Count >= 3)
                {
                    var table = Evaluate(a[1], context, false); var column = Evaluate(a[2], context); if (table.Ranges.Count != 1 || !(column.Value is double k)) return new Evaluated { Problem = "Диапазон поиска недоступен" };
                    var r = table.Ranges[0]; var horizontal = node.Name == "HLOOKUP";
                    var lookup = horizontal ? new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R1, r.C2) : new RangeRef(r.Book, r.Sheet, r.R1, r.C1, r.R2, r.C1);
                    var approximate = a.Count < 4 || Convert.ToBoolean(Evaluate(a[3], context).Value, CultureInfo.InvariantCulture);
                    var expression = "=MATCH(" + a[0].Text + "," + Qualified(lookup) + "," + (approximate ? "1" : "0") + ")";
                    var match = Evaluate(_parser.Parse(expression).Root, context); if (!(match.Value is double m)) return new Evaluated { Problem = "Совпадение не найдено" };
                    var cell = new RangeRef(r.Book, r.Sheet, r.R1 + (horizontal ? (int)k - 1 : (int)m - 1), r.C1 + (horizontal ? (int)m - 1 : (int)k - 1), r.R1 + (horizontal ? (int)k - 1 : (int)m - 1), r.C1 + (horizontal ? (int)m - 1 : (int)k - 1));
                    return new Evaluated { Ranges = new List<RangeRef> { cell } };
                }
            }
            catch (Exception e) when (e is ArgumentException || e is COMException || e is InvalidOperationException) { return new Evaluated { Problem = e.Message }; }
            return new Evaluated { Problem = "Не удалось разрешить результат поиска" };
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
            if (!count) { var r = Evaluate(single && a.Count >= 3 ? a[2] : single ? a[0] : a[0], context, false); if (r.Ranges.Count == 1) output = r.Ranges[0]; }
            if (filters.Any(f => f.Item1.R2 - f.Item1.R1 != baseRange.R2 - baseRange.R1 || f.Item1.C2 - f.Item1.C1 != baseRange.C2 - baseRange.C1))
            { yield return new SemanticDetail { Label = "Фильтры", Info = "Размеры диапазонов не совпадают" }; yield break; }
            if (single && !count)
            {
                var lastRow = output.R1 + baseRange.R2 - baseRange.R1; var lastColumn = output.C1 + baseRange.C2 - baseRange.C1;
                if (lastRow > 1048576 || lastColumn > 16384) { yield return new SemanticDetail { Label = "Фильтры", Info = "Диапазон результата выходит за границы листа" }; yield break; }
                output = new RangeRef(output.Book, output.Sheet, output.R1, output.C1, lastRow, lastColumn);
            }
            if (baseRange.Count > 4096)
            {
                for (var f = 0; f < filters.Count; f++) yield return new SemanticDetail { Label = "Filter " + (f + 1), Info = DisplayValue.Format(filters[f].Item2), PagedFilter = new FilterPageSource(_excel, new List<Tuple<RangeRef, object?>> { filters[f] }, filters[f].Item1) };
                if (output.R2 - output.R1 == baseRange.R2 - baseRange.R1 && output.C2 - output.C1 == baseRange.C2 - baseRange.C1)
                    yield return new SemanticDetail { Label = "Все условия: выбранные ячейки", Info = "Раскройте для поиска порциями", PagedFilter = new FilterPageSource(_excel, filters, output) };
                yield break;
            }
            var masks = new List<bool[]>();
            for (var f = 0; f < filters.Count; f++)
            {
                var filter = filters[f]; var values = _excel.Value(filter.Item1); var mask = new bool[(int)baseRange.Count]; var chosen = new List<RangeRef>();
                if (filter.Item1.R2 - filter.Item1.R1 != baseRange.R2 - baseRange.R1 || filter.Item1.C2 - filter.Item1.C1 != baseRange.C2 - baseRange.C1) { yield return new SemanticDetail { Label = "Фильтры", Info = "Размеры диапазонов не совпадают" }; yield break; }
                var width = baseRange.C2 - baseRange.C1 + 1;
                for (var j = 0; j < mask.Length; j++) mask[j] = CriteriaMatcher.Matches(ExcelGateway.At(values, j / width, j % width), filter.Item2);
                masks.Add(mask); chosen = CompressMask(filter.Item1, mask);
                yield return new SemanticDetail { Label = "Filter " + (f + 1), Info = DisplayValue.Format(filter.Item2), Ranges = chosen };
            }
            var combined = new bool[(int)baseRange.Count]; for (var i = 0; i < combined.Length; i++) combined[i] = masks.All(m => m[i]);
            if (output.Count == baseRange.Count) yield return new SemanticDetail { Label = "Все условия: выбранные ячейки", Ranges = CompressMask(output, combined) };
        }
        private static List<RangeRef> CompressMask(RangeRef range, bool[] mask)
        {
            var result = new List<RangeRef>(); var width = range.C2 - range.C1 + 1;
            for (var row = 0; row <= range.R2 - range.R1; row++) for (var col = 0; col < width; col++)
                { if (!mask[row * width + col]) continue; var start = col; while (col + 1 < width && mask[row * width + col + 1]) col++; result.Add(new RangeRef(range.Book, range.Sheet, range.R1 + row, range.C1 + start, range.R1 + row, range.C1 + col)); }
            return result;
        }
        public static string ArgumentName(string function, int index)
        {
            string[]? names = null;
            switch (function) { case "IF": names = new[] { "logical_test", "value_if_true", "value_if_false" }; break; case "YEAR": case "MONTH": case "DAY": names = new[] { "serial_number" }; break; case "IFERROR": case "IFNA": names = new[] { "value", "value_if_error" }; break; case "INDEX": names = new[] { "array", "row_num", "column_num", "area_num" }; break; case "MATCH": case "XMATCH": names = new[] { "lookup_value", "lookup_array", "match_mode", "search_mode" }; break; case "VLOOKUP": case "HLOOKUP": names = new[] { "lookup_value", "table_array", "index_num", "range_lookup" }; break; case "XLOOKUP": names = new[] { "lookup_value", "lookup_array", "return_array", "if_not_found", "match_mode", "search_mode" }; break; case "OFFSET": names = new[] { "reference", "rows", "cols", "height", "width" }; break; case "INDIRECT": names = new[] { "ref_text", "a1" }; break; }
            if (names != null && index < names.Length) return names[index];
            if (function == "SUMIFS" || function == "AVERAGEIFS" || function == "MINIFS" || function == "MAXIFS") return index == 0 ? "result_range" : index % 2 == 1 ? "criteria_range" + ((index + 1) / 2) : "criteria" + (index / 2);
            if (function == "COUNTIFS") return index % 2 == 0 ? "criteria_range" + (index / 2 + 1) : "criteria" + (index / 2 + 1);
            return "argument " + (index + 1);
        }
    }
}
