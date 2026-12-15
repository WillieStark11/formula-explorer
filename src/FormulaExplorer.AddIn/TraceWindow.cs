using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Threading.Tasks;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using FormulaExplorer.Core;

namespace FormulaExplorer.AddIn
{
    internal sealed class TraceRow : INotifyPropertyChanged
    {
        public string Element { get; set; } = "";
        public string Info { get; set; } = "";
        public string Value { get; set; } = "";
        public string Location { get; set; } = "";
        public string? Problem { get; set; }
        public int Depth { get; set; }
        public Thickness Indent => new Thickness(Depth * TreeGuides.Step, 0, 0, 0);
        public bool IsLastSibling;
        public bool InactiveBranch;
        private bool _chosen;
        public bool IsActive { get => _chosen && !InactiveBranch; set => _chosen = value; }
        public FontWeight Weight => IsActive ? FontWeights.Bold : FontWeights.Normal;
        public TraceRow? Parent;
        public CellRef? Context;
        public Expr? Expr;
        public string Formula = "";
        public List<RangeRef> Ranges = new List<RangeRef>();
        public Func<Task<List<TraceRow>>>? Loader;
        public List<TraceRow>? Children;
        public bool Expanded;
        public bool Loading;
        public bool CanNavigate;
        public bool IsDependentQuery;
        public int IndexVersion = -1;
        public Func<Task<TraceSelection>>? SelectionLoader;
        public string Tooltip => Problem ?? (Ranges.Count == 1 ? Ranges[0].Location : Element);
        public string Chevron => Loading ? "…" : Loader == null ? "" : Expanded ? "−" : "+";
        public event PropertyChangedEventHandler? PropertyChanged;
        public void Notify([CallerMemberName] string? name = null) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
    internal sealed class TraceBuilder : IDisposable
    {
        private readonly ExcelGateway _excel;
        private readonly FormulaAdapter _parser;
        private readonly EvaluationService _eval;
        private readonly IndexCoordinator _index;
        private CellRef? _root;
        private bool _multi;
        private long _snapshotRevision;
        private string Count(int count) => count.ToString("N0") + (_multi ? "" : " диап.");
        internal bool Detailed { get; set; }
        internal bool GroupBySheet { get; set; }
        private readonly Dictionary<CellRef, CellSnapshot> _snapshots = new Dictionary<CellRef, CellSnapshot>();
        private readonly CancellationTokenSource _lifetime = new CancellationTokenSource();
        public void Dispose() { _lifetime.Cancel(); _snapshots.Clear(); }
        public TraceBuilder(ExcelGateway excel, FormulaAdapter parser, EvaluationService eval, IndexCoordinator index) { _excel = excel; _parser = parser; _eval = eval; _index = index; }
        internal void Refresh()
        {
            _snapshots.Clear();
            var metadata = _excel.Metadata();
            _index.UseMetadata(metadata);
            _eval.SetResolver(new MetadataResolver(metadata, _parser));
        }
        public TraceRow Selection(ViewOrigin origin, bool dependents)
        {
            _multi = origin.Ranges.Count > 1 || origin.Ranges[0].Count > 1;
            if (!_multi) return Cell(origin.Cell, dependents);
            _root = origin.Cell;
            var row = new TraceRow
            {
                Element = string.Join(", ", origin.Ranges.Select(r => r.Address)), Ranges = origin.Ranges,
                CanNavigate = true, IsDependentQuery = dependents
            };
            var path = new HashSet<CellRef>();
            if (dependents) row.Loader = () => CompactDependents(row, path);
            else row.Loader = async () =>
            {
                var query = new RangePrecedents(_excel, _eval, _index.Resolver);
                var groups = await query.Read(row.Ranges, _lifetime.Token);
                return GroupRows(row, groups, path, query.WarningCount, query.Warnings);
            };
            return row;
        }

        private async Task<List<TraceRow>> CompactDependents(TraceRow row, HashSet<CellRef> path)
        {
            var token = _lifetime.Token;
            while (true)
            {
                var page = await _index.FindDependents(row.Ranges, 0, int.MaxValue, token);
                var groups = await Task.Run(() => DependentRanges.Group(page.Cells, token, page.Templates), token);
                if (!_index.IsSearchCurrent(page.Version)) continue;
                row.IndexVersion = page.Version;
                return GroupRows(row, groups, path, page.WarningCount, page.Warnings);
            }
        }

        private List<TraceRow> GroupRows(TraceRow row, List<RangeRef> groups, HashSet<CellRef> path,
            long warningCount, IReadOnlyList<string> warnings)
        {
            row.Info = Count(groups.Count);
            row.Notify(nameof(row.Info));
            var rows = GroupBySheet && groups.Count > 0 ? SheetRows(groups, path) : CompactPage(groups, 0);
            if (warningCount > 0) rows.Add(Warning(warningCount, warnings));
            else if (groups.Count == 0) rows.Add(new TraceRow { Element = row.IsDependentQuery ? "Зависимых ячеек нет" : "Исходных ячеек нет" });
            return rows;
        }

        private static TraceRow Warning(long count, IReadOnlyList<string> warnings)
        {
            var message = string.Join(Environment.NewLine, warnings);
            if (count > warnings.Count) message += Environment.NewLine + "Ещё ограничений — " + (count - warnings.Count);
            return new TraceRow { Element = "Поиск выполнен частично", Info = count.ToString("N0"), Problem = message,
                Loader = warnings.Count == 0 ? null : () => Task.FromResult(warnings.Select(text => new TraceRow { Element = text, Problem = text }).ToList()) };
        }

        public TraceRow Cell(CellRef cell, bool dependents, HashSet<CellRef>? ancestors = null)
        {
            if (ancestors == null) { _root = cell; _snapshots.Clear(); }
            ancestors = ancestors ?? new HashSet<CellRef>(); var snapshot = Read(cell);
            var row = new TraceRow { Element = cell.Address, Value = TraceValue.Format(snapshot), Location = Location(cell.AsRange()), Context = cell, Formula = snapshot.Formula, Ranges = new List<RangeRef> { cell.AsRange() }, CanNavigate = true };
            if (ancestors.Contains(cell)) { row.Info = "Циклическая ссылка"; return row; }
            var path = new HashSet<CellRef>(ancestors) { cell };
            row.IsDependentQuery = dependents;
            if (dependents && (!Detailed || GroupBySheet && cell.Equals(_root)))
            {
                row.Loader = () => CompactDependents(row, path);
                return row;
            }
            if (dependents) row.Loader = async () =>
            {
                var rows = await Dependents(cell.AsRange(), path, 0);
                row.IndexVersion = _index.Version;
                // The root of Dependents is a list of users of this cell, not its own precedents.
                if (!cell.Equals(_root) && snapshot.Formula.StartsWith("=", StringComparison.Ordinal))
                    rows.Add(new TraceRow { Element = "Разбор формулы " + cell.Address, Formula = snapshot.Formula,
                        Loader = () => Task.FromResult(new List<TraceRow> { Expression(_parser.Parse(snapshot.Formula).Root, cell, snapshot.Formula, path) }) });
                return rows;
            };
            else if (snapshot.Formula.StartsWith("=", StringComparison.Ordinal)) row.Loader = () =>
            {
                var expr = _parser.Parse(snapshot.Formula).Root;
                if (!Detailed)
                {
                    expr = ArithmeticTrace.Unwrap(expr);
                    if (expr.Kind == ExprKind.Binary && expr.Name != "Range")
                    {
                        var group = ArithmeticTrace.Group(expr, cell, _eval);
                        if (group == null) return Task.FromResult(Operands(expr, cell, snapshot.Formula, path, false));
                        return Task.FromResult(new List<TraceRow> { Expression(expr, cell, snapshot.Formula, path, known: snapshot, group: group) });
                    }
                }
                return Task.FromResult(new List<TraceRow> { Expression(expr, cell, snapshot.Formula, path, known: snapshot) });
            };
            return row;
        }
        private List<TraceRow> SheetRows(List<RangeRef> groups, HashSet<CellRef> path)
        {
            var result = new List<TraceRow>();
            for (int first = 0; first < groups.Count;)
            {
                var range = groups[first];
                int end = first + 1;
                while (end < groups.Count && range.SameSheet(groups[end].Book, groups[end].Sheet)) end++;
                var members = groups.GetRange(first, end - first);
                var local = StringComparer.OrdinalIgnoreCase.Equals(range.Book, _root?.Book);
                var name = local ? range.Sheet : "[" + System.IO.Path.GetFileName(range.Book) + "]" + range.Sheet;
                result.Add(new TraceRow { Element = name, Info = Count(members.Count),
                    Loader = () => Task.FromResult(CompactPage(members, 0, Detailed ? path : null)) });
                first = end;
            }
            return result;
        }
        private List<TraceRow> CompactPage(List<RangeRef> groups, int offset, HashSet<CellRef>? detailPath = null)
        {
            var rows = new List<TraceRow>();
            foreach (var range in groups.Skip(offset).Take(200))
            {
                var address = Location(range);
                var row = new TraceRow { Element = address, Location = address, Ranges = new List<RangeRef> { range }, CanNavigate = true };
                if (_multi) { rows.Add(row); continue; }
                if (detailPath != null && range.Count == 1) { rows.Add(Cell(range.First, true, detailPath)); continue; }
                if (range.Count > 1)
                {
                    row.Value = range.Count.ToString("N0") + " яч.";
                    if (detailPath != null) row.Loader = () => RangeChildren(new List<RangeRef> { range }, detailPath, dependentCells: true);
                }
                else try { var snapshot = Read(range.First); row.Value = TraceValue.Format(snapshot); row.Formula = snapshot.Formula; }
                    catch (Exception ex) { row.Problem = ex.Message; }
                rows.Add(row);
            }
            if (offset + 200 < groups.Count)
                rows.Add(new TraceRow { Element = "Следующие 200 диапазонов…", Loader = () => Task.FromResult(CompactPage(groups, offset + 200, detailPath)) });
            return rows;
        }
        private async Task<List<TraceRow>> Dependents(RangeRef reference, HashSet<CellRef> path, int offset)
        {
            while (true)
            {
            var page = await _index.FindDependents(reference, offset, 201, _lifetime.Token);
            _snapshots.Clear();
            var cells = page.Cells; var result = new List<TraceRow>();
            for (var i = 0; i < Math.Min(200, cells.Count); i++)
            { _lifetime.Token.ThrowIfCancellationRequested(); try { result.Add(Cell(cells[i], true, path)); } catch (Exception ex) { result.Add(new TraceRow { Element = cells[i].Location, Info = "Недоступно", Problem = ex.Message }); } if (i % 8 == 7) await Dispatcher.Yield(DispatcherPriority.Background); }
            if (!_index.IsSearchCurrent(page.Version)) continue;
            if (cells.Count > 200) result.Add(new TraceRow { Element = "Следующие 200…", Loader = () => Dependents(reference, path, offset + 200) });
            if (!page.Complete) result.Add(Warning(page.WarningCount, page.Warnings));
            else if (result.Count == 0) result.Add(new TraceRow { Element = "Зависимых ячеек нет" }); return result;
            }
        }
        private List<TraceRow> Operands(Expr expr, CellRef context, string formula, HashSet<CellRef> path, bool flattenSum)
        {
            return ArithmeticTrace.Operands(expr, formula, flattenSum).Select(arg => Expression(arg, context, formula, path)).ToList();
        }
        public TraceRow Expression(Expr expr, CellRef context, string formula, HashSet<CellRef> path, string info = "", CellSnapshot? known = null, List<RangeRef>? group = null)
        {
            if (!Detailed) expr = ArithmeticTrace.Unwrap(expr);
            var reference = MetadataResolver.IsReference(expr) || expr.Kind == ExprKind.Function && new[] { "INDEX", "OFFSET", "INDIRECT" }.Contains(expr.Name);
            // Preserve Excel’s original result for the root. Resolve locations separately.
            // A binary minus projected onto a compound right operand must negate its whole value.
            // In Excel, parsing -B4^2 in isolation would square the negated base.
            var valueExpr = expr;
            if (!Detailed && expr.Kind == ExprKind.Unary && expr.Name == "Minus" && expr.Children[0].Kind == ExprKind.Binary)
                valueExpr = _parser.Parse("=-(" + expr.Children[0].Text + ")").Root;
            var v = known != null && !reference ? new Evaluated { Value = known.Value } : _eval.Evaluate(valueExpr, context);
            var row = new TraceRow { Element = expr.Kind == ExprKind.Function ? expr.Name : expr.Text, Info = info, Value = v.Available ? TraceValue.Format(v.Value) : "<недоступно>", Problem = v.Problem, Context = context, Formula = formula, Expr = expr, Ranges = reference ? v.Ranges : new List<RangeRef>(), CanNavigate = reference };
            row.SelectionLoader = () => _eval.SelectionFor(expr, context);
            if (valueExpr != expr) row.Element = valueExpr.Text;
            if (known != null) row.Value = TraceValue.Format(known);
            if(known != null && !reference && !_eval.CanEvaluate(expr)) row.Problem="Значение взято из Excel; промежуточное вычисление этого выражения не поддерживается";
            // Populate addresses while expanding a parent. Do not recalculate
            // large conditional aggregates just to display the initial tree.
            if ((known == null || expr.Name == "Range" || expr.Name == "MATCH" || expr.Name == "XMATCH" || expr.Name.EndsWith("LOOKUP", StringComparison.Ordinal))
                && _eval.TryGetSelection(expr, context, out var direct))
            {
                row.Ranges = direct.Ranges;
                row.CanNavigate = row.Ranges.Count > 0;
                row.Problem ??= direct.Problem;
                row.SelectionLoader = null;
            }
            row.Location = Locations(row.Ranges);
            var returnsCell = reference || expr.Name == "LOOKUP" || expr.Name == "VLOOKUP" || expr.Name == "HLOOKUP" || expr.Name == "XLOOKUP";
            if (known == null && returnsCell && row.Ranges.Count == 1 && row.Ranges[0].Count == 1)
            {
                try
                {
                    var linked = Read(row.Ranges[0].First);
                    if (linked.Value != null && Equals(linked.Value, v.Value)) row.Value = TraceValue.Format(linked);
                }
                catch (Exception ex) { row.Problem ??= ex.Message; }
            }
            if (expr.Kind == ExprKind.Unsupported) { row.Info = "Частичный анализ: синтаксис не поддержан"; return row; }
            if (!Detailed)
            {
                group = group ?? ArithmeticTrace.Group(expr, context, _eval);
                bool signedReference = expr.Kind == ExprKind.Unary && (expr.Name == "Minus" || expr.Name == "Percent")
                    && expr.Children.Count == 1 && ArithmeticTrace.Unwrap(expr.Children[0]).Kind == ExprKind.Reference;
                var ranges = signedReference ? _eval.References(expr.Children[0], context) : group;
                if (ranges != null && ranges.Count > 0)
                {
                    row.Ranges = ranges;
                    row.Location = string.Join(";", ranges.Select(Location));
                    row.CanNavigate = true;
                    row.SelectionLoader = null;
                    if (signedReference && expr.Name == "Minus") return row;
                }
                if (expr.Kind == ExprKind.Binary)
                {
                    row.Loader = () => Task.FromResult(Operands(expr, context, formula, path, group != null));
                    return row;
                }
            }
            if (MetadataResolver.IsReference(expr))
            {
                if (!Detailed) return row;
                if (expr.Kind == ExprKind.Name && v.Available)
                { var definition = _eval.Definition(expr, context); if (definition != null) row.Loader = () => Task.FromResult(new List<TraceRow> { Expression(_parser.Parse(definition.Item1).Root, definition.Item2, definition.Item1, path, "Определение имени") }); }
                else if (v.Ranges.Count == 1 && v.Ranges[0].Count == 1)
                {
                    var target = v.Ranges[0].First;
                    if (path.Contains(target)) row.Info = (info + " · Циклическая ссылка").Trim(' ', '·');
                    else { var linked = Read(target); if (linked.Formula.StartsWith("=", StringComparison.Ordinal)) row.Loader = () => Task.FromResult(new List<TraceRow> { Expression(_parser.Parse(linked.Formula).Root, target, linked.Formula, new HashSet<CellRef>(path) { target }) }); }
                }
                else if (v.Ranges.Count > 0) row.Loader = () => RangeChildren(v.Ranges, path);
                if (v.Problem != null) row.Info = (info + " · " + v.Problem).Trim(' ', '·');
            }
            else if (expr.Children.Count > 0)
            {
                row.Loader = async () =>
                {
                    var children = new List<TraceRow>(); var details = _eval.Details(expr, context);
                    var filters = details.Where(d => d.Label.StartsWith("Filter ", StringComparison.Ordinal)).ToList();
                    if (filters.Count > 0)
                    {
                        var single = expr.Name == "SUMIF" || expr.Name == "COUNTIF" || expr.Name == "AVERAGEIF";
                        var count = expr.Name.StartsWith("COUNT", StringComparison.Ordinal); var first = count || single ? 0 : 1;
                        if (!count) { var output = single && expr.Children.Count > 2 ? 2 : 0; children.Add(Expression(expr.Children[output], context, formula, path, expr.Name.StartsWith("AVERAGE", StringComparison.Ordinal) ? "average_range" : "sum_range")); }
                        for (var f = 0; f < filters.Count; f++)
                        {
                            var detail = filters[f]; var arg = first + f * 2;
                            var filterRow = DetailRow(detail, context, formula, expr, path); filterRow.Value = "<filter>"; filterRow.Info = "";
                            filterRow.Loader = () => Task.FromResult(new List<TraceRow> {
                                Expression(expr.Children[arg], context, formula, path, "criteria_range" + (arg / 2 + 1)),
                                Expression(expr.Children[arg + 1], context, formula, path, "criteria" + (arg / 2 + 1)),
                                new TraceRow { Element = "Совпавшие ячейки", Value = detail.PagedFilter == null ? detail.Ranges.Sum(r=>r.Count).ToString("N0") : "<filter>", Ranges = detail.Ranges, CanNavigate = true,
                                    Loader = detail.PagedFilter != null ? (Func<Task<List<TraceRow>>>)(()=>FilterChildren(detail.PagedFilter,path,0)) : ()=>RangeChildren(detail.Ranges,path) }
                            });
                            children.Add(filterRow);
                        }
                        foreach (var detail in details.Where(d => d.Label.StartsWith("Все условия", StringComparison.Ordinal))) children.Add(DetailRow(detail, context, formula, expr, path));
                        return children;
                    }
                    var active = details.FirstOrDefault(d => d.ActiveArgument >= 0)?.ActiveArgument ?? -1;
                    for (var i = 0; i < expr.Children.Count; i++)
                    {
                        _lifetime.Token.ThrowIfCancellationRequested();
                        var child = Expression(expr.Children[i], context, formula, path,
                            expr.Kind == ExprKind.Function ? EvaluationService.ArgumentName(expr.Name, i) : "");
                        child.IsActive = active == i;
                        // The selected branch returns the displayed result of the
                        // enclosing cell (e.g. a LOOKUP of a date or an XIRR rate).
                        if (child.IsActive && child.Problem == null && child.Value != "<array>" &&
                            row.Value != "<недоступно>" && row.Value != "<array>") child.Value = row.Value;
                        child.InactiveBranch = expr.Kind == ExprKind.Function && IsUnused(expr, i, active);
                        children.Add(child);
                        if (i % 8 == 7) await Dispatcher.Yield(DispatcherPriority.Background);
                    }
                    foreach (var detail in details.Where(d => d.ActiveArgument < 0))
                    { children.Add(DetailRow(detail, context, formula, expr, path)); }
                    return children;
                };
            }
            return row;
        }
        // A nested choice cannot contribute if its enclosing branch was skipped.
        // Conditions evaluated before the winning branch still contribute.
        private static bool IsUnused(Expr expr, int index, int active)
        {
            if (index == active) return false;
            switch (expr.Name)
            {
                case "IF": case "CHOOSE": return index > 0;
                case "IFERROR": case "IFNA": return true;
                case "IFS": return index % 2 == 1 || active >= 0 && index > active;
                case "SWITCH": return index > 0 && (index % 2 == 0 || index == expr.Children.Count - 1 || active >= 0 && index > active);
                default: return false;
            }
        }

        internal string Locations(List<RangeRef> ranges) =>
            string.Join(", ", ranges.Take(3).Select(Location)) + (ranges.Count > 3 ? ", …" : "");

        private TraceRow DetailRow(SemanticDetail detail, CellRef context, string formula, Expr expr, HashSet<CellRef> path)
        {
            var row = new TraceRow { Element = detail.Label, Info = detail.Info, Value = detail.PagedFilter != null ? "<filter>" : detail.Ranges.Count == 1 && detail.Ranges[0].Count == 1 ? "1 ячейка" : detail.Ranges.Sum(r => r.Count).ToString("N0") + " яч.", Ranges = detail.Ranges, CanNavigate = true, Context = context, Formula = formula, Expr = expr, Location = Locations(detail.Ranges),
                IsActive = detail.IsResult && detail.Ranges.Count > 0 };
            if (detail.PagedFilter != null) { row.Loader = () => FilterChildren(detail.PagedFilter, path, 0); row.SelectionLoader = async () => { var page=await detail.PagedFilter.Read(0);return new TraceSelection { Ranges=page.Ranges,Problem=page.HasMore?"Подсвечена первая порция совпадений; раскройте фильтр для продолжения":null }; }; } else if (detail.Ranges.Count > 0) row.Loader = () => RangeChildren(detail.Ranges, path); return row;
        }
        private CellSnapshot Read(CellRef cell)
        {
            if (_snapshotRevision != _excel.MutationRevision) { _snapshots.Clear(); _snapshotRevision = _excel.MutationRevision; }
            if (!_snapshots.TryGetValue(cell, out var snapshot)) { snapshot = _excel.Read(cell); if (_snapshots.Count >= 512) _snapshots.Clear(); _snapshots[cell] = snapshot; } return snapshot; }
        internal string Location(RangeRef range) => _root != null && StringComparer.OrdinalIgnoreCase.Equals(range.Book, _root.Book) ? StringComparer.OrdinalIgnoreCase.Equals(range.Sheet, _root.Sheet) ? range.Address : "'" + range.Sheet.Replace("'", "''") + "'!" + range.Address : range.Location;
        private async Task<List<TraceRow>> FilterChildren(FilterPageSource source, HashSet<CellRef> path, long offset)
        {
            var page = await source.Read(offset); var rows = new List<TraceRow>();
            foreach (var range in page.Ranges) rows.Add(new TraceRow { Element = range.Address, Location = Location(range), Ranges = new List<RangeRef> { range }, CanNavigate = true, Loader = () => RangeChildren(new List<RangeRef> { range }, path) });
            if (page.HasMore) rows.Add(new TraceRow { Element = "Продолжить поиск…", Info = "Проверено " + page.NextOffset.ToString("N0") + " ячеек", Loader = () => FilterChildren(source, path, page.NextOffset) });
            else if (rows.Count == 0) rows.Add(new TraceRow { Element = "Совпадений в оставшейся части нет" }); return rows;
        }
        private async Task<List<TraceRow>> RangeChildren(List<RangeRef> ranges, HashSet<CellRef> path, int offset = 0, bool dependentCells = false)
        {
            var rows = new List<TraceRow>();
            if (ranges.Count == 0) { rows.Add(new TraceRow { Element = "Совпадений нет" }); return rows; }
            if (ranges.Count > 1)
            {
                foreach (var range in ranges.Skip(offset).Take(200)) rows.Add(new TraceRow { Element = range.Address, Location = Location(range), Ranges = new List<RangeRef> { range }, CanNavigate = true, Loader = () => RangeChildren(new List<RangeRef> { range }, path) });
                if (ranges.Count > offset + 200) rows.Add(new TraceRow { Element = "Следующие диапазоны…", Loader = () => RangeChildren(ranges, path, offset + 200) }); return rows;
            }
            var r = ranges[0]; var width = r.C2 - r.C1 + 1;
            for (var i = (long)offset; i < Math.Min(r.Count, (long)offset + 200); i++)
            { var cell = new CellRef(r.Book, r.Sheet, r.R1 + (int)(i / width), r.C1 + (int)(i % width)); try { rows.Add(Cell(cell, dependentCells, path)); } catch (Exception e) { rows.Add(new TraceRow { Element = cell.Address, Location = cell.Location, Info = e.Message }); } if (i % 8 == 0) await Dispatcher.Yield(DispatcherPriority.Background); }
            if (r.Count > offset + 200) rows.Add(new TraceRow { Element = "Следующие 200 ячеек…", Loader = () => RangeChildren(ranges, path, offset + 200, dependentCells) }); return rows;
        }
    }
    internal sealed class TraceWindow : Window
    {
        internal static void WarmUi()
        {
            // Only empty controls. No workbook/clipboard reads, no visible window,
            // focus changes or trace session; load WPF resources once at add-in startup.
            var grid=new DataGrid { AutoGenerateColumns=false,CanUserAddRows=false };
            foreach(var name in new[]{"Element","Info","Value","Location"})grid.Columns.Add(new DataGridTextColumn { Header=name });
            var panel=new DockPanel();panel.Children.Add(new Button { Content="OK",Template=ExpanderTemplate() });panel.Children.Add(new TextBlock());panel.Children.Add(grid);
            var window=new Window { Width=620,Height=280,ShowInTaskbar=false,Content=panel };
            try { new WindowInteropHelper(window).EnsureHandle();window.Measure(new Size(620,280));window.Arrange(new Rect(0,0,620,280)); }
            finally { window.Close(); }
        }
        private readonly ExcelGateway _excel;
        private readonly OverlayService _overlay;
        private readonly TraceBuilder _builder;
        private readonly IndexCoordinator _index;
        private readonly UserSettings _settings;
        private readonly Action _saveSettings;
        private readonly bool _dependents;
        private readonly ViewOrigin _origin;
        internal TraceVisibility VisibilityPreview { get; }
        internal void ReportStatus(string message) { _status.Text = message; }
        private readonly ObservableCollection<TraceRow> _rows = new ObservableCollection<TraceRow>();
        private readonly DataGrid _grid = new DataGrid();
        private readonly TextBlock _formula = new TextBlock();
        private readonly TextBlock _status = new TextBlock();
        private readonly DispatcherTimer _navigationTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(30) };
        private TraceRow? _pendingRow;
        private IReadOnlyList<RangeRef> _lastNavigation;
        private readonly bool _multi;
        private bool _onOtherSheet;
        private long _editRevision;
        private readonly DispatcherTimer _refreshTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(180) };
        private bool _sizing;
        private IntPtr _hwnd;
        private bool _keepSelection = true, _closed, _selecting;
        private int _navigationVersion;
        private bool _finishing;
        private bool _readyAtShow;
        private Task _navigationTask = Task.CompletedTask;
        internal bool NeedsIndex => _dependents;
        internal string SourceBook => _origin.Cell.Book;
        internal string DiagnosticState => ActualWidth.ToString("F0", System.Globalization.CultureInfo.InvariantCulture) + "x" + ActualHeight.ToString("F0", System.Globalization.CultureInfo.InvariantCulture) + "|" + string.Join(";", _rows.Select(r => r.Depth + ":" + r.Element + ":" + r.Value + ":" + r.Location));
        internal string DiagnosticDetails => string.Join("|", _grid.Columns.Select(c => c.Header)) + "\n" +
            string.Join("\n", _rows.Select(r => $"{r.Depth}|{r.Element}|{r.Info}|{r.Value}|{r.Location}|{r.IsActive}"));
        internal void ResizeForDiagnostics(double width, double height) { Width = Math.Max(MinWidth, Math.Min(1600, width)); Height = Math.Max(MinHeight, Math.Min(1100, height)); UpdateLayout(); }
        public TraceWindow(ExcelGateway excel, OverlayService overlay, TraceBuilder builder, IndexCoordinator index, UserSettings settings, Action saveSettings, bool dependents)
        {
            _excel = excel; _overlay = overlay; _builder = builder; _index = index; _settings = settings; _saveSettings = saveSettings; _dependents = dependents; _origin = excel.CaptureView(); _lastNavigation = _origin.Ranges;
            _multi = _origin.Ranges.Count > 1 || _origin.Ranges[0].Count > 1;
            _editRevision = _excel.EditRevision;
            VisibilityPreview = new TraceVisibility(excel);
            Title = "Formula Explorer — " + (dependents ? "Dependents" : "Precedents") + " — " + (_multi ? _origin.Ranges[0].Location + string.Concat(_origin.Ranges.Skip(1).Select(r => ", " + r.Address)) : _origin.Cell.Location);
            Width = Math.Max(380, settings.WindowWidth); Height = Math.Max(180, settings.WindowHeight); MinWidth = 380; MinHeight = 180; ResizeMode = ResizeMode.CanResizeWithGrip; SizeToContent = SizeToContent.Manual; FontFamily = new FontFamily("Segoe UI"); FontSize = 12; ShowInTaskbar = true; Background = Brushes.White; UseLayoutRounding = true;
            new WindowInteropHelper(this).Owner = new IntPtr(_origin.WindowHwnd);
            WindowStartupLocation = WindowStartupLocation.Manual;
            SourceInitialized += (s, e) => PlaceWindow(settings);
            var layout = new DockPanel { Margin = new Thickness(6) }; Content = layout;
            var bottom = new DockPanel { Margin = new Thickness(0, 5, 0, 0) }; DockPanel.SetDock(bottom, Dock.Bottom); layout.Children.Add(bottom);
            var resize = new Thumb { Width = 17, Height = 20, Cursor = Cursors.SizeNWSE, ToolTip = "Изменить размер окна", VerticalAlignment = VerticalAlignment.Bottom };
            var gripTemplate = new ControlTemplate(typeof(Thumb)); var grip = new FrameworkElementFactory(typeof(TextBlock)); grip.SetValue(TextBlock.TextProperty, "◢"); grip.SetValue(TextBlock.BackgroundProperty, Brushes.Transparent); grip.SetValue(TextBlock.ForegroundProperty, Brushes.Gray); grip.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Stretch); gripTemplate.VisualTree = grip; resize.Template = gripTemplate;
            resize.DragStarted += (s, e) => _sizing = true; resize.DragCompleted += (s, e) => _sizing = false;
            resize.DragDelta += (s, e) => { Width = Math.Max(MinWidth, Width + e.HorizontalChange); Height = Math.Max(MinHeight, Height + e.VerticalChange); }; DockPanel.SetDock(resize, Dock.Right); bottom.Children.Add(resize);
            var ok = new Button { Content = "OK", MinWidth = 70, Padding = new Thickness(8, 1, 8, 1), Margin = new Thickness(6, 0, 0, 0) }; ok.Click += (s, e) => Finish(true); DockPanel.SetDock(ok, Dock.Right); bottom.Children.Add(ok);
            var more = new Button { Content = "Ещё ▾", Padding = new Thickness(8, 1, 8, 1) }; var menu = new ContextMenu(); more.ContextMenu = menu;
            var refresh = new MenuItem { Header = "Обновить дерево" }; refresh.Click += async (s, e) => await LoadRoot(); menu.Items.Add(refresh);
            var detail = new MenuItem { Header = "Подробное дерево", IsCheckable = true };
            detail.Click += async (s, e) => { _builder.Detailed = detail.IsChecked; await LoadRoot(); }; if (!_multi) menu.Items.Add(detail);
            if (dependents)
            {
                _builder.GroupBySheet = settings.GroupDependentsBySheet;
                var group = new MenuItem { Header = "Группировать по листам", IsCheckable = true, IsChecked = _builder.GroupBySheet };
                group.Click += async (s, e) =>
                {
                    _builder.GroupBySheet = settings.GroupDependentsBySheet = group.IsChecked;
                    _saveSettings();
                    await LoadRoot();
                };
                menu.Items.Add(group);
            }
            var collapse = new MenuItem { Header = "Свернуть все" }; collapse.Click += async (s, e) => { foreach (var row in _rows.Where(r => r.Expanded).Reverse().ToArray()) if (_rows.Contains(row)) await Toggle(row); }; menu.Items.Add(collapse);
            var expand = new MenuItem { Header = "Раскрыть следующий уровень" }; expand.Click += async (s, e) => { foreach (var row in _rows.Where(r => !r.Expanded && r.Loader != null).Take(30).ToArray()) await Toggle(row); }; menu.Items.Add(expand);
            var resume = new MenuItem { Header = "Продолжить поиск" }; resume.Click += (s, e) => _index.Resume(); if (dependents) menu.Items.Add(resume);
            var pause = new MenuItem { Header = "Приостановить поиск" }; pause.Click += (s, e) => _index.Pause(); if (dependents) menu.Items.Add(pause);
            more.Click += (s, e) => { menu.PlacementTarget = more; menu.IsOpen = true; }; DockPanel.SetDock(more, Dock.Right); bottom.Children.Add(more);
            var cornerItem=new MenuItem{Header="В правый верхний угол Excel"};cornerItem.Click+=(s,e)=>DockToExcelCorner();menu.Items.Add(cornerItem);
            _status.TextTrimming = TextTrimming.CharacterEllipsis; _status.Foreground = Brushes.DimGray; _status.VerticalAlignment = VerticalAlignment.Center; _status.ToolTip = "Esc возвращает исходное выделение в пределах листа. На другом листе Esc сохраняет выбранную позицию. Enter оставляет текущий выбор."; bottom.Children.Add(_status);
            var formulaBorder = new Border { BorderBrush = new SolidColorBrush(Color.FromRgb(190, 195, 200)), BorderThickness = new Thickness(1), Padding = new Thickness(2), Height = Math.Max(20, Math.Min(120, settings.FormulaPanelHeight)), MinHeight = 20, MaxHeight = 120 }; DockPanel.SetDock(formulaBorder, Dock.Bottom); layout.Children.Add(formulaBorder);
            var formulaSplitter = new Thumb { Height = 4, Cursor = Cursors.SizeNS, Background = Brushes.Transparent }; formulaSplitter.DragDelta += (s, e) => { formulaBorder.Height = Math.Max(20, Math.Min(Math.Min(120, ActualHeight / 3), formulaBorder.ActualHeight - e.VerticalChange)); settings.FormulaPanelHeight = formulaBorder.Height; }; DockPanel.SetDock(formulaSplitter, Dock.Bottom); layout.Children.Add(formulaSplitter);
            if (_multi) formulaBorder.Visibility = formulaSplitter.Visibility = Visibility.Collapsed;
            _formula.TextWrapping = TextWrapping.Wrap; formulaBorder.Child = new ScrollViewer { Content = _formula, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
            _grid.ItemsSource = _rows; _grid.AutoGenerateColumns = false; _grid.IsReadOnly = true; _grid.CanUserAddRows = false; _grid.CanUserDeleteRows = false; _grid.CanUserSortColumns = false; _grid.CanUserReorderColumns = false; _grid.CanUserResizeRows = false; _grid.SelectionMode = DataGridSelectionMode.Single; _grid.SelectionUnit = DataGridSelectionUnit.FullRow; _grid.HeadersVisibility = DataGridHeadersVisibility.Column; _grid.GridLinesVisibility = DataGridGridLinesVisibility.None; _grid.RowHeight = 19; _grid.Background = Brushes.White; _grid.BorderBrush = new SolidColorBrush(Color.FromRgb(190, 195, 200)); _grid.EnableRowVirtualization = true; _grid.EnableColumnVirtualization = true;
            VirtualizingPanel.SetIsVirtualizing(_grid, true); VirtualizingPanel.SetVirtualizationMode(_grid, VirtualizationMode.Recycling); ScrollViewer.SetCanContentScroll(_grid, true);
            _grid.FocusVisualStyle = null;
            _grid.BorderThickness = new Thickness(1);
            _grid.BorderBrush = Brushes.Gray;
            var cellStyle = new Style(typeof(DataGridCell));
            cellStyle.Setters.Add(new Setter(FocusVisualStyleProperty, null));
            _grid.CellStyle = cellStyle;
            var rowStyle = new Style(typeof(DataGridRow)); rowStyle.Setters.Add(new Setter(FontWeightProperty, new Binding("Weight"))); rowStyle.Setters.Add(new Setter(ToolTipProperty, new Binding("Tooltip"))); _grid.RowStyle = rowStyle;
            var template = new DataTemplate(); var panel = new FrameworkElementFactory(typeof(DockPanel)); panel.SetValue(DockPanel.LastChildFillProperty, true); panel.SetValue(ClipToBoundsProperty, true); panel.SetBinding(MarginProperty, new Binding("Indent"));
            var expander = new FrameworkElementFactory(typeof(Button)); expander.SetValue(WidthProperty, 16d); expander.SetValue(HeightProperty, 19d); expander.SetValue(Control.TemplateProperty, ExpanderTemplate()); expander.SetValue(FocusableProperty, false); expander.AddHandler(Button.ClickEvent, new RoutedEventHandler(async (s, e) => { if (((FrameworkElement)s).DataContext is TraceRow row) await Toggle(row); e.Handled = true; })); panel.AppendChild(expander);
            expander.SetValue(DockPanel.DockProperty, Dock.Left);
            var label = new FrameworkElementFactory(typeof(TextBlock)); label.SetBinding(TextBlock.TextProperty, new Binding("Element")); label.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis); label.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center); panel.AppendChild(label);
            var stack = new FrameworkElementFactory(typeof(Grid));
            var guides = new FrameworkElementFactory(typeof(TreeGuides));
            guides.SetValue(IsHitTestVisibleProperty, false);
            guides.SetBinding(TreeGuides.NodeProperty, new Binding());
            guides.SetBinding(TreeGuides.ExpandedGlyphProperty, new Binding("Chevron"));
            guides.SetBinding(TreeGuides.IsSelectedProperty, new Binding("IsSelected") { RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(DataGridRow), 1) });
            stack.AppendChild(guides); stack.AppendChild(panel); template.VisualTree = stack;
            _grid.Columns.Add(new DataGridTemplateColumn { Header = _multi ? "Range" : "Element", CellTemplate = template, Width = new DataGridLength(1, DataGridLengthUnitType.Star), MinWidth = 100 });
            var textStyle = new Style(typeof(TextBlock)); textStyle.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
            _grid.Columns.Add(new DataGridTextColumn { Header = _multi ? "Count" : "Info", Binding = new Binding("Info"), Width = 80, ElementStyle = textStyle });
            if (!_multi)
            {
                var valueStyle = new Style(typeof(TextBlock)); valueStyle.Setters.Add(new Setter(TextBlock.TextAlignmentProperty, TextAlignment.Right)); valueStyle.Setters.Add(new Setter(MarginProperty, new Thickness(3, 0, 5, 0)));
                _grid.Columns.Add(new DataGridTextColumn { Header = "Value", Binding = new Binding("Value"), Width = 108, ElementStyle = valueStyle });
                _grid.Columns.Add(new DataGridTextColumn { Header = "Location", Binding = new Binding("Location"), Width = 112, ElementStyle = textStyle });
            }
            layout.Children.Add(_grid);
            _grid.SelectionChanged += (s, e) => Select(); _grid.MouseDoubleClick += async (s, e) => { if (_grid.SelectedItem is TraceRow row) await Toggle(row); };
            SourceInitialized += (s, e) => { _hwnd = new WindowInteropHelper(this).Handle; HwndSource.FromHwnd(_hwnd)?.AddHook(WindowMessage); };
            PreviewKeyDown += Keys;
            Loaded += (s, e) => { if(_initialCorner)DockToExcelCorner(); _overlay.TraceHwnd = _hwnd; FocusTree(); if(_pendingRow!=null)_navigationTimer.Start(); };
            ContentRendered += (s, e) => FocusTree();
            Activated += (s, e) => { if (!_closed && !_sizing) Dispatcher.BeginInvoke(new Action(FocusTree), DispatcherPriority.Input); };
            Deactivated += (s, e) => _lastNavigation = Array.Empty<RangeRef>();
            _navigationTimer.Tick += async (s, e) => { _navigationTask = FlushNavigation(); await _navigationTask; };
            _refreshTimer.Tick += async (s, e) =>
            {
                if (_closed || !_excel.Ready) return;
                _refreshTimer.Stop();
                await LoadRoot(automatic: true);
            };
            _index.Changed += IndexChanged;
            Closing += OnClosing;
            Closed += (s, e) =>
            {
                _closed = true;
                _refreshTimer.Stop();
                _builder.Dispose();
                _index.Changed -= IndexChanged;
                _overlay.TraceHwnd = IntPtr.Zero;
                try { if (!_keepSelection) _excel.Restore(_origin); }
                finally { _origin.Dispose(); }
                try { Native.FocusExcel(new IntPtr(_excel.App.Hwnd)); } catch (System.Runtime.InteropServices.COMException) { }
            };
        }
        internal void DataChanged()
        {
            if (_closed) return;
            _navigationVersion++;
            _navigationTimer.Stop();
            _pendingRow = null;
            _refreshTimer.Stop();
            _refreshTimer.Start();
            _status.Text = "Данные изменились · обновление дерева…";
        }
        private bool _initialCorner;
        private void DockToExcelCorner()
        {
            var owner=new IntPtr(_origin.WindowHwnd);var hwnd=new WindowInteropHelper(this).Handle;
            if(!Native.GetWindowRect(hwnd,out var rect))return;
            var frame=Native.VisibleFrame(hwnd);var parent=Native.VisibleFrame(owner);var screen=System.Windows.Forms.Screen.FromHandle(owner).WorkingArea;
            // Align visible borders, accounting for Windows' invisible resize margins.
            var right=Math.Min(screen.Right,parent.Right);var top=Math.Max(screen.Top,parent.Top);
            Native.SetWindowPos(hwnd,IntPtr.Zero,rect.Left+right-frame.Right,rect.Top+top-frame.Top,0,0,0x0015);
        }
        private void PlaceWindow(UserSettings settings)
        {
            var transform = PresentationSource.FromVisual(this)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
            var owner = new IntPtr(_origin.WindowHwnd); var screen = System.Windows.Forms.Screen.FromHandle(owner).WorkingArea;
            var work = new Rect(transform.Transform(new Point(screen.Left, screen.Top)), transform.Transform(new Point(screen.Right, screen.Bottom)));
            if (!double.IsNaN(settings.WindowLeft) && !double.IsNaN(settings.WindowTop))
            {
                var saved = new Rect(settings.WindowLeft, settings.WindowTop, Width, Height);
                if (System.Windows.Forms.Screen.AllScreens.Any(m => { var a = m.WorkingArea; return new Rect(transform.Transform(new Point(a.Left, a.Top)), transform.Transform(new Point(a.Right, a.Bottom))).IntersectsWith(saved); })) { Left = saved.Left; Top = saved.Top; return; }
            }
            _initialCorner=true;
            if (Native.GetWindowRect(owner, out var bounds)) { var corner = transform.Transform(new Point(bounds.Right, bounds.Top)); Left = Math.Max(work.Left, Math.Min(work.Right, corner.X) - Width); Top = Math.Max(work.Top, corner.Y); }
            else { Left = Math.Max(work.Left, work.Right - Width); Top = work.Top; }
        }
        private static ControlTemplate ExpanderTemplate()
        {
            // Draw the classic tree glyph with strokes so it stays crisp and does not depend on font metrics.
            // The 9-DIP square sits inside a larger transparent mouse target; leaves keep the same indent.
            var template = new ControlTemplate(typeof(Button));
            var hitArea = new FrameworkElementFactory(typeof(Grid)); hitArea.SetValue(Panel.BackgroundProperty, Brushes.Transparent); hitArea.SetValue(SnapsToDevicePixelsProperty, true);
            var square = new FrameworkElementFactory(typeof(Border), "Square"); square.SetValue(WidthProperty, 9d); square.SetValue(HeightProperty, 9d); square.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center); square.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center);
            square.SetValue(Border.BorderThicknessProperty, new Thickness(1)); square.SetValue(Border.BorderBrushProperty, new SolidColorBrush(Color.FromRgb(145, 158, 172)));
            square.SetValue(Border.BackgroundProperty, new LinearGradientBrush(Colors.White, Color.FromRgb(231, 238, 246), 90)); square.SetValue(VisibilityProperty, Visibility.Collapsed);
            var strokes = new FrameworkElementFactory(typeof(Grid));
            var ink = new SolidColorBrush(Color.FromRgb(76, 94, 113)); ink.Freeze();
            var horizontal = new FrameworkElementFactory(typeof(Border)); horizontal.SetValue(WidthProperty, 5d); horizontal.SetValue(HeightProperty, 1d); horizontal.SetValue(Border.BackgroundProperty, ink); horizontal.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center); horizontal.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center); strokes.AppendChild(horizontal);
            var vertical = new FrameworkElementFactory(typeof(Border), "VerticalStroke"); vertical.SetValue(WidthProperty, 1d); vertical.SetValue(HeightProperty, 5d); vertical.SetValue(Border.BackgroundProperty, ink); vertical.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center); vertical.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center); vertical.SetValue(VisibilityProperty, Visibility.Collapsed); strokes.AppendChild(vertical);
            square.AppendChild(strokes); hitArea.AppendChild(square);
            var busy = new FrameworkElementFactory(typeof(TextBlock), "Busy"); busy.SetValue(TextBlock.TextProperty, "…"); busy.SetValue(TextBlock.ForegroundProperty, Brushes.Gray); busy.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center); busy.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center); busy.SetValue(VisibilityProperty, Visibility.Collapsed); hitArea.AppendChild(busy);
            template.VisualTree = hitArea;
            var collapsed = new DataTrigger { Binding = new Binding("Chevron"), Value = "+" }; collapsed.Setters.Add(new Setter(VisibilityProperty, Visibility.Visible, "Square")); collapsed.Setters.Add(new Setter(VisibilityProperty, Visibility.Visible, "VerticalStroke")); template.Triggers.Add(collapsed);
            var expanded = new DataTrigger { Binding = new Binding("Chevron"), Value = "−" }; expanded.Setters.Add(new Setter(VisibilityProperty, Visibility.Visible, "Square")); template.Triggers.Add(expanded);
            var loading = new DataTrigger { Binding = new Binding("Chevron"), Value = "…" }; loading.Setters.Add(new Setter(VisibilityProperty, Visibility.Visible, "Busy")); template.Triggers.Add(loading);
            return template;
        }
        private string StatusText => (_dependents ? _index.SearchStatus : "↑↓: выбор · →←: раскрыть / свернуть") + (_onOtherSheet ? " · Esc / Enter: остаться" : " · Esc: назад · Enter: остаться");
        private void IndexChanged() { if (!_closed) _status.Text = StatusText; }
        internal void FocusTree()
        {
            if (_closed || !IsVisible || _hwnd == IntPtr.Zero) return;
            // Excel Goto changes native focus even when WPF still reports IsActive/IsKeyboardFocused.
            Activate(); Native.SetForegroundWindow(_hwnd); Native.SetFocus(_hwnd);
            Keyboard.Focus(_grid); _grid.Focus();
        }
        internal string FocusDiagnostic => "native=" + (Native.GetFocus() == _hwnd) + ";foreground=" + (Native.GetForegroundWindow() == _hwnd) + ";tree=" + _grid.IsKeyboardFocusWithin + ";selected=" + _grid.SelectedIndex + ";visible=" + IsVisible+";readyAtShow="+_readyAtShow+";status="+_status.Text;
        private async Task LoadRoot(bool automatic = false)
        {
            if (_closed) return; try
            {
                _refreshTimer.Stop();
                if (_rows.Count > 0)
                {
                    _excel.UpdateOrigin(_origin);
                    _builder.Refresh();
                    // Background updates must not steal focus while editing a sheet.
                    _lastNavigation = automatic ? _origin.Ranges : Array.Empty<RangeRef>();
                    _onOtherSheet = !_excel.IsOriginSheet(_origin);
                }
                _editRevision = _excel.EditRevision;
                _navigationVersion++;
                _navigationTimer.Stop();
                _pendingRow = null;
                _rows.Clear(); var root = _builder.Selection(_origin, _dependents); _rows.Add(root); _grid.SelectedIndex = 0;
                if (automatic)
                {
                    _navigationTimer.Stop();
                    _pendingRow = null;
                    _overlay.SetTraceRanges(_origin.Ranges, null);
                }
                await Toggle(root); // One level only; function arguments and descendants remain collapsed.
                if (!_closed && _rows.Contains(root))
                {
                    if (root.Problem != null) _status.Text = root.Problem;
                    else IndexChanged();
                    if (automatic) _lastNavigation = Array.Empty<RangeRef>();
                }
            }
            catch (Exception e) { _status.Text = e.Message; Log.Write("Trace", e); }
        }
        internal Task PrepareRoot() => LoadRoot();
        internal void ShowPrepared()
        { _readyAtShow=_rows.Count>0 && !_rows[0].Loading && (!_dependents || _index.IsSearchCurrent(_index.Version)); Show(); }
        internal bool IsClosed => _closed;
        private async Task Toggle(TraceRow row)
        {
            if (_closed || row.Loader == null || row.Loading) return;
            if (row.Expanded) { var i = _rows.IndexOf(row) + 1; while (i < _rows.Count && _rows[i].Depth > row.Depth) _rows.RemoveAt(i); row.Expanded = false; row.Notify(nameof(row.Chevron)); return; }
            if (row.IsDependentQuery && row.IndexVersion != _index.Version) row.Children = null;
            row.Loading = true; row.Notify(nameof(row.Chevron));
            try
            {
                if (row.Children == null) row.Children = await row.Loader(); if (_closed || !_rows.Contains(row)) return;
                var at = _rows.IndexOf(row) + 1;
                for (int i = 0; i < row.Children.Count; i++)
                {
                    var child = row.Children[i]; child.InactiveBranch |= row.InactiveBranch; child.Parent = row; child.Depth = row.Depth + 1;
                    child.IsLastSibling = i == row.Children.Count - 1; child.Expanded = false;
                    _rows.Insert(at++, child);
                }
                row.Expanded = true;
            }
            catch (OperationCanceledException) { }
            catch (Exception e) { row.Problem = e.Message; row.Notify(nameof(row.Problem)); _status.Text = e.Message; Log.Write("Expand", e); }
            finally { row.Loading = false; row.Notify(nameof(row.Chevron)); }
        }
        internal bool AcceptsNavigation => !_closed && !_sizing && IsVisible && _grid.IsKeyboardFocusWithin && Native.GetForegroundWindow() == _hwnd && !Native.InMenuOrMoveSize();
        internal void QueueKey(int key) => Dispatcher.BeginInvoke(new Action(() => { if (_closed) return; HandleKey(KeyInterop.KeyFromVirtualKey(key)); if (!_closed) FocusTree(); }), DispatcherPriority.Input);
        // Only this trace window's own messages. No thread/system keyboard hook.
        private IntPtr WindowMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if (_closed || _sizing || !_grid.IsKeyboardFocusWithin) return IntPtr.Zero;
            // Excel's native dialog navigation otherwise consumes arrows before WPF sees them.
            if (message == 0x0087) { handled = true; return new IntPtr(0x0001 | 0x0004); }
            // Other messages carry 64-bit handles/pointers in wParam. Convert only actual virtual-key messages.
            if (message != 0x0100 && message != 0x0101) return IntPtr.Zero;
            var key = wParam.ToInt32();
            if (key == 13 || key == 27 || key >= 37 && key <= 40)
            { handled = true; if (message == 0x0100) QueueKey(key); }
            return IntPtr.Zero;
        }
        private void Keys(object sender, KeyEventArgs e)
        { if (_sizing || Native.InMenuOrMoveSize()) return; if (e.Key != Key.Escape && e.Key != Key.Enter && e.Key != Key.Right && e.Key != Key.Left && e.Key != Key.Up && e.Key != Key.Down) return; e.Handled = true; HandleKey(e.Key); }
        private async void HandleKey(Key key)
        {
            if (_closed) return; if (key == Key.Escape) { Finish(false); return; }
            if (key == Key.Enter) { Finish(true); return; }
            if (!(_grid.SelectedItem is TraceRow row)) return;
            if (key == Key.Right) { if (!row.Expanded) await Toggle(row); else if (_grid.SelectedIndex + 1 < _rows.Count && _rows[_grid.SelectedIndex + 1].Parent == row) _grid.SelectedIndex++; }
            if (key == Key.Left) { if (row.Expanded) await Toggle(row); else if (row.Parent != null) _grid.SelectedItem = row.Parent; }
            if (key == Key.Up || key == Key.Down) _grid.SelectedIndex = Math.Max(0, Math.Min(_rows.Count - 1, _grid.SelectedIndex + (key == Key.Down ? 1 : -1)));
            if (_grid.SelectedItem != null) _grid.ScrollIntoView(_grid.SelectedItem);
        }
        private void Select()
        {
            if (_selecting || _closed || !(_grid.SelectedItem is TraceRow row)) return; _selecting = true;
            var timer = Stopwatch.StartNew();
            try
            {
                _formula.Inlines.Clear(); var formula = row.Formula;
                if (row.Expr != null && row.Expr.Start >= 0 && row.Expr.Start + row.Expr.Length <= formula.Length)
                { _formula.Inlines.Add(new Run(formula.Substring(0, row.Expr.Start))); _formula.Inlines.Add(new Run(formula.Substring(row.Expr.Start, row.Expr.Length)) { Foreground = Brushes.Blue, FontWeight = row.IsActive ? FontWeights.Bold : FontWeights.Normal }); _formula.Inlines.Add(new Run(formula.Substring(row.Expr.Start + row.Expr.Length))); }
                else _formula.Text = formula;
                _pendingRow = row; _navigationVersion++; _navigationTimer.Stop(); if(IsVisible)_navigationTimer.Start();
                _status.Text = String.IsNullOrEmpty(row.Problem) ? StatusText : row.Problem;
            }
            catch (Exception e) { _status.Text = e.Message; }
            finally { _selecting = false; }
        }
        private async Task FlushNavigation()
        {
            _navigationTimer.Stop(); var row = _pendingRow; _pendingRow = null; if (_closed || row == null) return; var version = _navigationVersion; var timer = Stopwatch.StartNew(); var restoreFocus = Native.GetForegroundWindow() == _hwnd;
            try
            {
                if (row.SelectionLoader != null)
                {
                    var selected = await row.SelectionLoader(); if (_closed || version != _navigationVersion) return;
                    row.Ranges = selected.Ranges; row.CanNavigate = row.Ranges.Count > 0;
                    row.Location = _builder.Locations(row.Ranges); row.Notify(nameof(row.Location));
                    if (selected.Problem != null) _status.Text = selected.Problem;
                }
                if (_closed || version != _navigationVersion) return;
                if (_editRevision != _excel.EditRevision) { DataChanged(); return; }
                if (row.CanNavigate && row.Ranges.Count > 0 && !_lastNavigation.SequenceEqual(row.Ranges))
                {
                    if (row.Depth == 0)
                    {
                        _excel.Restore(_origin);
                        _lastNavigation = _origin.Ranges;
                    }
                    else
                    {
                        VisibilityPreview.Reveal(row.Ranges);
                        if (_excel.Navigate(row.Ranges, true)) _lastNavigation = row.Ranges;
                    }
                    _onOtherSheet = !_excel.IsOriginSheet(_origin);
                    if (row.Problem == null && _status.Text.StartsWith(_dependents ? _index.SearchStatus : "↑↓", StringComparison.Ordinal))
                        _status.Text = StatusText;
                }
                _overlay.SetTraceRanges(_origin.Ranges, row.Ranges);
            }
            catch (Exception ex) { _status.Text = ex.Message; Log.WriteThrottled("Trace navigation", ex); }
            finally { if (restoreFocus && !_closed) FocusTree(); PerformanceCounters.Record("Navigation", timer.Elapsed.TotalMilliseconds); }
        }
        private async void Finish(bool keep)
        {
            if (_finishing || _closed) return;
            _finishing = true;
            if (keep)
            {
                if (_pendingRow != null) _navigationTask = FlushNavigation();
                await _navigationTask;
            }
            if (_closed) return;
            // Esc cancels pending steps. Only an actual sheet change commits the visit.
            _keepSelection = keep || !_excel.IsOriginSheet(_origin);
            Close();
        }
        private void OnClosing(object? sender, CancelEventArgs e)
        {
            _navigationVersion++; _navigationTimer.Stop(); _pendingRow = null;
            try
            {
                var restored = VisibilityPreview.Restore();
                if (!_overlay.ClearTrace() || !restored)
                    throw new InvalidOperationException("Excel занят. Повторите закрытие окна.");
            }
            catch (Exception ex)
            {
                e.Cancel = true; _finishing = false; _keepSelection = true;
                _status.Text = "Не удалось восстановить вид листа. " + ex.Message;
                return;
            }
            var bounds = WindowState == WindowState.Normal ? new Rect(Left, Top, ActualWidth, ActualHeight) : RestoreBounds; _settings.WindowLeft = bounds.Left; _settings.WindowTop = bounds.Top; _settings.WindowWidth = bounds.Width; _settings.WindowHeight = bounds.Height; _saveSettings();
        }
    }
}
