using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    internal static class Log
    {
        // No file logs, exception messages, stack traces, paths or workbook contents.
        private static int _errors;
        public static void Write(string operation, Exception ex) => System.Threading.Interlocked.Increment(ref _errors);
        public static void WriteThrottled(string operation, Exception ex) => Write(operation, ex);
    }
    public sealed class AddIn : IExcelAddIn
    {
        internal static Runtime? Current;
        public void AutoOpen()
        {
            try
            {
                ExcelIntegration.RegisterUnhandledExceptionHandler(ex => { if (ex is Exception error) Log.Write("Unhandled", error); return ExcelError.ExcelErrorValue; });
                ExcelAsyncUtil.QueueAsMacro(() => { try { Current = new Runtime((Excel.Application)ExcelDnaUtil.Application); } catch (Exception e) { Log.Write("Startup", e); MessageBox.Show(e.Message, "Formula Explorer"); } });
            }
            catch (Exception e) { Log.Write("AutoOpen", e); }
        }
        public void AutoClose() { Current?.Dispose(); Current = null; }
        [ExcelCommand(Name = "FormulaExplorer_Precedents")] public static void Precedents() => Current?.Run(CommandId.Precedents);
        [ExcelCommand(Name = "FormulaExplorer_Dependents")] public static void Dependents() => Current?.Run(CommandId.Dependents);
        [ExcelCommand(Name = "FormulaExplorer_NumberFormat")] public static void NumberFormat() => Current?.Run(CommandId.NumberFormat);
        [ExcelCommand(Name = "FormulaExplorer_AutoFitColumns")] public static void AutoFitColumns() => Current?.Run(CommandId.AutoFitColumns);
        [ExcelCommand(Name = "FormulaExplorer_ExactPaste")] public static void ExactPaste() => Current?.Run(CommandId.ExactPaste);
        [ExcelCommand(Name = "FormulaExplorer_FormulaMap")] public static void FormulaMap() => Current?.Run(CommandId.FormulaMap);
        [ExcelCommand(Name = "FormulaExplorer_TraceUp")] public static void TraceUp() => Current?.TraceNavigation(38);
        [ExcelCommand(Name = "FormulaExplorer_TraceDown")] public static void TraceDown() => Current?.TraceNavigation(40);
        [ExcelCommand(Name = "FormulaExplorer_TraceLeft")] public static void TraceLeft() => Current?.TraceNavigation(37);
        [ExcelCommand(Name = "FormulaExplorer_TraceRight")] public static void TraceRight() => Current?.TraceNavigation(39);
        [ExcelCommand(Name = "FormulaExplorer_TraceAccept")] public static void TraceAccept() => Current?.TraceNavigation(13);
        [ExcelCommand(Name = "FormulaExplorer_TraceCancel")] public static void TraceCancel() => Current?.TraceNavigation(27);
        [ExcelCommand(Name = "FormulaExplorer_Copy")] public static void Copy() => Current?.Safe(() => Current.Clipboard.Copy());
        [ExcelCommand(Name = "FormulaExplorer_Undo")] public static void Undo() => Current?.Safe(() => Current.Clipboard.Undo());
        [ExcelCommand(Name = "FormulaExplorer_Settings")] public static void Settings() => Current?.ShowSettings();
        [ExcelFunction(Name = "FormulaExplorer_Diagnostics", IsHidden = true, IsMacroType = true)] public static string Diagnostics() => Current == null ? "not initialized" : Current.Index.Status + " | " + Current.LastDiagnostic;
        [ExcelCommand(Name = "FormulaExplorer_NoOp")] public static void NoOp() { }
        [ExcelFunction(Name = "FormulaExplorer_Performance", IsHidden = true, IsMacroType = true)] public static string Performance() => PerformanceCounters.Report();
        [ExcelFunction(Name = "FormulaExplorer_PrivacyState", IsHidden = true, IsMacroType = true)] public static string PrivacyState() => Current == null ? "closed" : "indexMemory=" + Current.Index.Index.IsInMemory + ";requested=" + Current.Index.Requested + ";cells=" + Current.Index.Index.CountCells() + ";" + Current.Clipboard.PrivacyState;
        [ExcelFunction(Name = "FormulaExplorer_TraceFocus", IsHidden = true, IsMacroType = true)] public static string TraceFocus() => Current?.TraceFocus ?? "closed";
        [ExcelFunction(Name = "FormulaExplorer_TraceMode", IsHidden = true, IsMacroType = true)] public static string TraceMode() => Current?.TraceMode ?? "closed";
        [ExcelFunction(Name = "FormulaExplorer_TraceKey", IsHidden = true, IsMacroType = true)] public static string TraceKey(int key) { Current?.TraceKey(key); return Current?.TraceState ?? "closed"; }
        [ExcelFunction(Name = "FormulaExplorer_TraceDetails", IsHidden = true, IsMacroType = true)] public static string TraceDetails() => Current?.TraceDetails ?? "closed";
        [ExcelFunction(Name = "FormulaExplorer_TraceState", IsHidden = true, IsMacroType = true)] public static string TraceState() => Current?.TraceState ?? "closed";
        [ExcelFunction(Name = "FormulaExplorer_ResizeTrace", IsHidden = true, IsMacroType = true)] public static string ResizeTrace(double width, double height) { Current?.ResizeTrace(width, height); return Current?.TraceState ?? "closed"; }
        [ExcelFunction(Name = "FormulaExplorer_OverlayState", IsHidden = true, IsMacroType = true)] public static string OverlayState() { Current?.Overlay.Render(); return Current?.Overlay.DiagnosticState ?? "closed"; }
        [ExcelFunction(Name = "FormulaExplorer_Highlight", IsHidden = true, IsMacroType = true)]
        public static string Highlight(string formula)
        {
            var runtime = Current; if (runtime == null) return "closed";
            runtime.Evaluation.SetResolver(new MetadataResolver(runtime.Excel.Metadata(), runtime.Parser));
            var task = runtime.Evaluation.CreateSession().SelectionFor(runtime.Parser.Parse(formula).Root, runtime.Excel.ActiveCell());
            if (!task.IsCompleted) return "PENDING";
            var selection = task.GetAwaiter().GetResult(); return (selection.Problem ?? "OK") + "|" + string.Join(";", selection.Ranges.Select(r => r.Address));
        }
        [ExcelFunction(Name = "FormulaExplorer_TestHighlight", IsHidden = true, IsMacroType = true)]
        public static string TestHighlight(string address)
        { var r=Current;if(r==null)return "closed";var origin=r.Excel.ActiveCell();if(address==""){r.Overlay.SetTrace(null,null);return "OK";}var sheet=r.Excel.Sheet(origin.Book,origin.Sheet);try{var range=sheet.Range[address];try{r.Overlay.SetTrace(origin,new[]{r.Excel.Ref(range)});return r.Overlay.DiagnosticState;}finally{Com.Release(range);}}finally{Com.Release(sheet);} }
        [ExcelFunction(Name = "FormulaExplorer_Navigate", IsHidden = true, IsMacroType = true)]
        public static string Navigate(string address)
        { var r = Current; if (r == null) return "not initialized"; var active = r.Excel.ActiveCell(); var sheet = r.Excel.Sheet(active.Book, active.Sheet); try { var range = sheet.Range[address]; try { r.Excel.Navigate(r.Excel.Ref(range),true); return "OK"; } finally { Com.Release(range); } } finally { Com.Release(sheet); } }
        [ExcelFunction(Name = "FormulaExplorer_TestMode", IsHidden = true, IsMacroType = true)] public static string TestMode() { Current?.UseTestSettings();return "OK"; }
        [ExcelCommand(Name = "FormulaExplorer_ClearMemory")] public static void ClearMemory() => Current?.ClearMemory();
        [ExcelCommand(Name = "FormulaExplorer_PauseIndex")] public static void PauseIndex() => Current?.Index.Pause();
        [ExcelCommand(Name = "FormulaExplorer_ResumeIndex")] public static void ResumeIndex() => Current?.Index.Resume();
        [ExcelCommand(Name = "FormulaExplorer_RefreshIndex")] public static void RefreshIndex() => Current?.Index.Refresh();
        [ExcelFunction(Name = "FormulaExplorer_QueryDependents", IsHidden = true, IsMacroType = true)]
        public static string QueryDependents(string address)
        {
            var runtime = Current; if (runtime == null) return "not initialized"; var active = runtime.Excel.ActiveCell(); var sheet = runtime.Excel.Sheet(active.Book, active.Sheet);
            try { var range = sheet.Range[address]; try { var result = runtime.Index.Index.Dependents(runtime.Excel.Ref(range)); return runtime.Index.State + "|" + string.Join(";", result.Select(cell => cell.Location)); } finally { Com.Release(range); } } finally { Com.Release(sheet); }
        }
        [ExcelFunction(Name = "FormulaExplorer_TryExactPaste", IsHidden = true, IsMacroType = true)]
        public static string TryExactPaste()
        { try { Current?.Clipboard.PasteExact(); return "OK"; } catch (Exception ex) { return "REJECT: " + ex.Message; } }
        [ExcelFunction(Name = "FormulaExplorer_TryAutoFit", IsHidden = true, IsMacroType = true)]
        public static string TryAutoFit() { try{Current?.Clipboard.AutoFitColumns();return "OK";}catch(Exception ex){return "REJECT: "+ex.Message;} }
        [ExcelFunction(Name = "FormulaExplorer_TestViewRoundTrip", IsHidden = true, IsMacroType = true)]
        public static string TestViewRoundTrip(string address)
        { var r=Current;if(r==null)return "closed";using var before=r.Excel.CaptureView();Navigate(address);r.Excel.Restore(before);using var after=r.Excel.CaptureView();string View(ViewOrigin v)=>v.Cell.Location+" pane="+v.ActivePane+" rows="+string.Join(",",v.PaneRows)+" cols="+string.Join(",",v.PaneColumns);return before.Cell.Equals(after.Cell) && before.ActivePane==after.ActivePane && before.PaneRows.SequenceEqual(after.PaneRows) && before.PaneColumns.SequenceEqual(after.PaneColumns)?"OK":View(before)+" => "+View(after); }
        [ExcelFunction(Name = "FormulaExplorer_Inspect", IsHidden = true, IsMacroType = true)]
        public static string Inspect(string formula, string address)
        {
            var r = Current; if (r == null) return "not initialized";
            try
            {
                var active = r.Excel.ActiveCell(); var range = r.Excel.Range(new RangeRef(active.Book, active.Sheet, active.Row, active.Col, active.Row, active.Col)); try { var sheet = range.Worksheet; try { var cell = sheet.Range[address]; try { active = r.Excel.Ref(cell).First; } finally { Com.Release(cell); } } finally { Com.Release(sheet); } } finally { Com.Release(range); }
                r.Evaluation.SetResolver(new MetadataResolver(r.Excel.Metadata(), r.Parser)); var expr = r.Parser.Parse(formula).Root; var value = r.Evaluation.Evaluate(expr, active); var details = r.Evaluation.Details(expr, active);
                return (value.Problem ?? DisplayValue.Format(value.Value)) + " | " + string.Join(";", value.Ranges.Select(x => x.Address)) + " | " + string.Join(";", details.Select(d => d.Label + ":" + string.Join(",", d.Ranges.Select(x => x.Address)) + ":" + d.Info));
            }
            catch (Exception ex) { return "ERROR " + ex.Message; }
        }
    }
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        internal static IRibbonUI? Ui;
        public override string GetCustomUI(string ribbonId)
        { using (var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("FormulaExplorer.AddIn.Ribbon.xml") ?? typeof(Ribbon).Assembly.GetManifestResourceStream("FormulaExplorer.Ribbon.xml")) { if (stream == null) return ""; using (var reader = new StreamReader(stream)) return reader.ReadToEnd(); } }
        public void OnLoad(IRibbonUI ui) { Ui = ui; }
        public string GetVersion(IRibbonControl control) => "Версия " + typeof(Ribbon).Assembly.GetName().Version.ToString(2);
        public object GetCommandImage(IRibbonControl control) => RibbonImages.Get(control.Id);
        public void OnCommand(IRibbonControl control)
        {
            var r = AddIn.Current; if (r == null) return;
            if (Enum.TryParse(control.Id, out CommandId id)) r.Run(id);
            else if (control.Id == "Shortcuts") r.ShowSettings(); else if (control.Id == "Legend") r.ShowLegend(); else if (control.Id == "Refresh") r.Index.Refresh(); else if (control.Id == "CancelIndex") r.Index.Pause(); else if (control.Id == "ResumeIndex") r.Index.Resume(); else if (control.Id == "ClearMemory") r.ClearMemory();
        }
        public void OnToggleMap(IRibbonControl control, bool pressed) => AddIn.Current?.Run(CommandId.FormulaMap);
        public bool GetMapPressed(IRibbonControl control) { try { var r = AddIn.Current; return r != null && r.Overlay.HasMap(r.Excel.ActiveCell()); } catch { return false; } }
        private static readonly Dictionary<string, string> Titles = new Dictionary<string, string>
        {
            { "Precedents", "Explore Precedents — разбор формулы" }, { "Dependents", "Trace Dependents — зависимые ячейки" },
            { "ExactPaste", "Paste Exact Formulas — точная вставка" }, { "NumberFormat", "Формат чисел" },
            { "AutoFitColumns", "Автоширина столбцов" }, { "FormulaMap", "Formula Map — карта формул" },
            { "Legend", "Цвета карты" }, { "Shortcuts", "Сочетания клавиш" }, { "Refresh", "Обновить поиск" }, { "ClearMemory", "Очистить память" }
        };
        public string GetTip(IRibbonControl control)
        {
            var title = Titles.TryGetValue(control.Id, out var name) ? name : control.Id;
            var settings = AddIn.Current?.Settings;
            return settings != null && settings.Shortcuts.TryGetValue(control.Id, out var shortcut) && !string.IsNullOrWhiteSpace(shortcut) ? title + " (" + shortcut + ")" : title;
        }
        public string GetDescription(IRibbonControl control)
        {
            switch (control.Id)
            {
                case "Precedents": return "Разобрать формулу или найти источники всего выделения. На исходном листе Esc возвращает выделение, на другом сохраняет текущую позицию.";
                case "Dependents": return "Найти формулы, которые ссылаются на выделенные ячейки, во всех открытых книгах этого Excel. Результаты появятся автоматически по завершении поиска.";
                case "ExactPaste": return "После обычного Ctrl+C вставить формулы без смещения ссылок. Константы и пустые ячейки переносятся; оформление назначения сохраняется.";
                case "NumberFormat": return "Тысячи разделяются пробелом, отрицательные числа — в скобках, ноль — тире. Без десятичных знаков; исходные значения сохраняются. Доступна отмена.";
                case "AutoFitColumns": return "Подобрать ширину по содержимому выделенного диапазона. Если выбрана одна ячейка — по содержимому всего листа. Доступна отмена.";
                case "FormulaMap": return "Включить или выключить временную цветовую карту текущего листа. Цвет показывает тип данных и характер связей формулы.";
                case "Legend": return "Посмотреть, что означает каждый цвет Formula Map.";
                case "Shortcuts": return "Изменить, отключить или сбросить сочетания всех команд. Настройки сохраняются локально.";
                case "SearchTools": return "Состояние поиска зависимых, пауза, продолжение и очистка временных данных в оперативной памяти.";
                case "Refresh": return "Заново проверить формулы открытых книг. Анализ выполняется локально, данные индекса остаются только в оперативной памяти.";
                case "ClearMemory": return "Закрыть трейсинг и удалить из оперативной памяти индекс, снимок для точной вставки и данные отмены.";
                default: return "";
            }
        }
        public bool GetEnabled(IRibbonControl control)
        {
            var index = AddIn.Current?.Index;
            return index != null && index.Requested && (control.Id == "ResumeIndex" ? index.State == AnalysisState.Paused : index.State == AnalysisState.Indexing || index.State == AnalysisState.Stale);
        }
        public string GetIndexStatus(IRibbonControl control) => AddIn.Current?.Index.SearchStatus ?? "Запуск…";
        public void OnSaveCommand(IRibbonControl control, ref bool cancelDefault)
        { cancelDefault = AddIn.Current?.PrepareSaveCommand(control.Id) == true; }
        public void OnCopy(IRibbonControl control, ref bool cancelDefault)
        { cancelDefault = false; var r = AddIn.Current; if (r == null) return; r.Clipboard.PrepareCopy(); ExcelAsyncUtil.QueueAsMacro(() => r.Clipboard.CommitCopy()); }
    }
    internal sealed class Runtime : IDisposable
    {
        public ExcelGateway Excel { get; }
        public UserSettings Settings { get; private set; }
        public FormulaAdapter Parser { get; } = new FormulaAdapter();
        public EvaluationService Evaluation { get; }
        public IndexCoordinator Index { get; }
        public OverlayService Overlay { get; }
        public ClipboardService Clipboard { get; }
        private readonly DependencyIndex _database;
        private readonly string _settingsPath;
        private readonly List<string> _keys = new List<string>();
        private TraceWindow? _trace;
        private bool _traceKeysActive;
        private static readonly Dictionary<string,string> TraceKeys = new Dictionary<string,string>
        { {"{UP}","Up"},{"{DOWN}","Down"},{"{LEFT}","Left"},{"{RIGHT}","Right"},{"~","Accept"},{"{ENTER}","Accept"},{"{ESC}","Cancel"} };
        internal void TraceNavigation(int key) { var trace = _trace; if(trace?.AcceptsNavigation == true) trace.QueueKey(key); }
        private void SetTraceKeys(bool active)
        {
            if (_traceKeysActive == active) return;
            foreach(var pair in TraceKeys) Excel.App.OnKey(pair.Key, active ? (object)("FormulaExplorer_Trace"+pair.Value) : Type.Missing);
            _traceKeysActive = active;
        }
        internal void TraceKey(int key) => _trace?.QueueKey(key);
        internal string TraceFocus => _trace?.FocusDiagnostic ?? "closed";
        internal string TraceMode => _trace == null ? "closed" : _trace.NeedsIndex ? "Dependents" : "Precedents";
        internal string TraceDetails => _testSettings ? _trace?.DiagnosticDetails ?? "closed" : "disabled";
        internal string TraceState => _trace?.DiagnosticState ?? "closed";
        internal void ResizeTrace(double width, double height) => _trace?.ResizeForDiagnostics(width, height);
        private bool _disposed;
        private bool _testSettings;
        internal void UseTestSettings() { _testSettings=true;PerformanceCounters.Enabled=true;Settings=new UserSettings(); RegisterKeys(); }
        private string _metadataFingerprint = "";
        public string LastDiagnostic = "";
        public Runtime(Excel.Application app)
        {
            Excel = new ExcelGateway(app); _settingsPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "FormulaExplorer", "settings.json"); Settings = UserSettings.Load(_settingsPath);
            _database = DependencyIndex.CreateInMemory();
            Evaluation = new EvaluationService(Excel, Parser, new MetadataResolver(new List<BookMetadata>(), Parser));
            Index = new IndexCoordinator(Excel, Parser, Evaluation, _database); Overlay = new OverlayService(Excel, Parser); Clipboard = new ClipboardService(Excel);
            Overlay.FormattingApplied=Clipboard.RestoreUndoRegistration;
            Index.InteractionBusy = () => _trace != null && _trace.IsActive && !_trace.NeedsIndex;
            RegisterKeys(); Index.Changed += OnIndexChanged;
            _ = Dispatcher.CurrentDispatcher.BeginInvoke(new Action(()=> { if(_disposed)return; try { TraceWindow.WarmUi();Parser.Parse("=IF(1,2,3)"); }catch(Exception ex){Log.Write("UI initialization",ex);} }),DispatcherPriority.ContextIdle);
            app.WorkbookOpen += WorkbookOpen; ((Excel.AppEvents_Event)app).NewWorkbook += WorkbookOpen; app.WorkbookBeforeClose += WorkbookClosing; app.WorkbookBeforeSave += WorkbookSaving; app.WorkbookAfterSave += WorkbookSaved; app.WorkbookNewSheet += NewSheet; app.SheetChange += SheetChanged; app.SheetCalculate += Calculated; app.SheetActivate += Activated;

        }
        private void OnIndexChanged() { try { Ribbon.Ui?.Invalidate(); } catch (COMException) { } }
        private void WorkbookOpen(Excel.Workbook book) { Excel.NotifyMutation(); _trace?.DataChanged(); Index.Invalidate(); Overlay.Invalidate(); }
        internal bool PrepareSaveCommand(string command)
        {
            var trace = _trace;
            if (trace == null || !trace.VisibilityPreview.HasPreview) return false;
            var book = Excel.App.ActiveWorkbook;
            if (book == null) return false;
            try { if (trace.VisibilityPreview.Restore(book)) return false; }
            catch (Exception ex) { Log.Write("Prepare save command", ex); }
            ExcelAsyncUtil.QueueAsMacro(() => Safe(() =>
            {
                if (!trace.VisibilityPreview.Restore(book)) throw new InvalidOperationException("Excel не восстановил видимость строк и столбцов.");
                if (Excel.App.ActiveWorkbook?.FullName == book.FullName) ((dynamic)Excel.App).CommandBars.ExecuteMso(command);
            }));
            return true;
        }
        private void WorkbookClosing(Excel.Workbook book, ref bool cancel) { try { if (_trace?.VisibilityPreview.Restore() == false) { cancel = true; return; } _trace?.Close(); if (_trace != null) { cancel = true; return; } Clipboard.Forget(); ForgetMetadata(); Index.Forget(); Overlay.BeforeClose(book); } catch(Exception ex) { cancel=true;Log.Write("Restore before close",ex);MessageBox.Show("Не удалось восстановить вид книги. Закрытие остановлено: "+ex.Message,"Formula Explorer");return; } Excel.NotifyMutation(); Index.Invalidate(); Overlay.Invalidate(); }
        private void WorkbookSaving(Excel.Workbook book, bool saveAsUi, ref bool cancel)
        {
            try
            {
                var trace = _trace;
                Overlay.BeforeSave(book);
                if (trace == null || trace.VisibilityPreview.Restore(book)) return;
                cancel = true;
                // An automation caller's SaveAs destination is not exposed here. Preserve
                // the original file and let that caller retry with its own destination.
                ExcelAsyncUtil.QueueAsMacro(() => Safe(() =>
                {
                    if (trace.VisibilityPreview.Restore(book))
                        trace.ReportStatus("Исходная видимость строк и столбцов восстановлена. Повторите сохранение книги.");
                }));
            }
            catch(Exception ex) { cancel=true;Log.Write("Restore before save",ex);MessageBox.Show("Не удалось восстановить вид книги. Сохранение остановлено: "+ex.Message,"Formula Explorer"); }
        }
        private void WorkbookSaved(Excel.Workbook book, bool success)
        { var renamed=Overlay.AfterSave(book); if(renamed!=null && _trace!=null && StringComparer.OrdinalIgnoreCase.Equals(_trace.SourceBook,renamed))_trace.Close(); if (success && !Index.Books.Any(b => StringComparer.OrdinalIgnoreCase.Equals(b.Id, book.FullName))) Index.Invalidate(); }
        private void NewSheet(Excel.Workbook book, object sheet) { Excel.NotifyMutation(); _trace?.DataChanged(); Index.Invalidate(); Overlay.Invalidate(); }
        private void Activated(object sheet) { Overlay.Invalidate(); OnIndexChanged(); }
        private void SheetChanged(object sheet, Excel.Range target)
        { Clipboard.Forget(); Excel.NotifyMutation(); _trace?.DataChanged(); try { var r = Excel.Ref(target); Index.Invalidate(Index.HasDynamicReferences || r.C1 == 1 && r.C2 == 16384 || r.R1 == 1 && r.R2 == 1048576 ? null : r); } catch { Index.Invalidate(); } Overlay.Invalidate(); }
        private void Calculated(object sheet)
        {
            Excel.NotifyMutation(calculationOnly: true);
            // Dynamic references can change without formula edits. A complete refresh is conservative and truthful.
            if (Index.HasDynamicReferences && !Index.IsResolvingRuntime) Index.Invalidate(); Overlay.Invalidate();
        }
        private void ForgetMetadata() { _metadataFingerprint = ""; Evaluation.SetResolver(new MetadataResolver(new List<BookMetadata>(), Parser)); }
        private void CheckMetadata()
        {
            if (_disposed || !Excel.Ready) return;
            try
            {
                var metadata = Excel.Metadata(); Evaluation.SetResolver(new MetadataResolver(metadata, Parser)); Index.UseMetadata(metadata);
                var fingerprint = string.Join("|", metadata.SelectMany(b => new[] { b.Id }.Concat(b.Sheets).Concat(b.Names.Select(n => n.Sheet + "!" + n.Name + "=" + (n.FormulaR1C1 ?? n.Formula))).Concat(b.Tables.Select(t => t.Name + ":" + t.Range.Location + ":" + string.Join(",", t.Columns)))));
                if (_metadataFingerprint != "" && fingerprint != _metadataFingerprint) Index.Invalidate(); _metadataFingerprint = fingerprint;
            }
            catch (Exception e) { Log.WriteThrottled("Metadata", e); }
        }
        public void Run(CommandId id) => Safe(() =>
        {
            var before = Excel.App.ActiveWorkbook?.Saved;
            if (id == CommandId.Precedents || id == CommandId.Dependents)
            {
                _trace?.Close();
                if (_trace != null) return;
                CheckMetadata();
                // Metadata must be available even before the background index starts.
                _trace = new TraceWindow(Excel, Overlay, new TraceBuilder(Excel, Parser, Evaluation.CreateSession(), Index), Index, Settings, SaveSettings, id == CommandId.Dependents);
                _trace.Activated += (s,e) => SetTraceKeys(true); _trace.Deactivated += (s,e) => SetTraceKeys(false);
                _trace.Closed += (s, e) => { SetTraceKeys(false); _trace = null; Index.Forget(); ForgetMetadata(); };
                var pending=_trace;
                // Excel's macro callback has no WPF SynchronizationContext yet.
                // Start preparation on its dispatcher so every continuation stays on the Excel STA.
                _ = Dispatcher.CurrentDispatcher.BeginInvoke(new Action(()=> { if(_trace==pending && !pending.IsClosed)ShowPrepared(pending); }),DispatcherPriority.Normal);
            }
            else if (id == CommandId.FormulaMap) { Overlay.ToggleMap(); OnIndexChanged(); }
            else if (id == CommandId.ExactPaste) Clipboard.PasteExact(); else if (id == CommandId.NumberFormat) Clipboard.FormatNumber();
            else if(id==CommandId.AutoFitColumns){Clipboard.AutoFitColumns();Overlay.Invalidate();}
            if (_testSettings) LastDiagnostic = id + ": Saved before=" + before + ", after=" + Excel.App.ActiveWorkbook?.Saved;
            Clipboard.RestoreUndoRegistration();
        });
        private async void ShowPrepared(TraceWindow trace)
        {
            try
            {
                var ready=trace.PrepareRoot();
                // Normal workbooks get their final tree on the first visible frame.
                // Long searches remain cancellable rather than blocking Excel invisibly.
                await System.Threading.Tasks.Task.WhenAny(ready,System.Threading.Tasks.Task.Delay(400));
                if(_trace!=trace || trace.IsClosed)return;
                System.Windows.Forms.Integration.ElementHost.EnableModelessKeyboardInterop(trace);trace.ShowPrepared();trace.FocusTree();
                await ready;
                if(_trace==trace && !trace.IsClosed) _ = Dispatcher.CurrentDispatcher.BeginInvoke(new Action(()=> { if(_trace==trace && !trace.IsClosed)trace.FocusTree(); }),DispatcherPriority.ContextIdle);
            }
            catch(Exception ex){Log.Write("Show trace",ex);if(_trace==trace && !trace.IsClosed)trace.Close();}
        }
        public void Safe(Action action) { if (_disposed) return; try { action(); } catch (Exception e) { Log.Write("Command", e); MessageBox.Show(e.Message, "Formula Explorer", MessageBoxButton.OK, MessageBoxImage.Information); } }
        public void ClearMemory() { _trace?.Close(); Index.Forget(); Clipboard.Forget(); ForgetMetadata(); LastDiagnostic = ""; }
        public void SaveSettings() { if(!_testSettings)Safe(() => Settings.Save(_settingsPath)); }
        private void RegisterKeys()
        {
            foreach (var key in _keys) Excel.App.OnKey(key, Type.Missing); _keys.Clear();
            if (Shortcut.Validate(Settings.Shortcuts) != null) Settings.Shortcuts = UserSettings.Defaults();
            foreach (var pair in Settings.Shortcuts)
            {
                if (!Enum.TryParse(pair.Key, out CommandId _)) continue; var shortcut = Shortcut.Parse(pair.Value); if (shortcut == null) continue;
                // Excel accepts Latin key names on both EN and RU keyboard layouts.
                AddKey(shortcut.OnKey(), "FormulaExplorer_" + pair.Key);
            }
            AddKey("^c", "FormulaExplorer_Copy"); AddKey("^{INSERT}", "FormulaExplorer_Copy");
        }
        private void AddKey(string key, string command) { Excel.App.OnKey(key, command); _keys.Add(key); }
        public void ShowSettings() => Safe(() =>
        {
            var window = new Window { Title = "Formula Explorer " + typeof(AddIn).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()!.InformationalVersion + " — сочетания клавиш", Width = 680, Height = 530, ResizeMode = ResizeMode.NoResize, WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false, FontFamily = new FontFamily("Segoe UI"), FontSize = 13 }; new WindowInteropHelper(window).Owner = new IntPtr(Excel.App.Hwnd);
            var layout = new StackPanel { Margin = new Thickness(18) }; window.Content = layout; layout.Children.Add(new TextBlock { Text = "Введите Ctrl+Alt+F или нажмите сочетание в поле.\nПустое поле отключает команду. Буквы — латинские, обе раскладки работают.", TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 12) });
            var boxes = new Dictionary<string, TextBox>(); foreach (var pair in UserSettings.Defaults())
            {
                var row = new DockPanel { Margin = new Thickness(0, 4, 0, 4) }; row.Children.Add(new TextBlock { Text = pair.Key, Width = 200, VerticalAlignment = VerticalAlignment.Center }); var box = new TextBox { Text = Settings.Shortcuts.TryGetValue(pair.Key, out var value) ? value : pair.Value, MinWidth = 250, Padding = new Thickness(4) };
                box.PreviewKeyDown += (s, e) => { if (e.Key == Key.Back || e.Key == Key.Delete) { box.Clear(); e.Handled = true; return; } var key = e.Key == Key.System ? e.SystemKey : e.Key; if (key == Key.LeftCtrl || key == Key.RightCtrl || key == Key.LeftAlt || key == Key.RightAlt || key == Key.LeftShift || key == Key.RightShift || key == Key.Tab && Keyboard.Modifiers == ModifierKeys.None) return; var mods = Keyboard.Modifiers; if (mods == ModifierKeys.None) return; var name = key >= Key.D0 && key <= Key.D9 ? ((int)(key - Key.D0)).ToString() : key.ToString(); box.Text = (mods.HasFlag(ModifierKeys.Control) ? "Ctrl+" : "") + (mods.HasFlag(ModifierKeys.Alt) ? "Alt+" : "") + (mods.HasFlag(ModifierKeys.Shift) ? "Shift+" : "") + name; e.Handled = true; }; row.Children.Add(box); layout.Children.Add(row); boxes[pair.Key] = box;
            }
            var warning = new TextBlock { TextWrapping = TextWrapping.Wrap, Foreground = Brushes.DarkSlateGray, Margin = new Thickness(0, 12, 0, 12) }; layout.Children.Add(warning);
            Action conflicts = () => { warning.Foreground = Brushes.DarkSlateGray; warning.Text = "Заменяются стандартные команды Excel:\n" + string.Join("; ", boxes.Values.Select(b => Shortcut.KnownConflict(b.Text)).Where(s => s != null)) + "\nНазначения других надстроек Excel не позволяет надёжно прочитать."; }; foreach (var box in boxes.Values) box.TextChanged += (s, e) => conflicts(); conflicts();
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right }; layout.Children.Add(buttons);
            var reset = new Button { Content = "По умолчанию", Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(5) }; reset.Click += (s, e) => { foreach (var pair in UserSettings.Defaults()) boxes[pair.Key].Text = pair.Value; }; buttons.Children.Add(reset);
            var save = new Button { Content = "Сохранить", Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(5), IsDefault = true }; save.Click += (s, e) => { var values = boxes.ToDictionary(p => p.Key, p => p.Value.Text.Trim()); var error = Shortcut.Validate(values); if (error != null) { warning.Text = error; warning.Foreground = Brushes.Firebrick; return; } Settings.Shortcuts = values; RegisterKeys(); SaveSettings(); OnIndexChanged(); window.Close(); }; buttons.Children.Add(save); window.ShowDialog();
        });
        public void ShowLegend() => Safe(() =>
        {
            var window = new Window { Title = "Formula Map — легенда", Width = 440, Height = 480, ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner, FontFamily = new FontFamily("Segoe UI"), FontSize = 13 }; new WindowInteropHelper(window).Owner = new IntPtr(Excel.App.Hwnd); var panel = new StackPanel { Margin = new Thickness(18) }; window.Content = panel;
            var labels = new Dictionary<MapCategory, string> { { MapCategory.Unique, "Уникальная формула" }, { MapCategory.CopiedAcross, "Скопирована вправо" }, { MapCategory.CopiedDown, "Скопирована вниз" }, { MapCategory.CopiedBoth, "Скопирована вправо и вниз" }, { MapCategory.CrossSheet, "Ссылка на другой лист" }, { MapCategory.External, "Ссылка на другую книгу" }, { MapCategory.NoReferences, "Формула без ссылок" }, { MapCategory.Number, "Числовая константа" }, { MapCategory.Text, "Текст" }, { MapCategory.Logical, "Логическое значение" }, { MapCategory.Error, "Ошибка" }, { MapCategory.Validation, "Ввод с проверкой данных" }, { MapCategory.Unsupported, "Не удалось разобрать формулу" } };
            foreach (var p in OverlayService.Palette) { var row = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 4) }; row.Children.Add(new Border { Width = 30, Height = 20, Background = new SolidColorBrush(p.Value), Margin = new Thickness(0, 0, 12, 0) }); row.Children.Add(new TextBlock { Text = labels[p.Key], VerticalAlignment = VerticalAlignment.Center }); panel.Children.Add(row); }
            panel.Children.Add(new TextBlock { Text = "Карта временная. Повторите сочетание, чтобы выключить её.", TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 15, 0, 0) }); window.Show();
        });
        public void Dispose()
        {
            if (_disposed) return; _trace?.Close(); _disposed = true; Index.Dispose(); Overlay.Dispose(); Clipboard.Dispose();
            var app = Excel.App; try { app.WorkbookOpen -= WorkbookOpen; ((Excel.AppEvents_Event)app).NewWorkbook -= WorkbookOpen; app.WorkbookBeforeClose -= WorkbookClosing; app.WorkbookBeforeSave -= WorkbookSaving; app.WorkbookAfterSave -= WorkbookSaved; app.WorkbookNewSheet -= NewSheet; app.SheetChange -= SheetChanged; app.SheetCalculate -= Calculated; app.SheetActivate -= Activated; foreach (var key in _keys) app.OnKey(key, Type.Missing); } catch (COMException) { }
            Index.Changed -= OnIndexChanged; Ribbon.Ui = null;
        }
    }
}
