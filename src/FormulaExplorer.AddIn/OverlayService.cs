using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Media;
using System.Windows.Threading;
using FormulaExplorer.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace FormulaExplorer.AddIn
{
    // User opted into native temporary fills in 0.3. Excel handles pane geometry and DPI.
    // Only primitive formatting snapshots are retained; nothing is stored in the workbook.
    internal sealed class OverlayService : IDisposable
    {
        private readonly ExcelGateway _excel;
        private readonly FormulaAdapter _parser;
        private readonly DispatcherTimer _timer;
        private readonly HashSet<string> _maps = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<CellRef, FillBackup> _painted = new Dictionary<CellRef, FillBackup>();
        private CellRef? _origin;
        private List<RangeRef> _selected = new List<RangeRef>();
        private bool _disposed, _rendering;
        private string _paintKey = "", _lastError = "";
        private long _revision;
        private int _paintCount, _errorCount;
        private DateTime _suspendedUntil;
        private string? _savingBook;
        public IntPtr TraceHwnd;
        public Action? FormattingApplied;
        internal string DiagnosticState => "paint=" + _paintCount + ";errors=" + _errorCount + ";temporary=" + _painted.Count + ";last=" + _lastError;
        public bool HasMap(CellRef cell) => _maps.Contains(cell.Book + "\0" + cell.Sheet);
        public OverlayService(ExcelGateway excel, FormulaAdapter parser)
        { _excel = excel; _parser = parser; _timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(150) }; _timer.Tick += (s,e)=>Tick(); _timer.Start(); }
        private void Tick()
        {
            if (_disposed || _rendering || DateTime.UtcNow < _suspendedUntil || _origin == null && _maps.Count == 0 && _painted.Count == 0) return;
            if (_excel.Ready) Render();
        }
        public void Invalidate() { _paintKey = ""; }
        public void ToggleMap() { var c = _excel.ActiveCell(); var key = c.Book + "\0" + c.Sheet; if (!_maps.Add(key)) _maps.Remove(key); Invalidate(); Render(); }
        public void SetTrace(CellRef? origin, IEnumerable<RangeRef>? selected) { _origin = origin; _selected = selected?.ToList() ?? new List<RangeRef>(); _revision++; Render(); }
        public void BeforeSave(Excel.Workbook book) { _savingBook=book.FullName;RestoreBook(book.FullName); _suspendedUntil = DateTime.UtcNow.AddSeconds(1); Invalidate(); }
        public string? AfterSave(Excel.Workbook book)
        {
            var old=_savingBook;_savingBook=null;var current=book.FullName;
            if(old!=null && !StringComparer.OrdinalIgnoreCase.Equals(old,current))
            {
                foreach(var key in _maps.Where(m=>m.StartsWith(old+"\0",StringComparison.OrdinalIgnoreCase)).ToArray()){_maps.Remove(key);_maps.Add(current+key.Substring(old.Length));}
                if(_origin!=null && StringComparer.OrdinalIgnoreCase.Equals(_origin.Book,old))_origin=new CellRef(current,_origin.Sheet,_origin.Row,_origin.Col);
                _selected=_selected.Select(r=>StringComparer.OrdinalIgnoreCase.Equals(r.Book,old)?new RangeRef(current,r.Sheet,r.R1,r.C1,r.R2,r.C2):r).ToList();
            }else old=null;
            _suspendedUntil = DateTime.UtcNow.AddMilliseconds(350); Invalidate();return old;
        }
        public void BeforeClose(Excel.Workbook book)
        { var id = book.FullName; RestoreBook(id); _maps.RemoveWhere(m=>m.StartsWith(id+"\0",StringComparison.OrdinalIgnoreCase)); if (_origin != null && StringComparer.OrdinalIgnoreCase.Equals(_origin.Book,id)) { _origin=null; _selected.Clear(); } Invalidate(); }
        public void Render()
        {
            if (_disposed || _rendering || DateTime.UtcNow < _suspendedUntil) return; _rendering = true; var watch = Stopwatch.StartNew();
            try
            {
                if(!_excel.App.EnableEvents) { foreach(var id in _painted.Keys.Select(c=>c.Book).Distinct(StringComparer.OrdinalIgnoreCase).ToArray())RestoreBook(id);Invalidate();return; }
                var desired = new Dictionary<CellRef,int>();
                if (_excel.App.Workbooks.Count > 0 && (_origin != null || _maps.Count > 0))
                {
                    var active = _excel.ActiveCell(); var window = _excel.App.ActiveWindow;
                    if (window != null) try
                    {
                        var visible = new List<RangeRef>(); var panes = window.Panes;
                        try { for(var i=1;i<=panes.Count;i++) { var pane=panes[i]; try { var range=pane.VisibleRange; try { visible.Add(_excel.Ref(range)); } finally { Com.Release(range); } } finally { Com.Release(pane); } } } finally { Com.Release(panes); }
                        var map = HasMap(active); var key = active.Book+"\0"+active.Sheet+":"+_excel.MutationRevision+":"+_revision+":"+map+":"+string.Join(";",visible.Select(v=>v.Address));
                        if(key==_paintKey) return;
                        foreach(var viewport in visible)
                        {
                            if(map) BuildMap(desired,viewport);
                            foreach(var range in _selected) { var area=range.Intersect(viewport); if(area!=null) Add(desired,area,TraceBlue); }
                            if(_origin!=null) { var area=_origin.AsRange().Intersect(viewport); if(area!=null) Add(desired,area,TracePink); }
                        }
                        _paintKey=key;
                    } finally { Com.Release(window); }
                }
                if(_origin!=null)desired[_origin]=TracePink;
                Apply(desired); FormattingApplied?.Invoke(); _paintCount++; _lastError=""; PerformanceCounters.Record("Overlay",watch.Elapsed.TotalMilliseconds);
            }
            catch(Exception ex) when(ex is COMException || ex is InvalidOperationException || ex is ArgumentException)
            { _errorCount++; _lastError=ex.Message; _paintKey=""; _suspendedUntil=DateTime.UtcNow.AddSeconds(2); Log.WriteThrottled("Temporary fills",ex); }
            finally { _rendering=false; }
        }
        private static int Ole(Color color) => color.R | color.G<<8 | color.B<<16;
        private static readonly int TracePink=Ole(Color.FromRgb(255,153,255)), TraceBlue=Ole(Color.FromRgb(102,204,255));
        private static void Add(Dictionary<CellRef,int> desired,RangeRef area,int color)
        {
            if(area.Count>20000) throw new InvalidOperationException("Слишком много видимых ячеек для временной заливки. Увеличьте масштаб листа.");
            for(var row=area.R1;row<=area.R2;row++) for(var col=area.C1;col<=area.C2;col++) desired[new CellRef(area.Book,area.Sheet,row,col)]=color;
        }
        private void BuildMap(Dictionary<CellRef,int> desired,RangeRef viewport)
        {
            var area=_excel.ContentBounds(viewport.Book,viewport.Sheet)?.Intersect(viewport); if(area==null) return;
            if(area.Count>20000) throw new InvalidOperationException("Для Formula Map увеличьте масштаб: в окне больше 20 тысяч ячеек.");
            var halo=new RangeRef(area.Book,area.Sheet,Math.Max(1,area.R1-1),Math.Max(1,area.C1-1),area.R2,area.C2); var range=_excel.Range(halo);
            try
            {
                object values=range.Value2; var formulas=ExcelGateway.GetFormula(range); var r1c1=ExcelGateway.GetR1C1(range); var formulaAreas=_excel.FormulaAreas(halo); var validations=new List<RangeRef>();
                Excel.Range? validation=null;
                try { validation=_excel.SpecialCellsReadOnly(range,Excel.XlCellType.xlCellTypeAllValidation); var areas=validation.Areas; try { for(var i=1;i<=areas.Count;i++){var a=areas[i]; try{validations.Add(_excel.Ref(a));}finally{Com.Release(a);}} }finally{Com.Release(areas);} }catch(COMException){}finally{Com.Release(validation);}
                for(var row=area.R1;row<=area.R2;row++)for(var col=area.C1;col<=area.C2;col++)
                {
                    var cell=new CellRef(area.Book,area.Sheet,row,col); var rr=row-halo.R1;var cc=col-halo.C1;
                    var formula=formulaAreas.Any(r=>r.Contains(cell))?ExcelGateway.At(formulas,rr,cc) as string:null;
                    var left=cc>0 && formulaAreas.Any(r=>r.Contains(new CellRef(area.Book,area.Sheet,row,col-1)))?ExcelGateway.At(r1c1,rr,cc-1) as string:null;
                    var above=rr>0 && formulaAreas.Any(r=>r.Contains(new CellRef(area.Book,area.Sheet,row-1,col)))?ExcelGateway.At(r1c1,rr-1,cc) as string:null;
                    var category=MapClassifier.Classify(ExcelGateway.At(values,rr,cc),formula,ExcelGateway.At(r1c1,rr,cc) as string,left,above,validations.Any(r=>r.Contains(cell)),_parser);
                    if(Palette.TryGetValue(category,out var color) && color.A!=0) desired[cell]=Ole(color);
                }
            }finally{Com.Release(range);}
        }
        private void Apply(Dictionary<CellRef,int> desired)
        {
            var areas = FillAreas(desired); desired = areas.ToDictionary(p=>p.Key,p=>p.Value.Item2);
            var books=_painted.Keys.Select(c=>c.Book).Concat(desired.Keys.Select(c=>c.Book)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            foreach(var id in books)
            {
                var book=_excel.Book(id);var saved=book.Saved;var revision=_excel.MutationRevision;
                try
                {
                    foreach(var old in _painted.Where(p=>StringComparer.OrdinalIgnoreCase.Equals(p.Key.Book,id) && !desired.ContainsKey(p.Key)).ToArray()) Restore(old.Key,old.Value);
                    foreach(var entry in desired.Where(p=>StringComparer.OrdinalIgnoreCase.Equals(p.Key.Book,id)))
                    {
                        if(_painted.TryGetValue(entry.Key,out var existing) && existing.CurrentColor==entry.Value) continue;
                        var range=_excel.Range(areas[entry.Key].Item1);
                        try
                        {
                            var interior=range.Interior;
                            try
                            {
                                var backup=existing ?? FillBackup.Capture(interior);
                                if(!backup.Supported) continue;
                                backup.Area=areas[entry.Key].Item1;
                                try { interior.Pattern=Excel.XlPattern.xlPatternSolid;interior.Color=entry.Value;interior.TintAndShade=0d; }
                                catch { backup.Restore(interior); _painted.Remove(entry.Key); throw; }
                                backup.CurrentColor=entry.Value;_painted[entry.Key]=backup;
                            }finally{Com.Release(interior);}
                        }finally{Com.Release(range);}
                    }
                }
                finally { try{if(saved && revision==_excel.MutationRevision && !book.Saved)book.Saved=true;}finally{Com.Release(book);} }
            }
        }
        private Dictionary<CellRef,Tuple<RangeRef,int>> FillAreas(Dictionary<CellRef,int> desired)
        {
            var result=new Dictionary<CellRef,Tuple<RangeRef,int>>();
            foreach(var group in desired.GroupBy(p=>p.Key.Book+"\0"+p.Key.Sheet,StringComparer.OrdinalIgnoreCase))
            {
                var first=group.First().Key;var bounds=new RangeRef(first.Book,first.Sheet,group.Min(p=>p.Key.Row),group.Min(p=>p.Key.Col),group.Max(p=>p.Key.Row),group.Max(p=>p.Key.Col));
                var block=_excel.Range(bounds);bool hasMerges;try{hasMerges=!(block.MergeCells is bool merged && !merged);}finally{Com.Release(block);}
                foreach(var entry in group)
                {
                    var area=entry.Key.AsRange();
                    if(hasMerges){var range=_excel.Range(area);try{if(range.MergeCells is bool merged && merged){var merge=range.MergeArea;try{area=_excel.Ref(merge);}finally{Com.Release(merge);}}}finally{Com.Release(range);}}
                    var anchor=area.First;if(result.TryGetValue(anchor,out var prior) && prior.Item2==TracePink)continue;
                    result[anchor]=Tuple.Create(area,entry.Value);
                }
            }
            return result;
        }
        private void Restore(CellRef cell,FillBackup backup)
        {
            var range=_excel.Range(backup.Area);try
            {
                var interior=range.Interior;try
                {
                    // A user-applied new fill wins over our old snapshot.
                    if(Convert.ToInt32(interior.Color)==backup.CurrentColor && Convert.ToInt32(interior.Pattern)==(int)Excel.XlPattern.xlPatternSolid) backup.Restore(interior);
                    _painted.Remove(cell);
                }finally{Com.Release(interior);}
            }finally{Com.Release(range);}
        }
        private void RestoreBook(string id)
        {
            var entries=_painted.Where(p=>StringComparer.OrdinalIgnoreCase.Equals(p.Key.Book,id)).ToArray();if(entries.Length==0)return;
            var book=_excel.Book(id);var saved=book.Saved;var revision=_excel.MutationRevision;
            try{foreach(var entry in entries)Restore(entry.Key,entry.Value);}finally{try{if(saved && revision==_excel.MutationRevision && !book.Saved)book.Saved=true;}finally{Com.Release(book);}}
        }
        public void Dispose()
        {
            if(_disposed)return;_timer.Stop();
            foreach(var id in _painted.Keys.Select(c=>c.Book).Distinct(StringComparer.OrdinalIgnoreCase).ToArray())try{RestoreBook(id);}catch(Exception ex){Log.Write("Restore fills",ex);}
            _disposed=true;
        }
        public static readonly Dictionary<MapCategory,Color> Palette=new Dictionary<MapCategory,Color>
        {
            {MapCategory.Unique,Color.FromRgb(255,192,0)},{MapCategory.External,Color.FromRgb(0,255,128)},
            {MapCategory.CrossSheet,Color.FromRgb(240,145,0)},{MapCategory.NoReferences,Color.FromRgb(0,255,255)},
            {MapCategory.CopiedAcross,Color.FromRgb(184,204,228)},{MapCategory.CopiedDown,Color.FromRgb(195,214,155)},
            {MapCategory.CopiedBoth,Color.FromRgb(196,189,151)},{MapCategory.Validation,Color.FromRgb(219,238,243)},
            {MapCategory.Number,Color.FromRgb(255,255,113)},{MapCategory.Text,Colors.Transparent},
            {MapCategory.Logical,Color.FromRgb(217,210,233)},{MapCategory.Error,Color.FromRgb(255,199,206)},
            {MapCategory.Unsupported,Color.FromRgb(217,217,217)}
        };
    }
    internal sealed class FillBackup
    {
        private int _pattern,_color,_patternColor,_theme,_patternTheme,_colorIndex,_patternColorIndex;
        private double _tint,_patternTint;
        public int CurrentColor;
        public RangeRef Area=null!;
        public bool Supported;
        private static int Theme(Func<object> get){try{return Convert.ToInt32(get());}catch(COMException){return 0;}}
        public static FillBackup Capture(Excel.Interior i)
        {
            var pattern=Convert.ToInt32(i.Pattern);
            if(pattern==4000 || pattern==4001)return new FillBackup();
            var colorIndex=Convert.ToInt32(i.ColorIndex);var patternIndex=Convert.ToInt32(i.PatternColorIndex);
            return new FillBackup{Supported=true,_pattern=pattern,_color=Convert.ToInt32(i.Color),_colorIndex=colorIndex,_theme=colorIndex<0?0:Theme(()=>i.ThemeColor),_tint=Convert.ToDouble(i.TintAndShade),_patternColor=Convert.ToInt32(i.PatternColor),_patternColorIndex=patternIndex,_patternTheme=patternIndex<0?0:Theme(()=>i.PatternThemeColor),_patternTint=Convert.ToDouble(i.PatternTintAndShade)};
        }
        public void Restore(Excel.Interior i)
        {
            if(_theme>=1 && _theme<=12)i.ThemeColor=(Excel.XlThemeColor)_theme;else if(_colorIndex<0)i.ColorIndex=_colorIndex;else i.Color=_color;
            i.TintAndShade=_tint;
            if(_patternTheme>=1 && _patternTheme<=12)i.PatternThemeColor=(Excel.XlThemeColor)_patternTheme;else if(_patternColorIndex<0)i.PatternColorIndex=_patternColorIndex;else i.PatternColor=_patternColor;
            i.PatternTintAndShade=_patternTint;i.Pattern=(Excel.XlPattern)_pattern;
        }
    }
}
