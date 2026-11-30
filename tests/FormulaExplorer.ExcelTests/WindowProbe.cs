using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using ExcelDna.Integration;

// Registered only inside the private copy of the XLL used by the depth-comparison test.
public static class WindowProbe
{
    [ExcelFunction(Name="DepthTest_TraceView", IsMacroType=true, IsHidden=true)]
    public static string Inspect(string action)
    {
        var root = PresentationSource.CurrentSources.OfType<PresentationSource>()
            .Select(s => s.RootVisual).OfType<Window>().Single(w => w.IsVisible && w.GetType().Name == "TraceWindow");
        if (action == "close") { root.Dispatcher.BeginInvoke(new System.Action(root.Close)); return "OK"; }
        if (action == "snapshot")
        {
            var visual = Children(root).OfType<DataGrid>().Single();
            visual.UpdateLayout();
            var bitmap = new RenderTargetBitmap((int)Math.Ceiling(visual.ActualWidth), (int)Math.Ceiling(visual.ActualHeight), 96, 96, PixelFormats.Pbgra32);
            var drawing = new DrawingVisual();
            using (var context = drawing.RenderOpen())
            {
                var area = new Rect(0, 0, visual.ActualWidth, visual.ActualHeight);
                context.DrawRectangle(Brushes.White, null, area);
                var brush = new VisualBrush(visual);
                context.DrawRectangle(brush, null, area);
            }
            bitmap.Render(drawing);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            var destination = Path.Combine(Path.GetDirectoryName(ExcelDnaUtil.XllPath), "trace-preview.png");
            using (var stream = File.Create(destination)) encoder.Save(stream);
            return "OK";
        }
        var more = Children(root).OfType<Button>().Single(b => b.ContextMenu != null && Equals(b.Content, "Ещё ▾"));
        var item = more.ContextMenu.Items.OfType<MenuItem>().Single(m => Equals(m.Header, "Группировать по листам"));
        if (action == "toggle")
        {
            ((IInvokeProvider)new MenuItemAutomationPeer(item)).Invoke();
            return "OK";
        }
        return item.IsChecked.ToString();
    }

    private static IEnumerable<DependencyObject> Children(DependencyObject node)
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(node); i++)
        {
            var child = VisualTreeHelper.GetChild(node, i);
            yield return child;
            foreach (var nested in Children(child)) yield return nested;
        }
    }
}
