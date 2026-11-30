using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace FormulaExplorer.AddIn
{
    // One drawing per visible row; recycled rows take their topology from the current binding.
    internal sealed class TreeGuides : FrameworkElement
    {
        public static readonly DependencyProperty NodeProperty = DependencyProperty.Register(
            nameof(Node), typeof(TraceRow), typeof(TreeGuides), new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));
        public TraceRow? Node { get => (TraceRow?)GetValue(NodeProperty); set => SetValue(NodeProperty, value); }
        public static readonly DependencyProperty ExpandedGlyphProperty = DependencyProperty.Register(
            "ExpandedGlyph", typeof(string), typeof(TreeGuides), new FrameworkPropertyMetadata("", FrameworkPropertyMetadataOptions.AffectsRender));
        private static readonly Pen Normal = MakePen(Colors.Gray);
        private static readonly Pen Selected = MakePen(Colors.White);
        internal const double Step = 16;

        private static Pen MakePen(Color color)
        {
            var pen = new Pen(new SolidColorBrush(color), 1) { DashStyle = DashStyles.Dot };
            pen.Freeze();
            return pen;
        }

        protected override void OnRender(DrawingContext dc)
        {
            var row = Node;
            if (row == null) return;
            var pen = (bool)GetValue(IsSelectedProperty) ? Selected : Normal;
            var middle = System.Math.Floor(ActualHeight / 2) + 0.5;
            var x = row.Depth * Step + 8.5;
            if (row.Expanded) dc.DrawLine(pen, new Point(x, middle), new Point(x, ActualHeight));
            if (row.Parent == null) return;
            x -= Step;
            dc.DrawLine(pen, new Point(x, 0), new Point(x, row.IsLastSibling ? middle : ActualHeight));
            dc.DrawLine(pen, new Point(x, middle), new Point(x + (row.Loader == null ? 23 : 15), middle));
            for (var ancestor = row.Parent; ancestor.Parent != null; ancestor = ancestor.Parent)
            {
                x -= Step;
                if (!ancestor.IsLastSibling) dc.DrawLine(pen, new Point(x, 0), new Point(x, ActualHeight));
            }
        }
        public static readonly DependencyProperty IsSelectedProperty = DependencyProperty.Register(
            "IsSelected", typeof(bool), typeof(TreeGuides), new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.AffectsRender));
    }
}
