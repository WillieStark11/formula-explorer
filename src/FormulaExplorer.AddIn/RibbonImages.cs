using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

namespace FormulaExplorer.AddIn
{
    // Small code-drawn assets: independent of Office's version-specific imageMso catalogue.
    internal static class RibbonImages
    {
        private static readonly Dictionary<string, Bitmap> Cache = new Dictionary<string, Bitmap>();
        internal static Bitmap Get(string id)
        {
            if (Cache.TryGetValue(id, out var cached)) return cached;
            var large = id == "Precedents" || id == "Dependents" || id == "ExactPaste" || id == "FormulaMap";
            var size = large ? 32 : 16; var bitmap = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bitmap))
            using (var ink = new Pen(Color.FromArgb(62, 81, 101), 1.6f))
            using (var blue = new Pen(Color.FromArgb(0, 120, 212), 2f))
            using (var pale = new SolidBrush(Color.FromArgb(224, 239, 251)))
            using (var teal = new SolidBrush(Color.FromArgb(28, 158, 137)))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(size / 32f, size / 32f);
                if (id == "Precedents" || id == "Dependents")
                {
                    g.FillRectangle(pale, 2, 3, 10, 8); g.DrawRectangle(ink, 2, 3, 10, 8);
                    g.FillRectangle(teal, 20, 21, 10, 8); g.DrawRectangle(ink, 20, 21, 10, 8);
                    g.DrawLines(blue, new[] { new Point(7, 14), new Point(7, 25), new Point(17, 25) });
                    if (id == "Dependents") g.DrawLines(blue, new[] { new Point(13, 21), new Point(17, 25), new Point(13, 29) });
                    else g.DrawLines(blue, new[] { new Point(3, 18), new Point(7, 14), new Point(11, 18) });
                }
                else if (id == "ExactPaste")
                {
                    g.FillRectangle(pale, 5, 5, 22, 25); g.DrawRectangle(ink, 5, 5, 22, 25);
                    g.FillRectangle(teal, 11, 2, 10, 6);
                    using (var font = new Font("Segoe UI", 13, FontStyle.Italic, GraphicsUnit.Pixel))
                    using (var brush = new SolidBrush(blue.Color)) g.DrawString("fx", font, brush, 8, 11);
                }
                else if (id == "AutoFitColumns")
                {
                    g.DrawRectangle(ink, 3, 12, 26, 17); g.DrawLine(ink, 11, 12, 11, 29); g.DrawLine(ink, 21, 12, 21, 29);
                    g.DrawLine(blue, 3, 6, 29, 6); g.DrawLines(blue, new[] { new Point(8, 2), new Point(3, 6), new Point(8, 10) });
                    g.DrawLines(blue, new[] { new Point(24, 2), new Point(29, 6), new Point(24, 10) });
                }
                else if (id == "Shortcuts")
                {
                    g.FillRectangle(pale, 2, 7, 28, 19); g.DrawRectangle(ink, 2, 7, 28, 19);
                    for (var y = 11; y <= 17; y += 6) for (var x = 6; x < 28; x += 6) g.FillRectangle(teal, x, y, 3, 3);
                    g.DrawLine(ink, 10, 23, 23, 23);
                }
                else if (id == "FormulaMap" || id == "Legend")
                {
                    var colors = new[] { 0xBCD0E8, 0xC4D79B, 0x00B99A, 0xFFC000, 0xBFB891, 0x66CCFF, 0xE99B33, 0xBCD0E8, 0xC4D79B };
                    for (var i = 0; i < colors.Length; i++) using (var brush = new SolidBrush(Color.FromArgb(255, Color.FromArgb(colors[i]))))
                    { var x = 3 + i % 3 * 9; var y = 3 + i / 3 * 9; g.FillRectangle(brush, x, y, 8, 8); }
                    g.DrawRectangle(ink, 2, 2, 28, 28);
                }
                else if (id == "NumberFormat")
                {
                    using (var font = new Font("Segoe UI", 17, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (var brush = new SolidBrush(blue.Color)) g.DrawString("12", font, brush, 2, 3);
                    g.DrawLine(ink, 4, 27, 28, 27);
                }
                else { g.DrawEllipse(blue, 4, 3, 18, 18); g.DrawLine(ink, 20, 20, 29, 29); }
            }
            Cache.Add(id, bitmap); return bitmap;
        }
    }
}
