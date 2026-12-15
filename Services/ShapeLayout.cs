using System;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PresPio
{
    internal enum SizeAction { Width, Height, Both, VisualWidth, VisualHeight, PageWidth, PageHeight, Fit }
    internal enum CropAction { Square, Wide, Classic, Portrait, Same, Slide, Transparent }
    internal enum SyncAction { Fill, Line, Font, Shadow, Rotation }
    internal enum PasteAction { Fit, Fill, InPlace, Replace, IntoGroup }
    internal enum ShapeAnchor { TopLeft, Top, TopRight, Left, Center, Right, BottomLeft, Bottom, BottomRight }

    internal static class ShapeLayout
    {
        internal static Point AnchorFraction(ShapeAnchor anchor) => new((int)anchor % 3 / 2d, (int)anchor / 3 / 2d);

        internal static ShapePose Resize(ShapePose source, ShapePose reference, Size page, SizeAction mode, ShapeAnchor anchor)
        {
            double w = source.Width, h = source.Height;
            double outerWidth = source.HalfSpan(true) * 2, outerHeight = source.HalfSpan(false) * 2;
            if (w <= 0 || h <= 0) throw new ArgumentException("请选择宽度和高度均大于零的对象。");
            switch (mode)
            {
                case SizeAction.Width: w = reference.Width; break;
                case SizeAction.Height: h = reference.Height; break;
                case SizeAction.Both: w = reference.Width; h = reference.Height; break;
                default:
                    double scale = mode switch
                    {
                        SizeAction.VisualWidth => 2 * reference.HalfSpan(true) / outerWidth,
                        SizeAction.VisualHeight => 2 * reference.HalfSpan(false) / outerHeight,
                        SizeAction.PageWidth => page.Width / outerWidth,
                        SizeAction.PageHeight => page.Height / outerHeight,
                        SizeAction.Fit => Math.Min(page.Width / outerWidth, page.Height / outerHeight),
                        _ => throw new ArgumentOutOfRangeException(nameof(mode))
                    };
                    w *= scale;
                    h *= scale;
                    break;
            }
            if (w < 0.01 || h < 0.01 || !double.IsFinite(w + h)) throw new ArgumentException("目标尺寸无效。");
            var target = source with { Width = w, Height = h };
            var pivot = AnchorFraction(anchor);
            double x = source.Center.X + (pivot.X - 0.5) * (outerWidth - target.HalfSpan(true) * 2);
            double y = source.Center.Y + (pivot.Y - 0.5) * (outerHeight - target.HalfSpan(false) * 2);
            if (mode is SizeAction.Fit or SizeAction.PageWidth) x = page.Width / 2;
            if (mode is SizeAction.Fit or SizeAction.PageHeight) y = page.Height / 2;
            return target with { Center = new Point(x, y) };
        }

        internal static Rect CropRatio(Rect visible, double ratio, ShapeAnchor anchor)
        {
            var pivot = AnchorFraction(anchor);
            double w = Math.Min(visible.Width, visible.Height * ratio);
            double h = Math.Min(visible.Height, visible.Width / ratio);
            return new Rect(visible.X + (visible.Width - w) * pivot.X,
                visible.Y + (visible.Height - h) * pivot.Y, w, h);
        }

        internal static Rect TrimAlpha(BitmapSource bitmap, Rect visible)
        {
            var image = new FormatConvertedBitmap(bitmap, PixelFormats.Bgra32, null, 0);
            int w = image.PixelWidth, h = image.PixelHeight;
            int left = w, top = h, right = -1, bottom = -1;
            var row = new byte[checked(w * 4)];
            for (int y = 0; y < h; y++)
            {
                image.CopyPixels(new Int32Rect(0, y, w, 1), row, row.Length, 0);
                for (int x = 0; x < w; x++)
                {
                    if (row[x * 4 + 3] == 0) continue;
                    left = Math.Min(left, x);
                    right = Math.Max(right, x);
                    top = Math.Min(top, y);
                    bottom = y;
                }
            }
            if (right < 0) throw new ArgumentException("图片完全透明，无法确定内容边界。");
            return new Rect(visible.Left + visible.Width * left / w, visible.Top + visible.Height * top / h,
                visible.Width * (right + 1 - left) / w, visible.Height * (bottom + 1 - top) / h);
        }
    }
}
