using System;
using System.IO;
using System.Reflection;
using System.Windows;
using PresPio;

internal static class ShapeToolsTests
{
    private static void Near(double value, double expected, double tolerance = 0.05)
    {
        if (!double.IsFinite(value) || Math.Abs(value - expected) > tolerance)
            throw new Exception($"尺寸或位置有误，预期 {expected}，实际 {value}");
    }

    internal static void Layout(MyRibbon ribbon)
    {
        foreach (var anchor in Enum.GetValues<ShapeAnchor>())
        {
            ribbon.Nodes["sizeAnchor" + anchor].Invoke();
            if (!ribbon.Nodes["cropAnchor" + anchor].Checked) throw new Exception("锚点没有联动");
            var pose = new ShapePose(new Point(120, 120), 100, 50, 90);
            var resized = ShapeLayout.Resize(pose, pose with { Width = 200, Angle = 0 },
                new Size(800, 600), SizeAction.VisualWidth, anchor);
            Near(resized.HalfSpan(true), 100);
            var pivot = ShapeLayout.AnchorFraction(anchor);
            Near(resized.Center.X + (pivot.X - 0.5) * 200, 120 + (pivot.X - 0.5) * 50);
            var square = ShapeLayout.CropRatio(new Rect(0, 0, 200, 100), 1, anchor);
            Near(square.Left, pivot.X * 100);
        }
        var bitmap = System.Windows.Media.Imaging.BitmapSource.Create(4, 4, 96, 96,
            System.Windows.Media.PixelFormats.Bgra32, null, new byte[64], 16);
        try { ShapeLayout.TrimAlpha(bitmap, new Rect(0, 0, 40, 40)); throw new Exception("未拒绝全透明图"); }
        catch (ArgumentException) { }
        Console.WriteLine("九个锚点、旋转外框和透明图校验通过");
    }

    internal static void Office(object application, object testSlide, string folder)
    {
        dynamic slide = testSlide;
        var page = new Size(800, 600);
        object Run(string name, params object[] parameters) =>
            typeof(MyRibbon).GetMethod(name, BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, parameters);
        dynamic source = slide.Shapes.AddShape(1, 10f, 20f, 80f, 50f);
        dynamic target = slide.Shapes.AddShape(1, 200f, 180f, 120f, 40f);
        object range = slide.Shapes.Range(new object[] { 1, 2 });
        foreach (var mode in Enum.GetValues<SizeAction>())
        {
            target.LockAspectRatio = 0;
            target.Rotation = 90f;
            target.Width = 120f;
            target.Height = 40f;
            target.LockAspectRatio = -1;
            object objects = mode is SizeAction.PageHeight or SizeAction.PageWidth or SizeAction.Fit
                ? slide.Shapes.Range(new object[] { 2 }) : range;
            Run("ResizeShapes", application, objects, page, mode, ShapeAnchor.Center);
            if (target.LockAspectRatio != -1) throw new Exception("纵横比锁定丢失");
            switch (mode)
            {
                case SizeAction.Width: Near(target.Width, 80); break;
                case SizeAction.Height: Near(target.Height, 50); break;
                case SizeAction.Both: Near(target.Width, 80); Near(target.Height, 50); break;
                case SizeAction.VisualWidth: Near(target.Height, 80); break;
                case SizeAction.VisualHeight: Near(target.Width, 50); break;
                case SizeAction.PageWidth: Near(target.Height, 800); break;
                case SizeAction.PageHeight: Near(target.Width, 600); break;
                case SizeAction.Fit: Near(target.Width, 600); Near(target.Height, 200); break;
            }
        }
        Console.WriteLine("尺寸增强 8 项通过");
        source.Line.Visible = -1;
        source.Line.Weight = 4f;
        source.Line.ForeColor.RGB = 255;
        source.Fill.Solid();
        source.Fill.ForeColor.RGB = 65432;
        source.TextFrame.TextRange.Text = "参考";
        source.TextFrame.TextRange.Font.Size = 24f;
        target.TextFrame.TextRange.Text = "原文";
        target.Fill.Solid();
        target.Fill.ForeColor.RGB = 12345;
        Run("Synchronize", application, range, SyncAction.Line);
        Near(target.Line.Weight, 4);
        Near(target.Fill.ForeColor.RGB, 12345);
        Run("Synchronize", application, range, SyncAction.Fill);
        Near(target.Fill.ForeColor.RGB, 65432);
        Run("Synchronize", application, range, SyncAction.Font);
        Near(target.TextFrame.TextRange.Font.Size, 24);
        if (target.TextFrame.TextRange.Text != "原文") throw new Exception("同步字体改变了文字");
        source.Shadow.Type = 1;
        source.Shadow.Visible = -1;
        source.Shadow.OffsetX = 4f;
        source.Shadow.Blur = 7f;
        Near(source.Shadow.Visible, -1);
        Run("Synchronize", application, range, SyncAction.Shadow);
        Console.WriteLine($"预设 {source.Shadow.Type} / {target.Shadow.Type}，偏移 {source.Shadow.OffsetX},{source.Shadow.OffsetY} / {target.Shadow.OffsetX},{target.Shadow.OffsetY}");
        Near(target.Shadow.Visible, -1);
        Near(target.Shadow.Blur, source.Shadow.Blur);
        Near(target.Shadow.OffsetX, source.Shadow.OffsetX);
        Near(target.Shadow.OffsetY, source.Shadow.OffsetY);
        Near(target.Shadow.Transparency, source.Shadow.Transparency);
        Run("Synchronize", application, range, SyncAction.Rotation);
        Near(target.Rotation, 0);
        Console.WriteLine("格式同步 5 项通过");

        string png = Path.Combine(folder, "trim.png");
        try
        {
            using (var bitmap = new System.Drawing.Bitmap(200, 100))
            {
                using var graphics = System.Drawing.Graphics.FromImage(bitmap);
                graphics.FillRectangle(System.Drawing.Brushes.Blue, 20, 10, 140, 70);
                bitmap.Save(png, System.Drawing.Imaging.ImageFormat.Png);
            }
            dynamic Picture() => slide.Shapes.AddPicture(png, 0, -1, 30f, 40f, 200f, 100f);
            object RangeOf(dynamic shape) => slide.Shapes.Range(new object[] { shape.Name });
            foreach (var mode in Enum.GetValues<CropAction>())
            {
                dynamic reference = mode == CropAction.Same ? Picture() : null;
                dynamic picture = Picture();
                object selection = RangeOf(picture);
                if (mode == CropAction.Slide) picture.Left = -40f;
                if (mode == CropAction.Same)
                {
                    reference.LockAspectRatio = 0;
                    reference.Width = 80f;
                    reference.Height = 60f;
                    selection = slide.Shapes.Range(new object[] { reference.Name, picture.Name });
                }
                Run("CropPictures", application, selection, page, mode, ShapeAnchor.Center);
                switch (mode)
                {
                    case CropAction.Square: Near(picture.Width, 100); Near(picture.Left, 80); break;
                    case CropAction.Wide: Near(picture.Width, 1600d / 9); break;
                    case CropAction.Classic: Near(picture.Width, 400d / 3); break;
                    case CropAction.Portrait: Near(picture.Width, 900d / 16); break;
                    case CropAction.Same: Near(picture.Width, 80); Near(picture.Height, 60); break;
                    case CropAction.Slide: Near(picture.Left, 0); Near(picture.Width, 160); Near(picture.PictureFormat.Crop.PictureOffsetX, -20); break;
                    case CropAction.Transparent:
                        Near(picture.Width, 140, 2); Near(picture.Height, 70, 2); Near(picture.Left, 50, 2);
                        Run("CropPictures", application, selection, page, mode, ShapeAnchor.Center);
                        Near(picture.Width, 140, 2);
                        break;
                }
            }
            Console.WriteLine("智能裁剪 7 项通过");
            foreach (var mode in Enum.GetValues<PasteAction>())
            {
                dynamic picture = Picture();
                Run("PlacePasted", RangeOf(picture), page, mode);
                Near(picture.Left, 0);
                Near(picture.Width, 800);
                Near(picture.Height, mode == PasteAction.Fit ? 400 : 600);
                Near(picture.Top, mode == PasteAction.Fit ? 100 : 0);
                if (mode == PasteAction.Fill) Near(picture.PictureFormat.Crop.PictureWidth, 1200);
            }
            Console.WriteLine("适配和铺满布局通过");
        }
        finally { File.Delete(png); }
    }
}
