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
        source.Shadow.ForeColor.RGB = 255;
        source.Shadow.Blur = 7f;
        source.Shadow.Transparency = 0f;
        source.Shadow.Visible = -1;
        source.Shadow.OffsetX = 4f;
        source.Shadow.OffsetY = -6f;
        Near(source.Shadow.Visible, -1);
        Run("Synchronize", application, range, SyncAction.Shadow);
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
            foreach (var mode in new[] { PasteAction.Fit, PasteAction.Fill })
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
            dynamic inplace = Picture();
            Run("PlaceAtPoint", RangeOf(inplace), new Point(300, 200));
            Near(inplace.Left + inplace.Width / 2, 300);
            Near(inplace.Top + inplace.Height / 2, 200);
            Near(inplace.Width, 200);
            Near(inplace.Height, 100);
            Console.WriteLine("原位粘贴通过");
        }
        finally { File.Delete(png); }

        // 文字强调：每段一个背景矩形，置于文字下方；重复执行不叠加；移除不伤原文。
        dynamic textbox = slide.Shapes.AddTextbox(1, 30f, 330f, 300f, 90f);
        textbox.TextFrame.TextRange.Text = "第一段\r第二段";
        object textboxSelection = slide.Shapes.Range(new object[] { textbox.Name });
        Run("HighlightText", application, textboxSelection, HighlightAction.Bullets);
        Near(CountHighlights(slide), 2);
        dynamic tagged = FirstHighlight(slide);
        if (tagged.ZOrderPosition >= textbox.ZOrderPosition) throw new Exception("强调矩形不在文字下方");
        if (tagged.Left < textbox.Left - 0.5 || tagged.Left + tagged.Width > textbox.Left + textbox.Width + 0.5 ||
            tagged.Top < textbox.Top - 0.5 || tagged.Top + tagged.Height > textbox.Top + textbox.Height + 0.5)
            throw new Exception("强调矩形越出文本框范围");
        Run("HighlightText", application, textboxSelection, HighlightAction.Bullets);
        Near(CountHighlights(slide), 2);
        Run("HighlightText", application, textboxSelection, HighlightAction.Remove);
        Near(CountHighlights(slide), 0);
        if (textbox.TextFrame.TextRange.Text != "第一段\r第二段") throw new Exception("移除强调改变了文字");
        Console.WriteLine("文字强调通过");

        // 替换选中对象：剪贴板内容等比适配原包围盒并居中。
        dynamic victim = slide.Shapes.AddShape(1, 420f, 60f, 120f, 60f);
        victim.Copy();
        object victimSelection = slide.Shapes.Range(new object[] { victim.Name });
        dynamic replaced = Run("ReplaceWithClipboard", application, victimSelection, slide);
        Near(replaced.Left + replaced.Width / 2, 480);
        Near(replaced.Top + replaced.Height / 2, 90);
        if (replaced.Width > 120.5 || replaced.Height > 60.5) throw new Exception("替换内容超出原包围盒");
        Console.WriteLine("替换选中对象通过");

        // 粘贴进组合：并入后组合成员数正确，原成员位置不变。
        dynamic member1 = slide.Shapes.AddShape(1, 500f, 300f, 40f, 40f);
        dynamic member2 = slide.Shapes.AddShape(1, 560f, 300f, 40f, 40f);
        dynamic grp = slide.Shapes.Range(new object[] { member1.Name, member2.Name }).Group();
        double member1Left = member1.Left, member1Top = member1.Top;
        dynamic extra = slide.Shapes.AddShape(1, 600f, 360f, 40f, 40f);
        extra.Copy();
        dynamic pasted = slide.Shapes.Paste();
        dynamic merged = Run("MergeIntoGroup", grp, pasted);
        if (merged.Type != 6 || merged.GroupItems.Count != 3) throw new Exception("粘贴进组合后成员数不符");
        Near(member1.Left, member1Left);
        Near(member1.Top, member1Top);
        Console.WriteLine("粘贴进组合通过");

        // 转为图片：原旋转外框位置与尺寸重建，类型变为图片。
        dynamic original = slide.Shapes.AddShape(1, 620f, 60f, 100f, 50f);
        object convertSelection = slide.Shapes.Range(new object[] { original.Name });
        Run("ConvertToPicture", application, convertSelection, slide);
        dynamic converted = null;
        for (int i = 1; i <= slide.Shapes.Count; i++)
        {
            dynamic shape = slide.Shapes[i];
            if (shape.Type == 13 && Math.Abs(shape.Left - 620) < 0.05 && Math.Abs(shape.Top - 60) < 0.05)
                converted = shape;
        }
        if (converted == null) throw new Exception("转图片后位置未保留");
        Near(converted.Width, 100);
        Near(converted.Height, 50);

        // 铺满页面：形状铺满整页，按 PictureWidth 裁剪露出中心。
        Run("FillSlideWithPicture", slide.Shapes.Range(new object[] { converted.Name }), page);
        Near(converted.Left, 0);
        Near(converted.Top, 0);
        Near(converted.Width, 800);
        Near(converted.Height, 600);
        Near(converted.PictureFormat.Crop.PictureWidth, 1200);
        Near(converted.PictureFormat.Crop.PictureHeight, 600);
        Console.WriteLine("转图片与铺满页面通过");

        // 组合对象。
        dynamic s1 = slide.Shapes.AddShape(1, 660f, 360f, 30f, 30f);
        dynamic s2 = slide.Shapes.AddShape(1, 700f, 360f, 30f, 30f);
        dynamic grouped = Run("GroupSelected", application,
            slide.Shapes.Range(new object[] { s1.Name, s2.Name }));
        if (grouped.Type != 6 || grouped.GroupItems.Count != 2) throw new Exception("组合对象结果不符");
        Console.WriteLine("组合对象通过");

        // 图形效果：聚光、放大副本、半透明填充、移除效果。
        dynamic subject = slide.Shapes.AddShape(1, 40f, 480f, 80f, 40f);
        object subjectSelection = slide.Shapes.Range(new object[] { subject.Name });
        Run("ApplyEffect", application, subjectSelection, EffectAction.Spotlight, page);
        Near(CountTagged(slide, "PresPioEffect"), 2);
        dynamic veil = FirstTagged(slide, "PresPioEffect");
        Near(veil.Left, 0);
        Near(veil.Width, 800);
        Near(veil.Height, 600);
        Run("ApplyEffect", application, subjectSelection, EffectAction.Magnify, page);
        Near(CountTagged(slide, "PresPioEffect"), 3);
        if (!AnyTagged((object)slide, "PresPioEffect", shape => shape.Width > 80.5 && shape.Height > 40.5))
            throw new Exception("放大副本尺寸不符");
        Run("ApplyEffect", application, subjectSelection, EffectAction.Translucent, page);
        Near(subject.Fill.Transparency, 0.5);
        Run("ApplyEffect", application, subjectSelection, EffectAction.Remove, page);
        Near(CountTagged(slide, "PresPioEffect"), 0);
        Console.WriteLine("聚光、放大、透明与移除通过");

        // 背景模糊：图片副本铺满整页、柔化边缘并置底。
        string blurPng = Path.Combine(folder, "blur.png");
        using (var bitmap = new System.Drawing.Bitmap(200, 100))
            bitmap.Save(blurPng, System.Drawing.Imaging.ImageFormat.Png);
        dynamic blurPic = slide.Shapes.AddPicture(blurPng, 0, -1, 100f, 400f, 200f, 100f);
        Run("ApplyEffect", application, slide.Shapes.Range(new object[] { blurPic.Name }),
            EffectAction.BackdropBlur, page);
        Near(CountTagged(slide, "PresPioEffect"), 1);
        dynamic backdrop = FirstTagged(slide, "PresPioEffect");
        Near(backdrop.Width, 1200);
        Near(backdrop.Height, 600);
        Near(backdrop.SoftEdge.Radius, 30);
        Run("ApplyEffect", application, slide.Shapes.Range(new object[] { blurPic.Name }),
            EffectAction.Remove, page);
        Near(CountTagged(slide, "PresPioEffect"), 0);
        File.Delete(blurPng);
        Console.WriteLine("背景模糊通过");
    }

    private static bool HasTag(dynamic shape, string tag)
    {
        for (int t = 1; t <= shape.Tags.Count; t++)
            if (string.Equals((string)shape.Tags.Name(t), tag, StringComparison.OrdinalIgnoreCase))
                return true;
        return false;
    }

    private static int CountTagged(dynamic slide, string tag)
    {
        int count = 0;
        for (int i = 1; i <= slide.Shapes.Count; i++)
            if (HasTag(slide.Shapes[i], tag)) count++;
        return count;
    }

    private static dynamic FirstTagged(dynamic slide, string tag)
    {
        for (int i = 1; i <= slide.Shapes.Count; i++)
            if (HasTag(slide.Shapes[i], tag)) return slide.Shapes[i];
        throw new Exception("未找到标记形状");
    }

    private static bool AnyTagged(dynamic slide, string tag, Func<dynamic, bool> predicate)
    {
        for (int i = 1; i <= slide.Shapes.Count; i++)
            if (HasTag(slide.Shapes[i], tag) && predicate(slide.Shapes[i])) return true;
        return false;
    }

    private static int CountHighlights(dynamic slide) => CountTagged(slide, "PresPioHighlight");

    private static dynamic FirstHighlight(dynamic slide) => FirstTagged(slide, "PresPioHighlight");
}
