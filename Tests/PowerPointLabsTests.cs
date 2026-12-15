using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using PresPio;

internal static class PowerPointLabsTests
{
    private static void Near(double actual, double expected)
    {
        if (!double.IsFinite(actual) || Math.Abs(actual - expected) > 0.02)
            throw new Exception($"预期 {expected}，实际 {actual}");
    }

    internal static void Layout()
    {
        var anchor = new ShapePose(new Point(100, 100), 40, 20, 0);
        var left = new ShapePose(new Point(25, 30), 10, 30, 90);
        var right = new ShapePose(new Point(160, 150), 20, 20, 45);
        var row = PositionLayout.Calculate([anchor, right, left], PositionCommand.JoinRows);
        if (row[0] != anchor) throw new Exception("首选对象被移动");
        Near(row[2].Center.X, 65);
        Near(row[2].Center.Y, 30);
        Near(row[1].Center.X, 120 + 10 * Math.Sqrt(2));
        var col = PositionLayout.Calculate([anchor, right, left], PositionCommand.JoinColumnsCentered);
        Near(col[2].Center.Y, 85);
        Near(col[2].Center.X, 100);
        Near(col[1].Center.Y, 110 + 10 * Math.Sqrt(2));

        var east = anchor with { Center = new Point(140, 100) };
        var south = anchor with { Center = new Point(100, 170) };
        var radius = PositionLayout.Calculate([anchor, east, south], PositionCommand.EqualRadius);
        Near(radius[2].Center.Y, 140);
        var ring = PositionLayout.Calculate([anchor, east, south], PositionCommand.Circle);
        Near(ring[2].Center.X, 30);
        Near(ring[2].Center.Y, 100);
        var north = anchor with { Center = new Point(100, 70) };
        var arc = PositionLayout.Calculate([anchor, north, east, south], PositionCommand.Arc);
        Near(arc[3].Center.X, 100 + 70 / Math.Sqrt(2));
        Near(arc[3].Center.Y, 100 - 70 / Math.Sqrt(2));
        Near(PositionLayout.Calculate([left], PositionCommand.SnapVertical)[0].Angle, 180);
        Near(PositionLayout.Calculate([anchor with { Angle = 340 }], PositionCommand.SnapHorizontal)[0].Angle, 0);

        // 边界等距：目标间距取原间距平均值，首选对象固定。
        var spread = PositionLayout.Calculate(
            [anchor, anchor with { Center = new Point(150, 90) }, anchor with { Center = new Point(40, 110) }],
            PositionCommand.DistributeRows);
        if (spread[0] != anchor) throw new Exception("等距移动了首选对象");
        Near(spread[1].Center.X, 155);
        Near(spread[2].Center.X, 45);
        Near(spread[2].Center.Y, 110);
        var column = PositionLayout.Calculate(
            [anchor, anchor with { Center = new Point(90, 220), Width = 20, Height = 60 },
             anchor with { Center = new Point(110, 50) }],
            PositionCommand.DistributeColumns);
        Near(column[1].Center.Y, 195);
        Near(column[1].Center.X, 90);
        Near(column[2].Center.Y, 25);

        // 动态朝向：普通形状前向（+X）指向圆心，竖直符号前向（-Y）指向圆心。
        var spin = PositionLayout.Calculate([anchor, east, south with { Angle = 30 }],
            PositionCommand.Circle, true);
        Near(spin[2].Center.X, 30);
        Near(spin[2].Angle, 0);
        var spinSymbol = PositionLayout.Calculate([anchor, east, south with { Angle = 10, VerticalSymbol = true }],
            PositionCommand.Circle, true);
        Near(spinSymbol[2].Angle, 90);
        if (spin[1].Angle != 0 || spin[1].Center != east.Center) throw new Exception("起点对象被改变");

        foreach (var command in Enum.GetValues<PositionCommand>())
        {
            try { PositionLayout.Calculate([], command); throw new Exception("未拒绝空选区"); }
            catch (ArgumentException) { }
        }
        try { PositionLayout.Calculate([anchor, east, anchor], PositionCommand.EqualRadius); throw new Exception("未拒绝同心选区"); }
        catch (ArgumentException) { }
        Console.WriteLine("位置计算与无效选区检查通过");
    }

    internal static void Office()
    {
        if (System.Diagnostics.Process.GetProcessesByName("POWERPNT").Length != 0)
            throw new InvalidOperationException("请关闭 PowerPoint 后再运行宿主测试。");
        var folder = Directory.CreateTempSubdirectory("iDesk-Labs-");
        string path = Path.Combine(folder.FullName, "selected.pptx");
        dynamic app = null, doc = null, saved = null;
        try
        {
            app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application", true));
            doc = app.Presentations.Add(0);
            dynamic first = doc.Slides.Add(1, 12);
            dynamic middle = doc.Slides.Add(2, 12);
            ShapeToolsTests.Office(app, middle, folder.FullName);
            dynamic last = doc.Slides.Add(3, 12);
            last.NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text = "第三页备注";
            last.SlideShowTransition.Hidden = -1;
            dynamic anchor = first.Shapes.AddShape(1, 80f, 90f, 40f, 20f);
            dynamic second = first.Shapes.AddShape(1, 20f, 15f, 10f, 30f);
            second.Rotation = 90f;
            dynamic third = first.Shapes.AddShape(1, 150f, 140f, 20f, 20f);
            dynamic fourth = first.Shapes.AddShape(1, 160f, 180f, 30f, 20f);
            var apply = typeof(MyRibbon).GetMethod("ApplyPositionCommand", BindingFlags.Static | BindingFlags.NonPublic);
            var range = first.Shapes.Range(new object[] { 1, 2, 3, 4 });
            void Run(PositionCommand command) => apply.Invoke(null, new object[] { app, range, command, false });
            Run(PositionCommand.JoinRowsCentered);
            Near(second.Left, 60);
            Near(second.Top, 85);
            Near(third.Left, 120);
            Near(fourth.Left, 140);
            Near(anchor.Left, 80);
            Run(PositionCommand.JoinColumns);
            Run(PositionCommand.JoinColumnsCentered);
            Near(second.Left, 95);
            Run(PositionCommand.JoinRows);
            Run(PositionCommand.SnapVertical);
            Near(anchor.Rotation, 90);
            Run(PositionCommand.SnapHorizontal);
            Near(anchor.Rotation, 180);
            second.Left = 135f; second.Top = 85f;
            third.Left = 90f; third.Top = 160f;
            fourth.Left = 5f; fourth.Top = 90f;
            Run(PositionCommand.EqualRadius);
            Near(third.Top, 130);
            Run(PositionCommand.Circle);
            Near(third.Left, 70);
            Run(PositionCommand.Arc);
            Near(fourth.Left, 105);
            Near(anchor.Left, 80);
            Console.WriteLine("PowerPoint 九项位置命令通过");

            // 边界等距：目标间距取原间距平均值，首选对象保持不动。
            anchor.Left = 150f; anchor.Top = 100f;
            second.Rotation = 180f;
            second.Left = 250f; second.Top = 150f;
            third.Left = 100f; third.Top = 180f;
            fourth.Left = 350f; fourth.Top = 120f;
            Run(PositionCommand.DistributeRows);
            Near(third.Left, 70);
            Near(second.Left, 250);
            Near(fourth.Left, 320);
            Near(anchor.Left, 150);
            Console.WriteLine("横向等距通过");
            var export = typeof(MyRibbon).GetMethod("ExportSelectedSlides", BindingFlags.Static | BindingFlags.NonPublic);
            export.Invoke(null, new object[] { doc, new int[] { last.SlideID, first.SlideID }, path });
            saved = app.Presentations.Open(path, -1, 0, 0);
            if (saved.Slides.Count != 2 || doc.Slides.Count != 3 ||
                saved.Slides[1].SlideID != first.SlideID || saved.Slides[2].SlideID != last.SlideID ||
                saved.Slides[2].SlideShowTransition.Hidden != -1 ||
                !saved.Slides[2].NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text.Contains("第三页备注"))
                throw new Exception("选中页导出内容有误");
            Console.WriteLine("选中页另存通过，原文稿页数、输出顺序、隐藏状态及备注正确");
        }
        finally
        {
            if (saved != null) saved.Close();
            if (doc != null) { doc.Saved = -1; doc.Close(); }
            if (app != null && app.Presentations.Count == 0) app.Quit();
            File.Delete(path);
            folder.Delete();
        }
    }
}
