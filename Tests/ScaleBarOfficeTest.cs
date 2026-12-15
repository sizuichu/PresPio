using System;
using System.IO;
using System.Reflection;
using PresPio;

internal static class ScaleBarOfficeTest
{
    internal static void Run()
    {
        if (System.Diagnostics.Process.GetProcessesByName("POWERPNT").Length != 0)
            throw new InvalidOperationException("请先关闭 PowerPoint 后运行独立宿主测试。");
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".png");
        dynamic app = null, doc = null;
        try
        {
            using (var bitmap = new System.Drawing.Bitmap(200, 150))
                bitmap.Save(path, System.Drawing.Imaging.ImageFormat.Png);
            app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application", true));
            doc = app.Presentations.Add(0);
            dynamic slide = doc.Slides.Add(1, 12);
            dynamic pic = slide.Shapes.AddPicture(path, 0, -1, 30f, 30f, 200f, 150f);
            var draw = typeof(MyRibbon).GetMethod("DrawScaleBar", BindingFlags.Static | BindingFlags.NonPublic);
            foreach (bool vertical in new[] { false, true })
            {
                draw.Invoke(null, new object[] { slide, pic, 20f, vertical, 0, 10d });
                dynamic group = slide.Shapes[slide.Shapes.Count];
                dynamic line = group.GroupItems[1];
                float length = vertical ? line.Height : line.Width;
                if (Math.Abs(length - 20) > 0.02 || group.GroupItems.Count != 2 ||
                    group.GroupItems[2].TextFrame.TextRange.Text != "10 μm" || pic.Width != 200)
                    throw new Exception("实际比例尺尺寸、文字或原图有误");
            }
            Console.WriteLine("PowerPoint 横向和纵向比例尺均为 20 pt，标签与原图正确");
        }
        finally
        {
            try { if (doc != null) { doc.Saved = -1; doc.Close(); } }
            finally
            {
                if (app != null && app.Presentations.Count == 0) app.Quit();
                File.Delete(path);
            }
        }
    }
}
