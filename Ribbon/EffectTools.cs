using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    internal enum EffectAction { Spotlight, BackdropBlur, Magnify, Translucent, Remove }

    public partial class MyRibbon
    {
        // EffectsLab（迁移清单「可复用」项）：聚光、背景模糊、放大副本、半透明填充与效果清理。
        // 副本类效果统一打 Tag，便于「移除效果」一键清理且不影响用户原始对象。
        private const string EffectTag = "PresPioEffect";

        private RibbonNode CreateEffectMenu() => ToolMenu<EffectAction>("effect", "图形效果", "TextEffects", mode =>
            ApplyEffect(app, SelectedObjects(), mode, PageSize()),
            (EffectAction.Spotlight, "聚光", "全页压暗 40%，所选对象以明亮副本置顶，形成聚光效果。"),
            (EffectAction.BackdropBlur, "背景模糊", "复制所选图片放大铺满整页并柔化边缘置底，原图保持清晰。"),
            (EffectAction.Magnify, "放大副本", "生成所选对象 1.5 倍的同中心放大副本。"),
            (EffectAction.Translucent, "半透明填充", "将所选对象的填充透明度设为 50%。"),
            (EffectAction.Remove, "移除效果", "删除当前页所有本插件生成的效果副本（聚光/背景模糊/放大）。"));

        internal static void ApplyEffect(PPT.Application application, PPT.ShapeRange range, EffectAction mode, Size page)
        {
            dynamic slide = range[1].Parent;
            if (mode == EffectAction.Remove)
            {
                var doomed = new List<PPT.Shape>();
                for (int i = 1; i <= slide.Shapes.Count; i++)
                {
                    PPT.Shape shape = slide.Shapes[i];
                    if (HasEffectTag(shape)) doomed.Add(shape);
                }
                if (doomed.Count == 0) throw new ArgumentException("当前页没有本插件生成的效果副本。");
                application.StartNewUndoEntry();
                foreach (var shape in doomed) shape.Delete();
                return;
            }

            application.StartNewUndoEntry();
            if (mode == EffectAction.Spotlight)
            {
                var veil = slide.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle,
                    0f, 0f, (float)page.Width, (float)page.Height);
                veil.Fill.Solid();
                veil.Fill.ForeColor.RGB = 0;
                veil.Fill.Transparency = 0.4f;
                veil.Line.Visible = MsoTriState.msoFalse;
                veil.Tags.Add(EffectTag, "veil");
                for (int i = 1; i <= range.Count; i++)
                {
                    var bright = CloneShape(range[i]);
                    SetPose(bright, ReadPose(range[i]));
                    bright.Tags.Add(EffectTag, "spotlight");
                }
                return;
            }

            if (mode == EffectAction.BackdropBlur)
            {
                int blurred = 0;
                for (int i = 1; i <= range.Count; i++)
                {
                    if (range[i].Type is not (MsoShapeType.msoPicture or MsoShapeType.msoLinkedPicture)) continue;
                    var pose = ReadPose(range[i]);
                    var backdrop = CloneShape(range[i]);
                    double scale = Math.Max(page.Width / (pose.HalfSpan(true) * 2),
                        page.Height / (pose.HalfSpan(false) * 2));
                    SetPose(backdrop, pose with
                    {
                        Width = pose.Width * scale,
                        Height = pose.Height * scale,
                        Center = new Point(page.Width / 2, page.Height / 2)
                    });
                    backdrop.SoftEdge.Radius = 30f;
                    backdrop.ZOrder(MsoZOrderCmd.msoSendToBack);
                    backdrop.Tags.Add(EffectTag, "blur");
                    blurred++;
                }
                if (blurred == 0) throw new ArgumentException("背景模糊需要选择图片。");
                return;
            }

            if (mode == EffectAction.Magnify)
            {
                for (int i = 1; i <= range.Count; i++)
                {
                    var pose = ReadPose(range[i]);
                    var bigger = CloneShape(range[i]);
                    SetPose(bigger, pose with { Width = pose.Width * 1.5, Height = pose.Height * 1.5 });
                    bigger.Tags.Add(EffectTag, "magnify");
                }
                return;
            }

            // Translucent：半透明填充。
            int tinted = 0;
            for (int i = 1; i <= range.Count; i++)
            {
                var shape = range[i];
                if (shape.Fill.Visible != MsoTriState.msoTrue) continue;
                shape.Fill.Transparency = 0.5f;
                tinted++;
            }
            if (tinted == 0) throw new ArgumentException("所选对象没有可见填充。");
        }

        // 通过剪贴板复制形状到同页（Copy/Paste 不依赖活动窗口），
        // Shape.Duplicate() 在无窗口宿主下产生的副本不会落到页面上。
        private static PPT.Shape CloneShape(PPT.Shape shape)
        {
            shape.Copy();
            dynamic slide = shape.Parent;
            return slide.Shapes.Paste()[1];
        }

        // PowerPoint 的 Tags API 会把标签名统一转为大写存储，比较必须忽略大小写。
        private static bool HasEffectTag(PPT.Shape shape)
        {
            var tags = shape.Tags;
            for (int i = 1; i <= tags.Count; i++)
                if (string.Equals(tags.Name(i), EffectTag, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }
    }
}
