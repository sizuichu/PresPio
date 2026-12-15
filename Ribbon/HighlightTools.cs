using System;
using System.Collections.Generic;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    internal enum HighlightAction { Bullets, Remove }

    public partial class MyRibbon
    {
        // HighlightLab（迁移清单「待开发」项）：为每段文字生成强调背景矩形并置于文字下方。
        // 矩形带 Tag 标识，移除时只删除本插件生成的部分，原文字、字体与手工标色不受影响。
        private const string HighlightTag = "PresPioHighlight";
        private const int HighlightColor = 0xFFFF; // 黄色 RGB(255,255,0)，COM 内 BGR 打包同值

        private RibbonNode CreateHighlightMenu() => ToolMenu<HighlightAction>("highlight", "文字强调",
            "TextHighlightColorPicker", mode => HighlightText(app, SelectedObjects(), mode),
            (HighlightAction.Bullets, "强调项目符号", "为所选对象中每一段文字生成黄色背景矩形，置于文字下方。重复执行不叠加。"),
            (HighlightAction.Remove, "移除强调", "删除当前页所有本插件生成的强调背景，保留原文字与手工标色。"));

        internal static void HighlightText(PPT.Application application, PPT.ShapeRange range, HighlightAction mode)
        {
            dynamic slide = range[1].Parent;
            if (mode == HighlightAction.Remove)
            {
                var doomed = new List<PPT.Shape>();
                for (int i = 1; i <= slide.Shapes.Count; i++)
                {
                    PPT.Shape shape = slide.Shapes[i];
                    if (HasHighlightTag(shape)) doomed.Add(shape);
                }
                if (doomed.Count == 0) throw new ArgumentException("当前页没有本插件生成的强调背景。");
                application.StartNewUndoEntry();
                foreach (var shape in doomed) shape.Delete();
                return;
            }

            // 先清掉旧矩形再重建，保证重复执行不叠加。
            application.StartNewUndoEntry();
            for (int i = slide.Shapes.Count; i >= 1; i--)
            {
                PPT.Shape shape = slide.Shapes[i];
                if (HasHighlightTag(shape)) shape.Delete();
            }
            var created = new List<PPT.Shape>();
            try
            {
                for (int i = 1; i <= range.Count; i++)
                {
                    var shape = range[i];
                    if (shape.HasTextFrame != MsoTriState.msoTrue ||
                        shape.TextFrame.HasText != MsoTriState.msoTrue) continue;
                    var text = shape.TextFrame.TextRange;
                    for (int p = 1; p <= text.Paragraphs().Count; p++)
                    {
                        var para = text.Paragraphs(p);
                        if (string.IsNullOrWhiteSpace(para.Text)) continue;
                        double left = para.BoundLeft, top = para.BoundTop;
                        double width = para.BoundWidth, height = para.BoundHeight;
                        if (width <= 0 || height <= 0) continue;
                        var rect = slide.Shapes.AddShape(MsoAutoShapeType.msoShapeRectangle,
                            (float)left, (float)top, (float)width, (float)height);
                        rect.Fill.Solid();
                        rect.Fill.ForeColor.RGB = HighlightColor;
                        rect.Line.Visible = MsoTriState.msoFalse;
                        rect.Tags.Add(HighlightTag, shape.Id.ToString());
                        MoveBehind(rect, shape);
                        created.Add(rect);
                    }
                }
            }
            catch
            {
                foreach (var rect in created) { try { rect.Delete(); } catch { } }
                throw;
            }
            if (created.Count == 0) throw new ArgumentException("所选对象中没有带文字的形状。");
        }

        // PowerPoint 的 Tags API 会把标签名统一转为大写存储，比较必须忽略大小写。
        private static bool HasHighlightTag(PPT.Shape shape)
        {
            var tags = shape.Tags;
            for (int i = 1; i <= tags.Count; i++)
                if (string.Equals(tags.Name(i), HighlightTag, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static void MoveBehind(PPT.Shape rect, PPT.Shape owner)
        {
            for (int guard = 0; guard < 1024 && rect.ZOrderPosition > owner.ZOrderPosition; guard++)
                rect.ZOrder(MsoZOrderCmd.msoSendBackward);
        }
    }
}
