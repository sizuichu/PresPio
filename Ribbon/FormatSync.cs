using System;
using System.Linq;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        internal static void Synchronize(PPT.Application application, PPT.ShapeRange range, SyncAction mode)
        {
            if (range.Count < 2) throw new ArgumentException("请先选择格式来源，再选择目标对象。");
            var source = range[1];
            var edits = Enumerable.Range(2, range.Count - 1).Select(i =>
            {
                var target = range[i];
                return new Edit(CaptureStyle(source, target, mode), CaptureStyle(target, target, mode));
            }).ToArray();
            CommitEdits(application, edits);
        }

        private static Action CaptureStyle(PPT.Shape sample, PPT.Shape target, SyncAction mode)
        {
            if (sample.Type == MsoShapeType.msoGroup)
                throw new ArgumentException("请先选择独立对象。");
            switch (mode)
            {
                case SyncAction.Rotation:
                    float angle = sample.Rotation;
                    return () => target.Rotation = angle;

                case SyncAction.Fill:
                    var fill = sample.Fill;
                    if (fill.Visible == MsoTriState.msoFalse) return () => target.Fill.Visible = MsoTriState.msoFalse;
                    if (fill.Type != MsoFillType.msoFillSolid)
                        throw new ArgumentException("纯色同步仅适用于纯色或无填充的对象。");
                    int color = fill.ForeColor.RGB;
                    float transparency = fill.Transparency;
                    return () =>
                    {
                        var dest = target.Fill;
                        dest.Visible = MsoTriState.msoTrue;
                        dest.Solid();
                        dest.ForeColor.RGB = color;
                        dest.Transparency = transparency;
                    };

                case SyncAction.Line:
                    var line = sample.Line;
                    if (line.Visible == MsoTriState.msoFalse) return () => target.Line.Visible = MsoTriState.msoFalse;
                    int stroke = line.ForeColor.RGB;
                    float weight = line.Weight, alpha = line.Transparency;
                    var dash = line.DashStyle;
                    return () =>
                    {
                        var dest = target.Line;
                        dest.Visible = MsoTriState.msoTrue;
                        dest.ForeColor.RGB = stroke;
                        dest.Weight = weight;
                        dest.Transparency = alpha;
                        dest.DashStyle = dash;
                    };

                case SyncAction.Font:
                    if (sample.HasTextFrame != MsoTriState.msoTrue || sample.TextFrame.HasText != MsoTriState.msoTrue)
                        throw new ArgumentException("同步字体需要所有对象都含有文字。");
                    var font = sample.TextFrame.TextRange.Characters(1, 1).Font;
                    string latin = font.Name, asian = font.NameFarEast;
                    float size = font.Size;
                    var bold = font.Bold;
                    var italic = font.Italic;
                    int textColor = font.Color.RGB;
                    return () =>
                    {
                        var dest = target.TextFrame.TextRange.Font;
                        dest.Name = latin;
                        if (!string.IsNullOrEmpty(asian)) dest.NameFarEast = asian;
                        dest.Size = size;
                        dest.Bold = bold;
                        dest.Italic = italic;
                        dest.Color.RGB = textColor;
                    };

                case SyncAction.Shadow:
                    var shadow = sample.Shadow;
                    if (shadow.Visible == MsoTriState.msoFalse) return () => target.Shadow.Visible = MsoTriState.msoFalse;
                    var type = shadow.Type;
                    int shade = shadow.ForeColor.RGB;
                    float x = shadow.OffsetX, y = shadow.OffsetY, blur = shadow.Blur, opacity = shadow.Transparency;
                    return () =>
                    {
                        if (type != MsoShadowType.msoShadowMixed) target.Shadow.Type = type;
                        target.Shadow.Visible = MsoTriState.msoTrue;
                        target.Shadow.ForeColor.RGB = shade;
                        target.Shadow.Blur = blur;
                        target.Shadow.Transparency = opacity;
                        // 每次写入后重新读取 PowerPoint 当前的阴影对象。
                        target.Shadow.OffsetX = x;
                        target.Shadow.OffsetY = y;
                    };
                default: throw new ArgumentOutOfRangeException(nameof(mode));
            }
        }
    }
}
