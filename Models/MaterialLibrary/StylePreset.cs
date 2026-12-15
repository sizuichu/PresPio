using System;
using System.Collections.Generic;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 形状样式快照（JSON 可序列化，用于收藏/应用样式）。
    /// 移植自 PPTShapeLibrary.StylePreset；序列化由 JavaScriptSerializer 改为 Newtonsoft.Json（net10 无 System.Web.Extensions）。
    /// </summary>
    public class StylePreset
    {
        public string Name { get; set; }
        public DateTime CreatedAt { get; set; }

        public int? FillType { get; set; }
        public string FillColor { get; set; }
        public double? FillTransparency { get; set; }
        public List<GradientStop> GradientStops { get; set; }
        public int? GradientAngle { get; set; }
        public int? GradientStyle { get; set; }
        public int? GradientVariant { get; set; }

        public bool? LineVisible { get; set; }
        public string LineColor { get; set; }
        public double? LineWeight { get; set; }
        public int? LineDashStyle { get; set; }
        public double? LineTransparency { get; set; }

        public bool? ShadowVisible { get; set; }
        public string ShadowColor { get; set; }
        public double? ShadowTransparency { get; set; }
        public double? ShadowBlur { get; set; }
        public double? ShadowOffsetX { get; set; }
        public double? ShadowOffsetY { get; set; }
        public double? ShadowSize { get; set; }

        public bool? ThreeDVisible { get; set; }
        public string ThreeDColor { get; set; }
        public double? ThreeDDepth { get; set; }
        public double? ThreeDContourWidth { get; set; }
        public string ThreeDContourColor { get; set; }

        public string FontName { get; set; }
        public double? FontSize { get; set; }
        public bool? FontBold { get; set; }
        public bool? FontItalic { get; set; }
        public string FontColor { get; set; }
        public int? ParagraphAlignment { get; set; }
        public int? TextVerticalAnchor { get; set; }
        public double? TextMarginLeft { get; set; }
        public double? TextMarginRight { get; set; }
        public double? TextMarginTop { get; set; }
        public double? TextMarginBottom { get; set; }
        public double? TextLineSpacing { get; set; }

        public double? Rotation { get; set; }
        public double? CornerRadius { get; set; }

        public bool? ReflectionVisible { get; set; }
        public bool? GlowVisible { get; set; }
        public string GlowColor { get; set; }
        public double? GlowRadius { get; set; }
        public bool? SoftEdgeVisible { get; set; }
        public double? SoftEdgeRadius { get; set; }
    }

    public class GradientStop
    {
        public double Position { get; set; }
        public string Color { get; set; }
        public double? Transparency { get; set; }
    }
}
