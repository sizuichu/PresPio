using System;
using System.Windows;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private void InsertScaleBar(object sender, EventArgs e)
        {
            try
            {
                var app = AddinState.PowerPointAddIn.Application;
                var selection = app.Windows.Count > 0 ? app.ActiveWindow.Selection : null;
                if (selection == null || selection.Type != PPT.PpSelectionType.ppSelectionShapes ||
                    selection.HasChildShapeRange || selection.ShapeRange.Count != 1)
                {
                    MessageBox.Show("请在幻灯片上选择一张图片。", "科研比例尺");
                    return;
                }
                var picture = selection.ShapeRange[1];
                if ((picture.Type != MsoShapeType.msoPicture && picture.Type != MsoShapeType.msoLinkedPicture) ||
                    Math.Abs(picture.Rotation % 360) > 0.001)
                {
                    MessageBox.Show("请选择一张未旋转的普通图片或链接图片。", "科研比例尺");
                    return;
                }
                var slide = (PPT.Slide)app.ActiveWindow.View.Slide;
                var dialog = new ScaleBarWindow(picture.Width, picture.Height);
                if (dialog.ShowDialog() != true) return;
                app.StartNewUndoEntry();
                DrawScaleBar(slide, picture, dialog.Points, dialog.Vertical, dialog.Ink, dialog.Micrometers);
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "插入比例尺失败"); }
        }

        internal static void DrawScaleBar(PPT.Slide slide, PPT.Shape picture, float points,
            bool vertical, int ink, double micrometers)
        {
            PPT.Shape bar = null, label = null;
            try
            {
                float inset = Math.Min(6, Math.Min(picture.Width, picture.Height) / 4);
                float right = picture.Left + picture.Width;
                float bottom = picture.Top + picture.Height;
                float x = right - (vertical ? inset : Math.Min(inset, picture.Width - points));
                float y = bottom - (vertical ? Math.Min(inset, picture.Height - points) : inset);
                bar = slide.Shapes.AddLine(vertical ? x : x - points, vertical ? y - points : y, x, y);
                bar.Line.ForeColor.RGB = ink;
                bar.Line.Weight = 2;
                label = slide.Shapes.AddTextbox(MsoTextOrientation.msoTextOrientationHorizontal, x, y, 1, 1);
                var frame = label.TextFrame;
                frame.WordWrap = MsoTriState.msoFalse;
                frame.MarginTop = frame.MarginBottom = frame.MarginLeft = frame.MarginRight = 0;
                frame.TextRange.Text = $"{micrometers:G} μm";
                frame.TextRange.Font.Size = 11;
                frame.TextRange.Font.Color.RGB = ink;
                frame.AutoSize = PPT.PpAutoSize.ppAutoSizeShapeToFitText;
                label.Left = x - label.Width - (vertical ? 3 : 0);
                label.Top = y - label.Height - (vertical ? 0 : 2);
                slide.Shapes.Range(new object[] { bar.Name, label.Name }).Group();
            }
            catch
            {
                try { label?.Delete(); } finally { bar?.Delete(); }
                throw;
            }
        }
    }
}
