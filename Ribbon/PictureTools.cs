using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Media.Imaging;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private record PictureFrame(Rect Bounds, double ImageWidth, double ImageHeight, Point ImageCenter)
        {
            internal static PictureFrame Read(PPT.Shape picture)
            {
                if (picture.Type is not (MsoShapeType.msoPicture or MsoShapeType.msoLinkedPicture) ||
                    Math.Abs(picture.Rotation % 360) > 0.001 ||
                    picture.HorizontalFlip == MsoTriState.msoTrue || picture.VerticalFlip == MsoTriState.msoTrue)
                    throw new ArgumentException("请选择未旋转、未翻转的普通图片或链接图片。");
                var crop = picture.PictureFormat.Crop;
                var rect = new Rect(picture.Left, picture.Top, picture.Width, picture.Height);
                var center = new Point(rect.X + rect.Width / 2 + crop.PictureOffsetX,
                    rect.Y + rect.Height / 2 + crop.PictureOffsetY);
                return new PictureFrame(rect, crop.PictureWidth, crop.PictureHeight, center);
            }

            internal PictureFrame Cover(Rect target, ShapeAnchor anchor)
            {
                var pivot = ShapeLayout.AnchorFraction(anchor);
                double scale = Math.Max(target.Width / Bounds.Width, target.Height / Bounds.Height);
                var center = new Point(
                    target.X + (target.Width - Bounds.Width * scale) * pivot.X + (ImageCenter.X - Bounds.X) * scale,
                    target.Y + (target.Height - Bounds.Height * scale) * pivot.Y + (ImageCenter.Y - Bounds.Y) * scale);
                return new PictureFrame(target, ImageWidth * scale, ImageHeight * scale, center);
            }

            internal void Write(PPT.Shape picture)
            {
                var locked = picture.LockAspectRatio;
                try
                {
                    picture.LockAspectRatio = MsoTriState.msoFalse;
                    var crop = picture.PictureFormat.Crop;
                    crop.ShapeWidth = (float)Bounds.Width;
                    crop.ShapeHeight = (float)Bounds.Height;
                    crop.PictureWidth = (float)ImageWidth;
                    crop.PictureHeight = (float)ImageHeight;
                    crop.PictureOffsetX = (float)(ImageCenter.X - Bounds.X - Bounds.Width / 2);
                    crop.PictureOffsetY = (float)(ImageCenter.Y - Bounds.Y - Bounds.Height / 2);
                    picture.Left = (float)Bounds.X;
                    picture.Top = (float)Bounds.Y;
                }
                finally { picture.LockAspectRatio = locked; }
            }
        }

        private static Rect ContentBounds(PPT.Shape picture, Rect frame)
        {
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".png");
            try
            {
                picture.Export(path, PPT.PpShapeFormat.ppShapeFormatPNG);
                using var input = File.OpenRead(path);
                var image = BitmapFrame.Create(input, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad);
                return ShapeLayout.TrimAlpha(image, frame);
            }
            finally { File.Delete(path); }
        }

        internal static void CropPictures(PPT.Application application, PPT.ShapeRange range, Size page,
            CropAction mode, ShapeAnchor anchor)
        {
            bool match = mode == CropAction.Same;
            if (match && range.Count < 2) throw new ArgumentException("请先选参照图片，再选其他图片。");
            var reference = PictureFrame.Read(range[1]).Bounds;
            var edits = new List<Edit>();
            for (int i = match ? 2 : 1; i <= range.Count; i++)
            {
                var picture = range[i];
                var before = PictureFrame.Read(picture);
                var frame = before.Bounds;
                var pivot = ShapeLayout.AnchorFraction(anchor);
                var target = mode switch
                {
                    CropAction.Slide => Rect.Intersect(frame, new Rect(page)),
                    CropAction.Transparent => ContentBounds(picture, frame),
                    CropAction.Same => new Rect(frame.X + (frame.Width - reference.Width) * pivot.X,
                        frame.Y + (frame.Height - reference.Height) * pivot.Y, reference.Width, reference.Height),
                    CropAction.Wide => ShapeLayout.CropRatio(frame, 16d / 9, anchor),
                    CropAction.Classic => ShapeLayout.CropRatio(frame, 4d / 3, anchor),
                    CropAction.Portrait => ShapeLayout.CropRatio(frame, 9d / 16, anchor),
                    CropAction.Square => ShapeLayout.CropRatio(frame, 1, anchor),
                    _ => throw new ArgumentOutOfRangeException(nameof(mode))
                };
                if (target.IsEmpty || target.Width < 0.01 || target.Height < 0.01)
                    throw new ArgumentException($"图片“{picture.Name}”没有可保留的区域。");
                if (target == frame) continue;
                var after = match ? before.Cover(target, anchor) : before with { Bounds = target };
                edits.Add(new Edit(() => after.Write(picture), () => before.Write(picture)));
            }
            CommitEdits(application, edits.ToArray());
        }

        private void PasteOnSlide(PasteAction mode)
        {
            if (app.ActiveWindow.View.Slide is not PPT.Slide slide)
                throw new ArgumentException("请切换到普通幻灯片视图。");
            var page = PageSize();
            app.StartNewUndoEntry();
            var pasted = mode == PasteAction.Fit ? slide.Shapes.Paste() :
                slide.Shapes.PasteSpecial(PPT.PpPasteDataType.ppPastePNG);
            var shape = PlacePasted(pasted, page, mode);
            shape.Select();
        }

        internal static PPT.Shape PlacePasted(PPT.ShapeRange pasted, Size page, PasteAction mode)
        {
            PPT.Shape shape = null;
            try
            {
                shape = pasted.Count == 1 ? pasted[1] : pasted.Group();
                if (mode == PasteAction.Fill)
                    PictureFrame.Read(shape).Cover(new Rect(page), ShapeAnchor.Center).Write(shape);
                else
                    SetPose(shape, ShapeLayout.Resize(ReadPose(shape), default, page, SizeAction.Fit, ShapeAnchor.Center));
                return shape;
            }
            catch
            {
                if (shape != null) shape.Delete();
                else pasted.Delete();
                throw;
            }
        }
    }
}
