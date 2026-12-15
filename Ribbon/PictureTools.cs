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
            switch (mode)
            {
                case PasteAction.InPlace:
                {
                    // 组合被选中时普通粘贴会并入组合，先取消选区保证粘贴落在页面上。
                    var window = app.ActiveWindow;
                    if (window.Selection.Type == PPT.PpSelectionType.ppSelectionShapes)
                        window.Selection.Unselect();
                    app.StartNewUndoEntry();
                    PlaceAtPoint(slide.Shapes.Paste(), CursorPoint(window, PageSize())).Select();
                    return;
                }
                case PasteAction.Replace:
                    ReplaceWithClipboard(app, SelectedObjects(), slide).Select();
                    return;
                case PasteAction.IntoGroup:
                {
                    var selection = app.ActiveWindow.Selection;
                    if (selection.Type != PPT.PpSelectionType.ppSelectionShapes || selection.HasChildShapeRange ||
                        selection.ShapeRange.Count != 1 || selection.ShapeRange[1].Type != MsoShapeType.msoGroup)
                        throw new ArgumentException("请先在幻灯片上整体选中一个组合，再执行粘贴进组合。");
                    app.StartNewUndoEntry();
                    MergeIntoGroup(selection.ShapeRange[1], slide.Shapes.Paste()).Select();
                    return;
                }
            }
            var page = PageSize();
            app.StartNewUndoEntry();
            var pasted = mode == PasteAction.Fit ? slide.Shapes.Paste() :
                slide.Shapes.PasteSpecial(PPT.PpPasteDataType.ppPastePNG);
            PlacePasted(pasted, page, mode).Select();
        }

        internal static PPT.Shape ReplaceWithClipboard(PPT.Application application, PPT.ShapeRange range, PPT.Slide slide)
        {
            // 目标区域取全部所选对象旋转后外框的包围盒。
            double left = double.MaxValue, top = double.MaxValue, right = double.MinValue, bottom = double.MinValue;
            for (int i = 1; i <= range.Count; i++)
            {
                var pose = ReadPose(range[i]);
                left = Math.Min(left, pose.Center.X - pose.HalfSpan(true));
                right = Math.Max(right, pose.Center.X + pose.HalfSpan(true));
                top = Math.Min(top, pose.Center.Y - pose.HalfSpan(false));
                bottom = Math.Max(bottom, pose.Center.Y + pose.HalfSpan(false));
            }
            if (right <= left || bottom <= top) throw new ArgumentException("选区没有可替换的范围。");
            try
            {
                // 组合被选中时普通粘贴会并入组合，先取消选区；无窗口宿主下跳过。
                var selection = application.ActiveWindow.Selection;
                if (selection.Type == PPT.PpSelectionType.ppSelectionShapes) selection.Unselect();
            }
            catch { }
            application.StartNewUndoEntry();
            // 剪贴板不含形状时 Paste 在此抛出，原对象尚未删除。
            var pasted = slide.Shapes.Paste();
            var shape = FitInto(pasted, new Rect(left, top, right - left, bottom - top));
            for (int i = range.Count; i >= 1; i--) range[i].Delete();
            return shape;
        }

        internal static PPT.Shape FitInto(PPT.ShapeRange pasted, Rect target)
        {
            PPT.Shape shape = null;
            try
            {
                shape = pasted.Count == 1 ? pasted[1] : pasted.Group();
                var pose = ReadPose(shape);
                double scale = Math.Min(target.Width / (pose.HalfSpan(true) * 2),
                    target.Height / (pose.HalfSpan(false) * 2));
                if (!double.IsFinite(scale) || scale <= 0) throw new ArgumentException("替换内容尺寸无效。");
                SetPose(shape, pose with
                {
                    Width = pose.Width * scale,
                    Height = pose.Height * scale,
                    Center = new Point(target.X + target.Width / 2, target.Y + target.Height / 2)
                });
                return shape;
            }
            catch
            {
                if (shape != null) shape.Delete();
                else pasted.Delete();
                throw;
            }
        }

        internal static PPT.Shape MergeIntoGroup(PPT.Shape group, PPT.ShapeRange pasted)
        {
            dynamic parent = null;
            try { parent = pasted[1].ParentGroup; }
            catch { }
            // 新版 PowerPoint 会把粘贴内容直接并入选中的组合。
            if (parent != null && parent.Id == group.Id) return group;

            // 其余版本：解散原组合，把原成员与粘贴内容重新编组，保持组合可编辑。
            dynamic slide = group.Parent;
            try
            {
                var members = group.Ungroup();
                var indices = new List<object>();
                for (int i = 1; i <= members.Count; i++) indices.Add(IndexById(slide, members[i].Id));
                for (int i = 1; i <= pasted.Count; i++) indices.Add(IndexById(slide, pasted[i].Id));
                return slide.Shapes.Range(indices.ToArray()).Group();
            }
            catch (Exception error)
            {
                throw new InvalidOperationException("重新编组失败，请在 PowerPoint 中撤销本次操作。", error);
            }
        }

        private static int IndexById(dynamic slide, int id)
        {
            for (int i = 1; i <= slide.Shapes.Count; i++)
                if (slide.Shapes[i].Id == id) return i;
            throw new InvalidOperationException("形状在重新编组时丢失。");
        }

        private static Point CursorPoint(PPT.DocumentWindow window, Size page)
        {
            // 用 100pt 对应的屏幕像素差求缩放比，避免依赖系统 DPI；光标在页面外时收敛到页内。
            double scale = (window.PointsToScreenPixelsX(100) - window.PointsToScreenPixelsX(0)) / 100d;
            double x = (System.Windows.Forms.Cursor.Position.X - window.PointsToScreenPixelsX(0)) / scale;
            double y = (System.Windows.Forms.Cursor.Position.Y - window.PointsToScreenPixelsY(0)) / scale;
            return new Point(Math.Min(Math.Max(x, 0), page.Width), Math.Min(Math.Max(y, 0), page.Height));
        }

        internal static PPT.Shape PlaceAtPoint(PPT.ShapeRange pasted, Point point)
        {
            PPT.Shape shape = null;
            try
            {
                shape = pasted.Count == 1 ? pasted[1] : pasted.Group();
                var pose = ReadPose(shape);
                SetPose(shape, pose with { Center = point });
                return shape;
            }
            catch
            {
                if (shape != null) shape.Delete();
                else pasted.Delete();
                throw;
            }
        }

        internal static PPT.Shape PlacePasted(PPT.ShapeRange pasted, Size page, PasteAction mode)
        {
            PPT.Shape shape = null;
            try
            {
                shape = pasted.Count == 1 ? pasted[1] : pasted.Group();
                switch (mode)
                {
                    case PasteAction.Fill:
                        PictureFrame.Read(shape).Cover(new Rect(page), ShapeAnchor.Center).Write(shape);
                        break;
                    case PasteAction.Fit:
                        SetPose(shape, ShapeLayout.Resize(ReadPose(shape), default, page, SizeAction.Fit, ShapeAnchor.Center));
                        break;
                    default:
                        throw new ArgumentOutOfRangeException(nameof(mode));
                }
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
