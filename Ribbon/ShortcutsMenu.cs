using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using Growl = HandyControl.Controls.Growl;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private bool materialInitialized;

        // ShortcutsLab（迁移清单）：在形状与图片的右键菜单中复用及新增命令。
        private void CreateContextMenus()
        {
            var shape = new RibbonNode("contextMenu") { Name = "ContextMenuShape" };
            var picture = new RibbonNode("contextMenu") { Name = "ContextMenuPicture" };
            void Add(RibbonNode menu, string id, string label, Action action)
            {
                var button = new RibbonNode("Button") { Name = id, Label = label };
                button.Click += (_, _) =>
                {
                    try { action(); }
                    catch (Exception ex) { MessageBox.Show(ex.Message, label); }
                };
                menu.Items.Add(button);
            }
            PPT.ShapeRange Selection() => SelectedObjects();
            PPT.Slide ActiveSlide() => app.ActiveWindow.View.Slide as PPT.Slide
                ?? throw new ArgumentException("请切换到普通幻灯片视图。");
            Add(shape, "ctxShapeWidth", "同宽", () =>
                ResizeShapes(app, Selection(), PageSize(), SizeAction.Width, shapeAnchor));
            Add(shape, "ctxShapeHeight", "同高", () =>
                ResizeShapes(app, Selection(), PageSize(), SizeAction.Height, shapeAnchor));
            Add(shape, "ctxShapeBoth", "同宽同高", () =>
                ResizeShapes(app, Selection(), PageSize(), SizeAction.Both, shapeAnchor));
            Add(shape, "ctxShapeSyncFill", "同步纯色填充", () =>
                Synchronize(app, Selection(), SyncAction.Fill));
            Add(shape, "ctxShapeSyncLine", "同步描边", () =>
                Synchronize(app, Selection(), SyncAction.Line));
            Add(shape, "ctxShapeToPicture", "转为图片", () =>
                ConvertToPicture(app, Selection(), ActiveSlide()));
            Add(shape, "ctxShapeGroup", "组合对象", () =>
                GroupSelected(app, Selection()));
            Add(shape, "ctxShapeFavorite", "收藏到素材库", CollectToLibrary);
            Add(shape, "ctxShapeRename", "重命名形状", () =>
                new Public_Wpf.Wpf_UnitName().Show());
            Add(picture, "ctxPictureTransparent", "去除透明边", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Transparent, shapeAnchor));
            Add(picture, "ctxPictureSlide", "裁掉画布外部分", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Slide, shapeAnchor));
            Add(picture, "ctxPictureSquare", "正方形 1∶1", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Square, shapeAnchor));
            Add(picture, "ctxPictureWide", "宽屏 16∶9", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Wide, shapeAnchor));
            Add(picture, "ctxPictureToPicture", "转为图片", () =>
                ConvertToPicture(app, Selection(), ActiveSlide()));
            Add(picture, "ctxPictureFill", "铺满页面", () =>
                FillSlideWithPicture(Selection(), PageSize()));
            ContextMenus.Add(shape);
            ContextMenus.Add(picture);
        }

        private void CollectToLibrary()
        {
            // 素材服务的 Application 提供器在素材库窗口打开时才注入，这里幂等补齐。
            if (!materialInitialized)
            {
                MaterialLibrary.MaterialCaptureService.Initialize(() => AddinState.PowerPointAddIn?.Application);
                materialInitialized = true;
            }
            MaterialLibrary.MaterialCaptureService.CollectSelection();
            Growl.SuccessGlobal("已收藏到素材库");
        }

        // 将所选形状逐一导出为 PNG 并在原旋转外框位置重建为图片，不占用剪贴板。
        internal static void ConvertToPicture(PPT.Application application, PPT.ShapeRange range, PPT.Slide slide)
        {
            application.StartNewUndoEntry();
            var frames = new List<(PPT.Shape Shape, Rect Bounds)>();
            for (int i = 1; i <= range.Count; i++)
            {
                var pose = ReadPose(range[i]);
                frames.Add((range[i], new Rect(
                    pose.Center.X - pose.HalfSpan(true), pose.Center.Y - pose.HalfSpan(false),
                    pose.HalfSpan(true) * 2, pose.HalfSpan(false) * 2)));
            }
            foreach (var (shape, bounds) in frames)
            {
                string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".png");
                try
                {
                    shape.Export(path, PPT.PpShapeFormat.ppShapeFormatPNG);
                    var picture = slide.Shapes.AddPicture(path, MsoTriState.msoFalse, MsoTriState.msoTrue,
                        (float)bounds.Left, (float)bounds.Top, (float)bounds.Width, (float)bounds.Height);
                    picture.Rotation = 0f;
                }
                finally { File.Delete(path); }
                shape.Delete();
            }
        }

        internal static PPT.Shape GroupSelected(PPT.Application application, PPT.ShapeRange range)
        {
            if (range.Count < 2) throw new ArgumentException("请至少选择两个对象再组合。");
            application.StartNewUndoEntry();
            return range.Group();
        }

        // 将所选图片等比铺满整页并居中裁剪，复用智能裁剪的 PictureFrame 引擎。
        internal static void FillSlideWithPicture(PPT.ShapeRange range, Size page)
        {
            if (range.Count != 1) throw new ArgumentException("请选择一张图片。");
            PictureFrame.Read(range[1]).Cover(new Rect(page), ShapeAnchor.Center).Write(range[1]);
        }
    }
}
