using System;
using System.Windows;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        // ShortcutsLab（迁移清单「可复用」项）：在形状与图片的右键菜单中复用现有命令。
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
            Add(picture, "ctxPictureTransparent", "去除透明边", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Transparent, shapeAnchor));
            Add(picture, "ctxPictureSlide", "裁掉画布外部分", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Slide, shapeAnchor));
            Add(picture, "ctxPictureSquare", "正方形 1∶1", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Square, shapeAnchor));
            Add(picture, "ctxPictureWide", "宽屏 16∶9", () =>
                CropPictures(app, Selection(), PageSize(), CropAction.Wide, shapeAnchor));
            ContextMenus.Add(shape);
            ContextMenus.Add(picture);
        }
    }
}
