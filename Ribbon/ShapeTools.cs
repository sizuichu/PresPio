using System;
using System.Linq;
using System.Windows;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private ShapeAnchor shapeAnchor = ShapeAnchor.Center;

        private RibbonNode AnchorMenu(string prefix)
        {
            var menu = new RibbonNode("Menu") { Name = prefix + "Anchor", Label = "固定锚点" };
            string[] labels = ["左上", "上中", "右上", "左中", "中心", "右中", "左下", "下中", "右下"];
            foreach (var value in Enum.GetValues<ShapeAnchor>())
            {
                var item = new RibbonNode("CheckBox")
                {
                    Name = prefix + "Anchor" + value, Label = labels[(int)value], Checked = shapeAnchor == value
                };
                item.Click += (_, _) =>
                {
                    shapeAnchor = value;
                    foreach (var option in Enum.GetValues<ShapeAnchor>())
                        foreach (var key in new[] { "sizeAnchor", "cropAnchor" })
                            Nodes[key + option].Checked = option == value;
                };
                menu.Items.Add(item);
            }
            return menu;
        }

        private RibbonNode ToolMenu<T>(string prefix, string title, string icon, Action<T> execute,
            params (T Action, string Label, string Tip)[] commands) where T : Enum
        {
            var menu = new RibbonNode("Menu") { Name = prefix + "Tools", Label = title, ShowImage = true, OfficeImageId = icon };
            foreach (var command in commands)
            {
                var item = new RibbonNode("Button")
                {
                    Name = prefix + command.Action, Label = command.Label, ScreenTip = command.Label, SuperTip = command.Tip
                };
                item.Click += (_, _) =>
                {
                    try
                    {
                        if (app.Windows.Count == 0) throw new ArgumentException("请先打开演示文稿。");
                        execute(command.Action);
                    }
                    catch (Exception ex) { MessageBox.Show(ex.Message, title); }
                };
                menu.Items.Add(item);
            }
            return menu;
        }

        private RibbonNode CreateSizeMenu()
        {
            var menu = ToolMenu<SizeAction>("size", "尺寸增强", "SizeAndPositionWindow", mode =>
                ResizeShapes(app, SelectedObjects(), PageSize(), mode, shapeAnchor),
                (SizeAction.Width, "同宽", "匹配第一个对象的实际宽度。"),
                (SizeAction.Height, "同高", "匹配第一个对象的实际高度。"),
                (SizeAction.Both, "同宽同高", "同时匹配第一个对象的实际宽度和高度。"),
                (SizeAction.VisualWidth, "等比匹配外框宽度", "按旋转后外框宽度等比例缩放。"),
                (SizeAction.VisualHeight, "等比匹配外框高度", "按旋转后外框高度等比例缩放。"),
                (SizeAction.PageWidth, "等比适配页宽", "将每个对象等比缩放到页面宽度。"),
                (SizeAction.PageHeight, "等比适配页高", "将每个对象等比缩放到页面高度。"),
                (SizeAction.Fit, "完整适配页面", "将每个对象等比缩放并居中，完整显示。"));
            menu.Items.Add(AnchorMenu("size"));
            return menu;
        }

        private RibbonNode CreateCropMenu()
        {
            var menu = ToolMenu<CropAction>("crop", "智能裁剪", "PictureCrop", mode =>
                CropPictures(app, SelectedObjects(), PageSize(), mode, shapeAnchor),
                (CropAction.Square, "正方形 1∶1", "保留指定锚点处的最大正方形。"),
                (CropAction.Wide, "宽屏 16∶9", "按锚点裁成横向宽屏。"),
                (CropAction.Classic, "标准 4∶3", "按锚点裁成标准画幅。"),
                (CropAction.Portrait, "竖屏 9∶16", "按锚点裁成竖幅。"),
                (CropAction.Same, "裁成首张尺寸", "等比放大或缩小后，按锚点裁成第一张图片的尺寸。"),
                (CropAction.Slide, "裁掉画布外部分", "只保留图片与当前幻灯片相交的区域。"),
                (CropAction.Transparent, "去除透明边", "按可见像素边界裁剪，保留原图片的编辑能力。"));
            menu.Items.Add(AnchorMenu("crop"));
            return menu;
        }

        private RibbonNode CreatePasteMenu() => ToolMenu<PasteAction>("paste", "增强粘贴", "Paste", PasteOnSlide,
            (PasteAction.Fit, "完整适配粘贴", "保留对象格式，等比缩放并居中。多个对象会组合。"),
            (PasteAction.Fill, "铺满粘贴为图片", "将剪贴板内容以 PNG 粘贴，等比铺满并居中裁剪。"),
            (PasteAction.InPlace, "原位粘贴", "将剪贴板内容粘贴到鼠标光标所在位置，保持原始尺寸。光标在页面外时粘贴到最近的页内位置。"),
            (PasteAction.Replace, "替换选中对象", "将所选对象替换为剪贴板内容，等比适配原选区包围盒并居中。剪贴板不含形状时原对象保留。"),
            (PasteAction.IntoGroup, "粘贴进组合", "先整体选中一个组合，再把剪贴板内容并入该组合，保持组合可编辑。"));

        private RibbonNode CreateSyncMenu() => ToolMenu<SyncAction>("sync", "格式同步", "FormatPainter", mode =>
            Synchronize(app, SelectedObjects(), mode),
            (SyncAction.Fill, "同步纯色填充", "同步第一个对象的纯色、透明度或无填充状态。"),
            (SyncAction.Line, "同步描边", "同步线色、粗细、虚线、透明度和显隐。"),
            (SyncAction.Font, "同步字体", "以首个对象的第一个字符为样本，同步字体、字号、粗斜体和颜色。"),
            (SyncAction.Shadow, "同步阴影", "同步阴影显隐、颜色、偏移、模糊和透明度。"),
            (SyncAction.Rotation, "同步角度", "将其他对象转到第一个对象的角度。"));

        private PPT.ShapeRange SelectedObjects()
        {
            var selection = app.ActiveWindow.Selection;
            if (selection.Type != PPT.PpSelectionType.ppSelectionShapes || selection.HasChildShapeRange)
                throw new ArgumentException("请在幻灯片中选择对象，组合请整体选中。");
            return selection.ShapeRange;
        }

        private Size PageSize()
        {
            var page = app.ActivePresentation.PageSetup;
            return new Size(page.SlideWidth, page.SlideHeight);
        }

        private static void SetPose(PPT.Shape shape, ShapePose target)
        {
            var locked = shape.LockAspectRatio;
            try
            {
                shape.LockAspectRatio = MsoTriState.msoFalse;
                shape.Width = (float)target.Width;
                shape.Height = (float)target.Height;
                shape.Left = (float)(target.Center.X - target.Width / 2);
                shape.Top = (float)(target.Center.Y - target.Height / 2);
            }
            finally { shape.LockAspectRatio = locked; }
        }

        internal static void ResizeShapes(PPT.Application application, PPT.ShapeRange range, Size page,
            SizeAction mode, ShapeAnchor anchor)
        {
            bool match = mode is not (SizeAction.Fit or SizeAction.PageHeight or SizeAction.PageWidth);
            if (match && range.Count < 2) throw new ArgumentException("请先选参照对象，再选需要调整的对象。");
            var reference = ReadPose(range[1]);
            var edits = Enumerable.Range(1, range.Count).Skip(match ? 1 : 0).Select(i =>
            {
                var shape = range[i];
                var before = ReadPose(shape);
                var after = ShapeLayout.Resize(before, reference, page, mode, anchor);
                return new Edit(() => SetPose(shape, after), () => SetPose(shape, before));
            }).ToArray();
            CommitEdits(application, edits);
        }

        private record Edit(Action Apply, Action Restore);

        private static void CommitEdits(PPT.Application application, Edit[] edits)
        {
            if (edits.Length == 0) return;
            application.StartNewUndoEntry();
            int index = 0;
            try
            {
                for (; index < edits.Length; index++) edits[index].Apply();
            }
            catch (Exception error)
            {
                bool restored = true;
                for (; index >= 0; index--)
                {
                    try { edits[index].Restore(); }
                    catch { restored = false; }
                }
                if (!restored) throw new InvalidOperationException("部分对象无法恢复，请在 PowerPoint 中撤销。", error);
                throw;
            }
        }
    }
}
