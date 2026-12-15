using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private bool faceCenter;

        private RibbonNode CreatePositionMenu()
        {
            var menu = new RibbonNode("Menu")
            {
                Name = "positionTools", Label = "位置工具", ShowImage = true, OfficeImageId = "ObjectsAlignMenu"
            };
            void Add(PositionCommand command, string label, string tip)
            {
                var button = new RibbonNode("Button")
                {
                    Name = "position" + command, Label = label, ScreenTip = label, SuperTip = tip
                };
                button.Click += (_, _) => RunPositionCommand(command);
                menu.Items.Add(button);
            }
            Add(PositionCommand.JoinRows, "横向贴靠", "首选对象固定，按左右顺序消除间隙，保留各自的高度位置。");
            Add(PositionCommand.JoinColumns, "纵向贴靠", "首选对象固定，按上下顺序消除间隙，保留各自的水平位置。");
            Add(PositionCommand.DistributeRows, "横向等距", "首选对象固定，按左边界顺序使相邻对象的外框间距相等。");
            Add(PositionCommand.DistributeColumns, "纵向等距", "首选对象固定，按上边界顺序使相邻对象的外框间距相等。");
            Add(PositionCommand.JoinRowsCentered, "横向贴靠并居中", "贴靠后，各对象中心与首选对象处于同一水平线。");
            Add(PositionCommand.JoinColumnsCentered, "纵向贴靠并居中", "贴靠后，各对象中心与首选对象处于同一竖直线。");
            Add(PositionCommand.EqualRadius, "径向对齐", "先选圆心，再选半径参照，将其他对象沿原方向移到同一圆周。");
            Add(PositionCommand.Circle, "整圆等角分布", "先选圆心，再选起点。按顺时针等角排列其余对象，保留各自半径。");
            Add(PositionCommand.Arc, "圆弧等角分布", "依次选择圆心、起点、终点和待排对象。沿顺时针圆弧等分，保留各自半径。");
            Add(PositionCommand.SnapHorizontal, "长边转水平", "将所选对象按长边转到最近的水平方向。");
            Add(PositionCommand.SnapVertical, "长边转垂直", "将所选对象按长边转到最近的垂直方向。");
            var orient = new RibbonNode("CheckBox")
            {
                Name = "positionFaceCenter", Label = "朝向圆心",
                ScreenTip = "朝向圆心", SuperTip = "开启后，径向对齐与角分布会把对象旋转到前向指向圆心：普通形状以右向为前向，箭头等竖直符号以上向为前向。",
                Checked = faceCenter
            };
            orient.Click += (sender, _) => faceCenter = ((RibbonNode)sender).Checked;
            menu.Items.Add(orient);
            return menu;
        }

        private void RunPositionCommand(PositionCommand command)
        {
            try
            {
                var selection = app.Windows.Count > 0 ? app.ActiveWindow.Selection : null;
                if (selection == null || selection.Type != PPT.PpSelectionType.ppSelectionShapes ||
                    selection.HasChildShapeRange)
                    throw new ArgumentException("请先在幻灯片上选择对象。组合请整体选中。");
                ApplyPositionCommand(app, selection.ShapeRange, command, faceCenter);
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "位置工具"); }
        }

        private static ShapePose ReadPose(PPT.Shape shape)
        {
            double width = shape.Width, height = shape.Height;
            var center = new Point(shape.Left + width / 2, shape.Top + height / 2);
            bool verticalSymbol = shape.Type == MsoShapeType.msoAutoShape &&
                shape.AutoShapeType is MsoAutoShapeType.msoShapeUpArrow or MsoAutoShapeType.msoShapeDownArrow
                    or MsoAutoShapeType.msoShapeUpDownArrow or MsoAutoShapeType.msoShapeUpArrowCallout
                    or MsoAutoShapeType.msoShapeDownArrowCallout or MsoAutoShapeType.msoShapeCurvedDownArrow
                    or MsoAutoShapeType.msoShapeCurvedUpArrow or MsoAutoShapeType.msoShapeLeftUpArrow
                    or MsoAutoShapeType.msoShapeLeftRightUpArrow or MsoAutoShapeType.msoShapeUTurnArrow
                    or MsoAutoShapeType.msoShapeCircularArrow;
            return new ShapePose(center, width, height, shape.Rotation, verticalSymbol);
        }

        internal static void ApplyPositionCommand(PPT.Application application, PPT.ShapeRange range,
            PositionCommand command, bool faceCenter = false)
        {
            var shapes = Enumerable.Range(1, range.Count).Select(i => range[i]).ToArray();
            var before = shapes.Select(ReadPose).ToArray();
            var after = PositionLayout.Calculate(before, command, faceCenter);
            var modified = new Stack<int>();
            try
            {
                for (int i = 0; i < shapes.Length; i++)
                {
                    if (before[i] == after[i]) continue;
                    if (modified.Count == 0) application.StartNewUndoEntry();
                    modified.Push(i);
                    WritePose(shapes[i], before[i], after[i]);
                }
            }
            catch (Exception error)
            {
                bool restored = true;
                foreach (int i in modified)
                {
                    try { WritePose(shapes[i], ReadPose(shapes[i]), before[i]); }
                    catch { restored = false; }
                }
                if (!restored) throw new InvalidOperationException("部分对象无法恢复，请在 PowerPoint 中撤销本次操作。", error);
                throw;
            }
        }

        private static void WritePose(PPT.Shape shape, ShapePose original, ShapePose target)
        {
            if (original.Angle != target.Angle) shape.Rotation = (float)target.Angle;
            if (original.Center.X != target.Center.X) shape.Left = (float)(target.Center.X - target.Width / 2);
            if (original.Center.Y != target.Center.Y) shape.Top = (float)(target.Center.Y - target.Height / 2);
        }
    }
}
