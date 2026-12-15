using System;
using System.Linq;
using System.Windows;

namespace PresPio
{
    internal enum PositionCommand
    {
        JoinRows, JoinColumns, JoinRowsCentered, JoinColumnsCentered,
        DistributeRows, DistributeColumns,
        EqualRadius, Circle, Arc, SnapHorizontal, SnapVertical
    }

    internal readonly record struct ShapePose(Point Center, double Width, double Height, double Angle,
        bool VerticalSymbol = false)
    {
        // 在幻灯片坐标系中计算旋转后外框的半宽或半高。
        internal double HalfSpan(bool horizontal)
        {
            double radians = Angle * Math.PI / 180;
            double cos = Math.Abs(Math.Cos(radians)), sin = Math.Abs(Math.Sin(radians));
            return (horizontal ? Width * cos + Height * sin : Height * cos + Width * sin) / 2;
        }
    }

    internal static class PositionLayout
    {
        internal static ShapePose[] Calculate(ShapePose[] source, PositionCommand command, bool faceCenter = false)
        {
            int minimum = command switch
            {
                PositionCommand.Arc => 4,
                PositionCommand.Circle or PositionCommand.EqualRadius => 3,
                PositionCommand.SnapHorizontal or PositionCommand.SnapVertical => 1,
                _ => 2
            };
            if (source.Length < minimum)
                throw new ArgumentException($"请至少选择 {minimum} 个对象。");

            var result = source.ToArray();
            switch (command)
            {
                case PositionCommand.SnapHorizontal:
                case PositionCommand.SnapVertical:
                    for (int i = 0; i < result.Length; i++)
                    {
                        var pose = source[i];
                        bool tall = Math.Abs(pose.Height - pose.Width) < 0.001
                            ? pose.VerticalSymbol : pose.Height > pose.Width;
                        double offset = tall == (command == PositionCommand.SnapVertical) ? 0 : 90;
                        double angle = (pose.Angle % 360 + 360) % 360;
                        result[i] = pose with { Angle = (Math.Floor((angle + 90 - offset) / 180) * 180 + offset) % 360 };
                    }
                    break;
                case PositionCommand.EqualRadius:
                case PositionCommand.Circle:
                case PositionCommand.Arc:
                    ArrangeAroundCenter(result, command, faceCenter);
                    break;
                case PositionCommand.DistributeRows:
                case PositionCommand.DistributeColumns:
                    Distribute(result, command == PositionCommand.DistributeRows);
                    break;
                default:
                    Join(result, command is PositionCommand.JoinRows or PositionCommand.JoinRowsCentered,
                        command is PositionCommand.JoinRowsCentered or PositionCommand.JoinColumnsCentered);
                    break;
            }
            return result;
        }

        private static void Join(ShapePose[] items, bool horizontal, bool align, double gap = 0, int[] order = null)
        {
            var anchor = items[0].Center;
            double Axis(Point p) => horizontal ? p.X : p.Y;
            order ??= Enumerable.Range(0, items.Length)
                .OrderBy(i => Axis(items[i].Center) - items[i].HalfSpan(horizontal)).ToArray();
            int pivot = Array.IndexOf(order, 0);
            // 从固定的首选对象向两端排布，原来位于两侧的对象保持各自的次序。
            foreach (int direction in new[] { -1, 1 })
            {
                double edge = Axis(anchor) + direction * items[0].HalfSpan(horizontal);
                for (int j = pivot + direction; j >= 0 && j < order.Length; j += direction)
                {
                    int i = order[j];
                    double radius = items[i].HalfSpan(horizontal);
                    double next = edge + direction * (gap + radius);
                    var baseline = align ? anchor : items[i].Center;
                    items[i] = items[i] with { Center = horizontal ? new Point(next, baseline.Y) : new Point(baseline.X, next) };
                    edge = next + direction * radius;
                }
            }
        }

        private static void Distribute(ShapePose[] items, bool horizontal)
        {
            double Axis(Point p) => horizontal ? p.X : p.Y;
            var order = Enumerable.Range(0, items.Length)
                .OrderBy(i => Axis(items[i].Center) - items[i].HalfSpan(horizontal)).ToArray();
            // 目标间距取全部相邻外框间距的平均值；有重叠时退化为贴靠，避免对象交叉。
            double total = 0;
            for (int j = 1; j < order.Length; j++)
            {
                var previous = items[order[j - 1]];
                total += Axis(items[order[j]].Center) - items[order[j]].HalfSpan(horizontal)
                    - (Axis(previous.Center) + previous.HalfSpan(horizontal));
            }
            Join(items, horizontal, false, Math.Max(total, 0) / (order.Length - 1), order);
        }

        // PowerPoint 坐标 Y 向下，Rotation 顺时针为正。非符号形状的前向是 +X，竖直符号的前向是 -Y。
        internal static double Facing(Point from, Point center, bool verticalSymbol)
        {
            double degrees = Math.Atan2(center.Y - from.Y, center.X - from.X) * 180 / Math.PI;
            return ((degrees + (verticalSymbol ? 90 : 0)) % 360 + 360) % 360;
        }

        private static void ArrangeAroundCenter(ShapePose[] items, PositionCommand command, bool faceCenter)
        {
            Point center = items[0].Center;
            var vectors = items.Select(item => item.Center - center).ToArray();
            if (vectors.Skip(1).Any(v => v.Length < 0.001))
                throw new ArgumentException("有对象与首选对象同心，无法判断方向。请先移开该对象。");
            if (command == PositionCommand.EqualRadius)
            {
                for (int i = 2; i < items.Length; i++)
                    items[i] = items[i] with { Center = center + vectors[i] * (vectors[1].Length / vectors[i].Length) };
                if (faceCenter) Orient(items, 2, center);
                return;
            }

            // PowerPoint 的 Y 坐标向下递增，正角度沿顺时针方向。
            double start = Math.Atan2(vectors[1].Y, vectors[1].X);
            double RelativeAngle(int i) => (Math.Atan2(vectors[i].Y, vectors[i].X) - start + Math.Tau) % Math.Tau;
            bool arc = command == PositionCommand.Arc;
            double sweep = arc ? RelativeAngle(2) : Math.Tau;
            if (sweep < 1e-6) throw new ArgumentException("圆弧起点和终点方向重合，请调整位置或使用整圆分布。");
            int first = arc ? 3 : 2;
            double step = sweep / (items.Length - first + 1);
            int slot = 1;
            foreach (int i in Enumerable.Range(first, items.Length - first).OrderBy(RelativeAngle))
            {
                double radians = start + step * slot++;
                var radial = new Vector(Math.Cos(radians), Math.Sin(radians));
                items[i] = items[i] with { Center = center + radial * vectors[i].Length };
            }
            if (faceCenter) Orient(items, first, center);
        }

        private static void Orient(ShapePose[] items, int first, Point center)
        {
            for (int i = first; i < items.Length; i++)
                items[i] = items[i] with { Angle = Facing(items[i].Center, center, items[i].VerticalSymbol) };
        }
    }
}
