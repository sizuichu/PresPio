using System;
using System.Windows;

namespace PresPio
{
    internal static class ScaleBarGeometry
    {
        internal static float Calculate(double extent, double field, double length)
        {
            if (!double.IsFinite(extent) || extent <= 0 ||
                !double.IsFinite(field) || field <= 0 ||
                !double.IsFinite(length) || length <= 0 || length > field)
                throw new ArgumentOutOfRangeException(nameof(length), "请输入正数，且尺长不能超过可见视野。");
            return (float)(extent * (length / field));
        }
    }

    public partial class ScaleBarWindow : Window
    {
        internal bool Vertical => Direction.SelectedIndex == 1;
        internal int Ink => Dark.IsChecked == true ? 0 : 0xffffff;
        internal double Micrometers { get; private set; }
        internal float Points { get; private set; }
        private readonly double width, height;

        internal ScaleBarWindow(double width, double height)
        {
            this.width = width;
            this.height = height;
            InitializeComponent();
            Field.Focus();
        }

        private void Confirm(object sender, RoutedEventArgs e)
        {
            if (!double.TryParse(Field.Text, out double field) ||
                !double.TryParse(LengthInput.Text, out double length))
            {
                Status.Text = "请填写数值，单位为 μm。";
                return;
            }
            try { Points = ScaleBarGeometry.Calculate(Vertical ? height : width, field, length); }
            catch (ArgumentOutOfRangeException) { Status.Text = "视野和尺长必须是有限正数，且尺长不能超过视野。"; return; }
            Micrometers = length;
            DialogResult = true;
        }
    }
}
