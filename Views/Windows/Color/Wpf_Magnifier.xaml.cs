using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace PresPio
    {
    /// <summary>
    /// ColorsLab 屏幕取色放大镜：跟随光标放大显示屏幕区域，左键拾取中心像素颜色。
    /// 拾取结果通过回调交还给配色窗格（更新当前色/最近颜色/派生色并应用）。
    /// </summary>
    public partial class Wpf_Magnifier : Window
        {
        // 采样半径（物理像素）与放大倍数：21×21 像素放大为 184×184。
        private const int SampleRadius = 10;
        private const double Zoom = 184d / (SampleRadius * 2 + 1);
        private readonly Action<Color> onPick;
        private readonly DispatcherTimer timer = new() { Interval = TimeSpan.FromMilliseconds(33) };
        private Color currentColor = Colors.White;

        public Wpf_Magnifier(Action<Color> pick)
            {
            InitializeComponent();
            onPick = pick;
            timer.Tick += (_, _) => Refresh();
            PreviewKeyDown += (_, e) => { if (e.Key == Key.Escape) Close(); };
            PreviewMouseLeftButtonDown += (_, _) => onPick?.Invoke(currentColor);
            PreviewMouseRightButtonDown += (_, _) => Close();
            }

        protected override void OnSourceInitialized(EventArgs e)
            {
            base.OnSourceInitialized(e);
            Refresh();
            timer.Start();
            }

        protected override void OnClosed(EventArgs e)
            {
            timer.Stop();
            base.OnClosed(e);
            }

        private void Refresh()
            {
            var cursor = System.Windows.Forms.Cursor.Position;
            int size = SampleRadius * 2 + 1;
            var rect = new System.Drawing.Rectangle(cursor.X - SampleRadius, cursor.Y - SampleRadius, size, size);
            using var bitmap = new System.Drawing.Bitmap(size, size);
            using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                graphics.CopyFromScreen(rect.X, rect.Y, 0, 0, rect.Size);
            var pixel = bitmap.GetPixel(SampleRadius, SampleRadius);
            currentColor = Color.FromRgb(pixel.R, pixel.G, pixel.B);
            HexText.Text = $"#{pixel.R:X2}{pixel.G:X2}{pixel.B:X2}";
            HexText.Foreground = new SolidColorBrush(Color.FromRgb(
                (byte)(255 - pixel.R), (byte)(255 - pixel.G), (byte)(255 - pixel.B)));

            var data = bitmap.LockBits(new System.Drawing.Rectangle(0, 0, size, size),
                System.Drawing.Imaging.ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
                {
                var bytes = new byte[size * size * 4];
                Marshal.Copy(data.Scan0, bytes, 0, bytes.Length);
                MagnifierImage.Source = BitmapSource.Create(size, size, 96, 96,
                    PixelFormats.Bgr32, null, bytes, size * 4);
                }
            finally { bitmap.UnlockBits(data); }

            // 跟随光标：屏幕物理像素按窗口 DPI 换算为 WPF 坐标，并收进工作区内。
            double dpi = VisualTreeHelper.GetDpi(this).PixelsPerInchX / 96.0;
            if (dpi <= 0) dpi = 1;
            double left = (cursor.X + 26) / dpi, top = (cursor.Y + 26) / dpi;
            var area = SystemParameters.WorkArea;
            Left = Math.Min(Math.Max(left, 0), Math.Max(area.Right - ActualWidth - 8, 0));
            Top = Math.Min(Math.Max(top, 0), Math.Max(area.Bottom - ActualHeight - 8, 0));
            }
        }
    }
