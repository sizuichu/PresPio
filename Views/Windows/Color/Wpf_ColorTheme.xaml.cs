using System.Windows;
using Itp.WpfAppBar;

namespace PresPio
    {
    /// <summary>
    /// Wpf_ColorTheme.xaml 的交互逻辑
    /// </summary>
    public partial class Wpf_ColorTheme
        {
        public Wpf_ColorTheme()
            {
            InitializeComponent();
            this.DockMode = AppBarDockMode.Right;
            }

        private void CloseBtn_Click(object sender, RoutedEventArgs e)
            {
            this.Close();
            }
        }
    }