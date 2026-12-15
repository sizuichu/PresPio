using System.Windows;

namespace PresPio.MaterialLibrary
{
    public partial class InputDialog : Window
    {
        public string InputText => TxtInput.Text.Trim();

        public InputDialog(string title, string initial)
        {
            InitializeComponent();
            LblTitle.Text = title;
            TxtInput.Text = initial ?? "";
            TxtInput.SelectAll();
            TxtInput.Focus();
        }

        private void BtnOk_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = true;
            Close();
        }
    }
}
