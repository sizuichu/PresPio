using System;
using System.IO;
using System.Windows.Forms;

namespace PresPio
{
    public partial class PowerPointAddIn
    {
        partial void RunPaneTest()
        {
            if (Environment.GetEnvironmentVariable("IDESK_TEST_PANE") != "1") return;
            var timer = new Timer { Interval = 1200 };
            timer.Tick += (sender, e) =>
            {
                if (Application.Windows.Count == 0) return;
                timer.Dispose();
                try
                {
                    Ribbon.toggleButton1.Checked = true;
                    Ribbon.toggleButton1.Invoke();
                }
                catch (Exception ex)
                {
                    File.WriteAllText(Path.Combine(Path.GetTempPath(), "idesk-pane-test.log"), ex.ToString());
                }
            };
            timer.Start();
        }
    }
}
