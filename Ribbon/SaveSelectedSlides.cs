using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using Microsoft.Office.Core;
using Microsoft.Win32;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    public partial class MyRibbon
    {
        private RibbonNode CreateSaveSelectedSlidesButton()
        {
            var button = new RibbonNode("Button")
            {
                Name = "saveSelectedSlides", Label = "选中页另存为 PPTX",
                OfficeImageId = "FileSaveAs", ShowImage = true,
                ScreenTip = "选中页另存为 PPTX", SuperTip = "在缩略图栏多选页面，按原稿顺序合并保存为一份演示文稿。"
            };
            button.Click += SaveSelectedSlides;
            return button;
        }

        private void SaveSelectedSlides(object sender, EventArgs e)
        {
            try
            {
                var selection = app.Windows.Count > 0 ? app.ActiveWindow.Selection : null;
                if (selection == null || selection.Type != PPT.PpSelectionType.ppSelectionSlides)
                    throw new ArgumentException("请在左侧缩略图栏或幻灯片浏览视图中选择要保存的页面。");
                var source = app.ActivePresentation;
                var slides = selection.SlideRange;
                int[] ids = Enumerable.Range(1, slides.Count).Select(i => slides[i].SlideID).ToArray();
                // 独立默认目录：首次为空，成功保存后记忆所在目录供下次使用。
                var settings = Properties.Settings.Default;
                string folder = settings.SaveSlidesFolder;
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder)) folder = null;
                var dialog = new SaveFileDialog
                {
                    Title = $"另存选中的 {ids.Length} 页", Filter = "PowerPoint 演示文稿 (*.pptx)|*.pptx",
                    DefaultExt = ".pptx", AddExtension = true, OverwritePrompt = true,
                    InitialDirectory = folder,
                    FileName = Path.GetFileNameWithoutExtension(source.Name) + "-选中页.pptx"
                };
                if (dialog.ShowDialog() != true) return;
                ExportSelectedSlides(source, ids, dialog.FileName);
                settings.SaveSlidesFolder = Path.GetDirectoryName(dialog.FileName);
                settings.Save();
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "选中页另存为 PPTX"); }
        }

        internal static void ExportSelectedSlides(PPT.Presentation source, int[] ids, string destination)
        {
            var keep = new HashSet<int>(ids);
            if (keep.Count == 0) throw new ArgumentException("请选择至少一页。");
            destination = Path.GetFullPath(destination);
            if (!string.Equals(Path.GetExtension(destination), ".pptx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("请使用 .pptx 文件扩展名。");
            var presentations = source.Application.Presentations;
            for (int i = 1; i <= presentations.Count; i++)
                if (string.Equals(presentations[i].FullName, destination, StringComparison.OrdinalIgnoreCase))
                    throw new IOException("目标文件已在 PowerPoint 中打开，请另选文件名。");

            // 完整副本仅在本地临时目录中处理，校验完成后再将精简版写到目标目录。
            string scratch = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            string staged = Path.Combine(Path.GetDirectoryName(destination), Guid.NewGuid() + ".pptx");
            try
            {
                source.SaveCopyAs(scratch, PPT.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                var copy = presentations.Open(scratch, WithWindow: MsoTriState.msoFalse);
                try
                {
                    var slides = copy.Slides;
                    for (int i = slides.Count; i >= 1; i--)
                        if (!keep.Contains(slides[i].SlideID)) slides[i].Delete();
                    if (slides.Count != keep.Count)
                        throw new InvalidOperationException("副本中的幻灯片与选区不一致，请重新选择。");
                    copy.Save();
                }
                finally
                {
                    copy.Saved = MsoTriState.msoTrue;
                    copy.Close();
                }
                File.Copy(scratch, staged);
                File.Move(staged, destination, true);
            }
            finally
            {
                File.Delete(scratch);
                File.Delete(staged);
            }
        }
    }
}
