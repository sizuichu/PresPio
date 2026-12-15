using System.Windows.Forms;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 剪贴板保护。移植自 PPTShapeLibrary.ClipboardGuard。
    /// PowerPoint COM 插入形状必须 Copy→Paste，Copy 会覆盖用户剪贴板。
    /// 本类在操作前抓取快照（仅文本/图片/文件三类可安全回放的格式，并立即拷成托管
    /// DataObject，不持有 OLE 延迟渲染引用——否则会自锁导致 PowerPoint 的 Copy 失败），
    /// 操作完成后恢复。
    /// 注意：回放 Office/OLE 专有格式会在封送阶段损坏堆（0xc0000005，无法 catch），
    /// 因此绝不快照这类格式。
    /// </summary>
    public static class ClipboardGuard
    {
        public static IDataObject Snapshot()
        {
            var data = new DataObject();
            bool any = false;
            try
            {
                if (Clipboard.ContainsText())
                {
                    string text = Clipboard.GetText();
                    if (!string.IsNullOrEmpty(text)) { data.SetData(DataFormats.UnicodeText, text); any = true; }
                }
            }
            catch { }
            try
            {
                if (Clipboard.ContainsImage())
                {
                    var img = Clipboard.GetImage();
                    if (img != null) { data.SetData(DataFormats.Bitmap, img); any = true; }
                }
            }
            catch { }
            try
            {
                if (Clipboard.ContainsFileDropList())
                {
                    var files = Clipboard.GetFileDropList();
                    if (files != null && files.Count > 0)
                    {
                        var arr = new string[files.Count];
                        files.CopyTo(arr, 0);
                        data.SetData(DataFormats.FileDrop, arr);
                        any = true;
                    }
                }
            }
            catch { }
            return any ? data : null;
        }

        public static void Restore(IDataObject snapshot)
        {
            if (snapshot == null) return;
            try { Clipboard.SetDataObject(snapshot, true); } catch { }
        }

        public static bool IsReadable()
        {
            try { Clipboard.GetDataObject(); return true; } catch { return false; }
        }

        public static T WithProtect<T>(System.Func<T> operation)
        {
            var snapshot = Snapshot();
            try { return operation(); }
            finally { Restore(snapshot); }
        }
    }
}
