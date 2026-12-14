using System;
using System.Runtime.InteropServices;
using Extensibility;
using Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    [ComVisible(true), Guid("9ED05A46-4365-44BB-9CE8-0F06D00E1FAF")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void RibbonLoaded(object ui);
        [DispId(2)] void ClickControl(object c);
        [DispId(3)] void ToggleControl(object c, bool value);
        [DispId(4)] bool IsPressed(object c);
        [DispId(5)] bool IsEnabled(object c);
        [DispId(6)] bool IsVisible(object c);
        [DispId(7)] object ControlImage(object c);
        [DispId(8)] string ControlLabel(object c);
    }

    internal static class AddinState
    {
        internal static PowerPointAddIn PowerPointAddIn;
        internal static class Ribbons { internal static MyRibbon Ribbon1; }
    }

    [ComVisible(true), Guid("BFBF765A-8544-4468-8604-25432174A608")]
    [ProgId("iDeskPlus.PowerPoint"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCallbacks))]
    public partial class PowerPointAddIn : IRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        internal PowerPoint.Application Application;
        internal readonly PaneCollection CustomTaskPanes = new PaneCollection();
        private MyRibbon Ribbon => AddinState.Ribbons.Ribbon1;

        public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array custom)
        {
            Application = (PowerPoint.Application)application;
            AddinState.PowerPointAddIn = this;
            WpfHost.Initialize(); // 初始化 WPF 应用、主题与窗口 Owner 绑定（须先于窗体创建）
            AddinState.Ribbons.Ribbon1 = new MyRibbon();
            PowerPointAddIn_Startup(this, EventArgs.Empty);
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom)
        {
            try { PowerPointAddIn_Shutdown(this, EventArgs.Empty); }
            finally
            {
                CustomTaskPanes.Clear();
                TaskPaneShared.taskPane = null;
                AddinState.Ribbons.Ribbon1 = null;
                AddinState.PowerPointAddIn = null;
                Application = null;
                // 生命周期与加载项绑定：卸载时显式关闭 WPF Application 并释放资源。
                WpfHost.Shutdown();
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
        public void CTPFactoryAvailable(ICTPFactory factory) => CustomTaskPanes.Factory = factory;
        public string GetCustomUI(string ribbonID) => Ribbon.Xml();
        public void RibbonLoaded(object ui)
        {
            Ribbon.Load((IRibbonUI)ui);
            RunPaneTest();
        }

        partial void RunPaneTest();

        private RibbonNode Node(object c) => Ribbon.Nodes[((IRibbonControl)c).Id];

        // COM 回调抛出的异常会被 Office 静默吞掉，表现为「按钮点了没反应」。
        // 统一在这里兜底并记录日志，保证一个控件的失败不影响加载项其余功能。
        private static void Guard(string callback, Action action)
        {
            try { action(); }
            catch (Exception ex) { Log(callback, ex); }
        }
        private static T Guard<T>(string callback, Func<T> func, T fallback)
        {
            try { return func(); }
            catch (Exception ex) { Log(callback, ex); return fallback; }
        }
        private static void Log(string callback, Exception ex)
        {
            try
            {
                var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [{callback}] {ex}";
                System.IO.File.AppendAllText(
                    System.IO.Path.Combine(System.IO.Path.GetTempPath(), "idesk-plus-error.log"),
                    line + Environment.NewLine);
            }
            catch { }
        }

        public void ClickControl(object c) => Guard(nameof(ClickControl), () => Node(c).Invoke());
        public void ToggleControl(object c, bool value) => Guard(nameof(ToggleControl), () =>
        {
            var node = Node(c);
            node.Checked = value;
            node.Invoke();
        });
        public bool IsPressed(object c) => Guard(nameof(IsPressed), () => Node(c).Checked, false);
        public bool IsEnabled(object c) => Guard(nameof(IsEnabled), () => Node(c).Enabled, true);
        public bool IsVisible(object c) => Guard(nameof(IsVisible), () => Node(c).Visible, true);
        public object ControlImage(object c) => Guard<object>(nameof(ControlImage), () =>
        {
            var image = Node(c).Image;
            return image == null ? null : Picture.Convert(image);
        }, null);
        public string ControlLabel(object c) => Guard(nameof(ControlLabel), () => Node(c).Label, string.Empty);

        private class Picture : System.Windows.Forms.AxHost
        {
            private Picture() : base("") { }
            internal static object Convert(System.Drawing.Image image) => GetIPictureDispFromPicture(image);
        }
    }
}

