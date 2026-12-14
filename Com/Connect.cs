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
    }

    internal static class Globals
    {
        internal static ThisAddIn ThisAddIn;
        internal static class Ribbons { internal static MyRibbon Ribbon1; }
    }

    [ComVisible(true), Guid("BFBF765A-8544-4468-8604-25432174A608")]
    [ProgId("iDeskPlus.PowerPoint"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCallbacks))]
    public partial class ThisAddIn : IRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        internal PowerPoint.Application Application;
        internal readonly PaneCollection CustomTaskPanes = new PaneCollection();
        private MyRibbon Ribbon => Globals.Ribbons.Ribbon1;

        public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array custom)
        {
            Application = (PowerPoint.Application)application;
            Globals.ThisAddIn = this;
            Globals.Ribbons.Ribbon1 = new MyRibbon();
            ThisAddIn_Startup(this, EventArgs.Empty);
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom)
        {
            try { ThisAddIn_Shutdown(this, EventArgs.Empty); }
            finally
            {
                CustomTaskPanes.Clear();
                TaskPaneShared.taskPane = null;
                Globals.Ribbons.Ribbon1 = null;
                Globals.ThisAddIn = null;
                Application = null;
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

        public void ClickControl(object c) => Ribbon.Nodes[((IRibbonControl)c).Id].Invoke();
        public void ToggleControl(object c, bool value)
        {
            var node = Ribbon.Nodes[((IRibbonControl)c).Id];
            node.Checked = value;
            node.Invoke();
        }
        public bool IsPressed(object c) => Ribbon.Nodes[((IRibbonControl)c).Id].Checked;
        public bool IsEnabled(object c) => Ribbon.Nodes[((IRibbonControl)c).Id].Enabled;
        public bool IsVisible(object c) => Ribbon.Nodes[((IRibbonControl)c).Id].Visible;
        public object ControlImage(object c) => Picture.Convert(Ribbon.Nodes[((IRibbonControl)c).Id].Image);

        private class Picture : System.Windows.Forms.AxHost
        {
            private Picture() : base("") { }
            internal static object Convert(System.Drawing.Image image) => GetIPictureDispFromPicture(image);
        }
    }
}

