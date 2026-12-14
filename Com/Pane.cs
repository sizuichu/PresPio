using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;

namespace PresPio
{
    [ComVisible(true), Guid("8584B783-1824-4B5F-96AE-8EEF0981B1A2"), ProgId("iDeskPlus.Pane")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IPaneHost))]
    public sealed class PaneHost : UserControl, IPaneHost
    {
        public int WindowHandle => Handle.ToInt32();
    }

    [ComVisible(true), Guid("4F811EAB-9C4B-41B6-B7AD-B52F8815A7EC")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IPaneHost
    {
        [DispId(1)] int WindowHandle { get; }
    }

    internal sealed class PaneCollection
    {
        internal ICTPFactory Factory;
        private readonly List<Pane> panes = new List<Pane>();
        internal Pane Add(Control control, string title)
        {
            var pane = Factory.CreateCTP("iDeskPlus.Pane", title, AddinState.PowerPointAddIn.Application.ActiveWindow);
            try
            {
                var host = (PaneHost)pane.ContentControl;
                control.Dock = DockStyle.Fill;
                host.Controls.Add(control);
                var wrapper = new Pane(pane, host);
                panes.Add(wrapper);
                return wrapper;
            }
            catch { pane.Delete(); throw; }
        }
        internal void Remove(Pane pane)
        {
            panes.Remove(pane);
            pane.Dispose();
        }
        internal void Clear()
        {
            foreach (var pane in panes) pane.Dispose();
            panes.Clear();
            Factory = null;
        }
    }

    public sealed class Pane : IDisposable
    {
        private CustomTaskPane pane;
        private readonly PaneHost host;
        internal Pane(CustomTaskPane pane, PaneHost host)
        {
            this.pane = pane;
            this.host = host;
            pane.VisibleStateChange += Changed;
        }
        public event EventHandler VisibleChanged;
        private void Changed(CustomTaskPane sender) => VisibleChanged?.Invoke(this, EventArgs.Empty);
        public bool Visible { get => pane.Visible; set => pane.Visible = value; }
        public int Width { set => pane.Width = value; }
        public MsoCTPDockPosition DockPosition { set => pane.DockPosition = value; }
        public MsoCTPDockPositionRestrict DockPositionRestrict { set => pane.DockPositionRestrict = value; }
        public void Dispose()
        {
            if (pane == null) return;
            try
            {
                pane.VisibleStateChange -= Changed;
                pane.Delete();
            }
            catch (COMException) { /* 所属文档窗口可能已关闭 */ }
            finally { pane = null; host.Dispose(); }
        }
    }
}

