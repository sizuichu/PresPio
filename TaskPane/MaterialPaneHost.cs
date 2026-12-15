using System;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Microsoft.Office.Core;

namespace PresPio.MaterialLibrary
    {
    /// <summary>
    /// 素材库任务窗格宿主：WinForms UserControl 内嵌 ElementHost，
    /// 承载 Wpf_MaterialLibrary（WPF UserControl）内容。
    /// </summary>
    internal class MaterialPaneHost : UserControl
        {
        public MaterialPaneHost()
            {
            var host = new ElementHost { Dock = DockStyle.Fill, BackColor = System.Drawing.Color.White };
            host.Child = new Wpf_MaterialLibrary();
            Controls.Add(host);
            }
        }

    /// <summary>
    /// 素材库任务窗格管理器：按 PowerPoint 文档窗口 hwnd 键控，
    /// Toggle() 供 Ribbon 按钮开/关，CloseAll() 供插件关闭时清理。
    /// </summary>
    public static class MaterialPaneManager
        {
        private static readonly Dictionary<int, Pane> Panes = new Dictionary<int, Pane>();

        private static int CurrentHwnd
            {
            get { return AddinState.PowerPointAddIn.Application.ActiveWindow.HWND; }
            }

        public static Pane GetOrCreate(int hwnd, string title = "素材库", int width = 400)
            {
            if (Panes.TryGetValue(hwnd, out var existing)) return existing;
            var host = new MaterialPaneHost();
            var pane = AddinState.PowerPointAddIn.CustomTaskPanes.Add(host, title);
            pane.Width = width;
            pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.DockPositionRestrict = MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNone;
            Panes[hwnd] = pane;
            return pane;
            }

        /// <summary>开关当前文档窗口的素材库窗格：未创建或隐藏则显示，已显示则隐藏。</summary>
        public static void Toggle()
            {
            var hwnd = CurrentHwnd;
            if (Panes.TryGetValue(hwnd, out var pane))
                {
                pane.Visible = !pane.Visible;
                return;
                }
            pane = GetOrCreate(hwnd);
            pane.Visible = true;
            }

        /// <summary>移除指定文档窗口的素材库窗格。</summary>
        public static void Remove(int hwnd)
            {
            if (!Panes.TryGetValue(hwnd, out var pane)) return;
            Panes.Remove(hwnd);
            try
                {
                pane.Visible = false;
                }
            catch { }
            AddinState.PowerPointAddIn.CustomTaskPanes.Remove(pane);
            }

        public static void CloseAll()
            {
            foreach (var hwnd in new List<int>(Panes.Keys)) Remove(hwnd);
            }
        }
    }
