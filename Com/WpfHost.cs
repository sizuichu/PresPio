using System;
using System.Linq;
using System.Windows;
using System.Windows.Interop;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PresPio
{
    /// <summary>
    /// COM 加载项下的 WPF 宿主基础设施。
    /// COM 加载项不提供托管宿主，这里集中补齐：主题资源加载、所有窗口的 Owner 绑定、
    /// 安全的 Application 访问。
    /// </summary>
    internal static class WpfHost
    {
        private static bool initialized;

        /// <summary>在 OnConnection 中尽早调用，保证此后创建的任何窗体都有完整宿主环境。</summary>
        internal static void Initialize()
        {
            if (initialized) return;
            initialized = true;
            EnsureApplication();

            // 全部 WPF 窗口在底层句柄创建时绑定到 PowerPoint 活动窗口：
            // 无 Owner 的模态窗体在 COM 宿主下会藏到 PowerPoint 后面，且无法真正模态锁定宿主。
            EventManager.RegisterClassHandler(typeof(System.Windows.Window),
                FrameworkElement.LoadedEvent, new RoutedEventHandler(AttachOwner));
        }

        /// <summary>确保 Application 与 HandyControl 主题可用；重复调用安全。</summary>
        internal static void EnsureApplication()
        {
            var current = Application.Current;
            if (current == null)
            {
                var app = new App();
                app.InitializeComponent();
            }
            else
            {
                // PowerPoint 进程里可能已有别的插件创建了 Application.Current。
                // 此时不能再 new App()，只需把本插件的主题资源并入现有 Application。
                // 关键：强制为 OnExplicitShutdown，避免任一窗体关闭就关闭整个 Application，
                // 否则后续所有窗体的 InitializeComponent 都会因「应用程序对象正在关闭」失败。
                current.ShutdownMode = ShutdownMode.OnExplicitShutdown;
                EnsureThemes(current);
            }
        }

        private static void EnsureThemes(Application app)
        {
            if (app.TryFindResource("ButtonDefault") != null) return;
            try
            {
                app.Resources.MergedDictionaries.Add(new HandyControl.Themes.ThemeResources());
                app.Resources.MergedDictionaries.Add(new HandyControl.Themes.Theme());
            }
            catch
            {
                // 主题资源不可用不应阻断加载项；各窗体的资源引用另做 TryFindResource 兜底。
            }
        }

        private static void AttachOwner(object sender, RoutedEventArgs e)
        {
            var window = sender as Window;
            if (window == null) return;
            try
            {
                var helper = new WindowInteropHelper(window);
                if (window.Owner != null || helper.Owner != IntPtr.Zero) return;
                var hwnd = HostWindowHandle;
                if (hwnd != IntPtr.Zero) helper.Owner = hwnd;
            }
            catch
            {
                // 宿主窗口可能已关闭；绑定失败不影响窗体自身显示。
            }
        }

        /// <summary>获取 PowerPoint 活动窗口句柄；无窗口或连接断开时返回零。</summary>
        internal static IntPtr HostWindowHandle
        {
            get
            {
                try
                {
                    var application = AddinState.PowerPointAddIn?.Application;
                    if (application == null || application.Windows.Count == 0) return IntPtr.Zero;
                    return new IntPtr(application.ActiveWindow.HWND);
                }
                catch
                {
                    return IntPtr.Zero;
                }
            }
        }

        /// <summary>加载项卸载时显式关闭 WPF Application；重置标志以便重新连接后可再次初始化。</summary>
        internal static void Shutdown()
        {
            initialized = false;
            var app = Application.Current;
            if (app == null) return;
            try
            {
                foreach (System.Windows.Window window in app.Windows.OfType<System.Windows.Window>().ToList())
                    window.Close();
                app.Shutdown();
            }
            catch
            {
                // 卸载阶段的清理失败不应阻断断开连接。
            }
        }

        /// <summary>安全获取宿主 Application，供字段初始化器使用，避免连接前解引用引发 NRE。</summary>
        internal static PowerPoint.Application SafeApplication => AddinState.PowerPointAddIn?.Application;
    }
}
