using System;
using System.Linq;
using System.Reflection;
using System.Xml.Linq;
using PresPio;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Office2010.CustomUI;

class Program
{
    [STAThread]
    static void Main()
    {
        var ribbon = new MyRibbon();
        const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Instance;
        typeof(MyRibbon).Assembly.GetType("PresPio.AddinState+Ribbons").GetField("Ribbon1", BindingFlags.Static | BindingFlags.NonPublic).SetValue(null, ribbon);
        new RibbonIcoHelper().GetIcons("PPT");
        string xml = (string)typeof(MyRibbon).GetMethod("Xml", flags).Invoke(ribbon, null);
        var root = XElement.Parse(xml);
        foreach (var group in root.Descendants().GroupBy(e => e.Name.LocalName))
            Console.WriteLine($"{group.Key} {group.Count()}");
        var ns = root.Name.Namespace;
        if (root.Descendants(ns + "tab").Count() != 2 ||
            root.Descendants(ns + "group").Count() != 6 ||
            root.Descendants(ns + "button").Count() != 281 ||
            root.Descendants(ns + "splitButton").Count() != 20)
            throw new Exception("功能区控件数量不符");
        var nodes = (System.Collections.IDictionary)typeof(MyRibbon).GetField("Nodes", flags).GetValue(ribbon);
        var distinct = nodes.Values.Cast<RibbonNode>().Distinct().ToList();
        var bound = distinct.Count(n => typeof(RibbonNode).GetField("Click", flags).GetValue(n) != null);
        // 276 个原点击绑定，加上 4 个对话框启动器的转发。
        if (bound != 280) throw new Exception($"点击绑定数量不符 {bound}");
        foreach (var attribute in root.DescendantsAndSelf().Attributes()
                     .Where(a => a.Name.LocalName.StartsWith("get") || a.Name.LocalName.StartsWith("on")))
            if (typeof(IRibbonCallbacks).GetMethod(attribute.Value) == null)
                throw new Exception($"缺少回调 {attribute.Value}");
        var errors = new OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2010)
            .Validate(new CustomUI(xml)).ToList();
        foreach (var error in errors.Select(e => e.Description).Distinct().Take(15))
            Console.WriteLine(error);
        if (errors.Count != 0) throw new Exception($"Ribbon XML 错误 {errors.Count}");

        // 动态标签：getLabel 回调必须存在，且 Label 运行时修改能被反映（checkBox2 文案切换依赖此机制）。
        if (typeof(IRibbonCallbacks).GetMethod("ControlLabel") == null)
            throw new Exception("缺少 ControlLabel 回调");
        var nameField = typeof(RibbonNode).GetField("Name", flags);
        var checkBox2 = nodes.Values.Cast<RibbonNode>()
            .Single(n => (string)nameField.GetValue(n) == "checkBox2");
        var labelField = typeof(RibbonNode).GetProperty("Label", flags);
        labelField.SetValue(checkBox2, "自适应模式");
        if ((string)labelField.GetValue(checkBox2) != "自适应模式") throw new Exception("Label 变更未生效");
        if (!root.Descendants().Any(e =>
                (string)e.Attribute("getLabel") == "ControlLabel"))
            throw new Exception("XML 未使用 getLabel 动态回调");

        // 宿主基础设施：未连接 PowerPoint 时获取句柄应安全返回，不抛异常。
        var hostType = typeof(MyRibbon).Assembly.GetType("PresPio.WpfHost", true);
        var handleProp = hostType.GetProperty("HostWindowHandle",
            System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic);
        var handle = (IntPtr)handleProp.GetValue(null);

        var app = new App();
        app.InitializeComponent();
        // COM 加载项必须由显式关闭控制生命周期；默认的 OnLastWindowClose 会在
        // 首个窗体关闭后 Shutdown Application，导致之后所有窗体创建失败。
        if (app.ShutdownMode != System.Windows.ShutdownMode.OnExplicitShutdown)
            throw new Exception($"ShutdownMode 错误：{app.ShutdownMode}");
        // 模拟「关闭一个窗体后再打开另一个」——原 bug 中第二次创建会抛
        // InvalidOperationException「应用程序对象正在关闭」。
        var about1 = new Wpf_About();
        about1.Close();
        var about2 = new Wpf_About();
        about2.Close();
        using var host = new PaneHost();
        // Office 通过 IDispatch 获取任务窗格的 ContentControl。
        var dispatch = System.Runtime.InteropServices.Marshal.GetIDispatchForObject(host);
        System.Runtime.InteropServices.Marshal.Release(dispatch);
        using var colors = new Use_Color();

        // 指南窗格按此清单名读取嵌入的 GuideData.xml，名称必须保持一致。
        const string guideResource = "PresPio.UserData.GuideData.xml";
        var assembly = typeof(MyRibbon).Assembly;
        if (!assembly.GetManifestResourceNames().Contains(guideResource))
            throw new Exception($"缺少嵌入资源 {guideResource}");
        using (var stream = assembly.GetManifestResourceStream(guideResource))
        {
            if (stream == null || !XDocument.Load(stream).Descendants("Scheme").Any())
                throw new Exception("指南数据为空或无法解析");
        }
        Console.WriteLine("功能区、设置窗体、颜色控件初始化通过");
    }
}


