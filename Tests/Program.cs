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
    static void Main(string[] args)
    {
        PowerPointLabsTests.Layout();
        if (args.Contains("--labs-office")) PowerPointLabsTests.Office();
        if (args.Contains("--scale-bar-office")) ScaleBarOfficeTest.Run();
        var geometry = typeof(MyRibbon).Assembly.GetType("PresPio.ScaleBarGeometry", true)
            .GetMethod("Calculate", BindingFlags.Static | BindingFlags.NonPublic);
        if ((float)geometry.Invoke(null, new object[] { 200d, 100d, 10d }) != 20f)
            throw new Exception("比例尺尺寸换算错误");
        try
        {
            geometry.Invoke(null, new object[] { 200d, 100d, 101d });
            throw new Exception("未拒绝超出视野的比例尺");
        }
        catch (TargetInvocationException ex) when (ex.InnerException is ArgumentOutOfRangeException) { }
        var ribbon = new MyRibbon();
        const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Instance;
        typeof(MyRibbon).Assembly.GetType("PresPio.AddinState+Ribbons").GetField("Ribbon1", BindingFlags.Static | BindingFlags.NonPublic).SetValue(null, ribbon);
        new RibbonIcoHelper().GetIcons("PPT");
        string xml = (string)typeof(MyRibbon).GetMethod("Xml", flags).Invoke(ribbon, null);
        var root = XElement.Parse(xml);
        foreach (var group in root.Descendants().GroupBy(e => e.Name.LocalName))
            Console.WriteLine($"{group.Key} {group.Count()}");
        var ns = root.Name.Namespace;
        var nodes = (System.Collections.IDictionary)typeof(MyRibbon).GetField("Nodes", flags).GetValue(ribbon);
        var distinct = nodes.Values.Cast<RibbonNode>().Distinct().ToList();
        if (root.Descendants(ns + "tab").Count() != 2 ||
            root.Descendants(ns + "group").Count() != 7 ||
            root.Descendants(ns + "button").Count() != 342 ||
            root.Descendants(ns + "splitButton").Count() != 20)
            throw new Exception("功能区控件数量不符");
        var bound = distinct.Count(n => typeof(RibbonNode).GetField("Click", flags).GetValue(n) != null);
        // 新增 37 个功能按钮、两个菜单各 9 个联动锚点；等距 2 项、粘贴增强 4 项、
        // 朝向圆心开关 1 项、上下文菜单 15 项、文字强调 2 项、图形效果 5 项。
        if (bound != 360) throw new Exception($"点击绑定数量不符 {bound}");
        foreach (string id in Enum.GetNames<PositionCommand>().Select(name => "position" + name).Append("saveSelectedSlides"))
            if (!ribbon.Nodes.ContainsKey(id) || !root.Descendants(ns + "button").Any(b => (string)b.Attribute("id") == id))
                throw new Exception($"缺少功能区入口 {id}");
        // ShortcutsLab：形状与图片右键菜单复用现有命令。
        var contextMenus = root.Descendants(ns + "contextMenus").ToList();
        var contextEntries = contextMenus.SelectMany(m => m.Elements(ns + "contextMenu")).ToList();
        if (contextMenus.Count != 1 || contextEntries.Count != 2 ||
            contextEntries.Any(menu => menu.Attribute("idMso") == null) ||
            contextEntries.SelectMany(menu => menu.Elements(ns + "button")).Count() != 15)
            throw new Exception("上下文菜单结构不符");
        foreach (string id in new[] { "ctxShapeWidth", "ctxPictureTransparent", "ctxShapeToPicture", "ctxShapeFavorite" })
            if (!ribbon.Nodes.ContainsKey(id) ||
                !contextEntries.SelectMany(menu => menu.Elements(ns + "button")).Any(b => (string)b.Attribute("id") == id))
                throw new Exception($"缺少上下文菜单入口 {id}");
        ShapeToolsTests.Layout(ribbon);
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

        hostType.GetMethod("EnsureApplication", BindingFlags.Static | BindingFlags.NonPublic).Invoke(null, null);
        var app = System.Windows.Application.Current;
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
        // 取色放大镜：创建与关闭不启动采样计时器，生命周期安全。
        var magnifier = new Wpf_Magnifier(_ => { });
        magnifier.Close();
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


