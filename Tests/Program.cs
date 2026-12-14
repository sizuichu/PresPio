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
        typeof(MyRibbon).Assembly.GetType("PresPio.Globals+Ribbons").GetField("Ribbon1", BindingFlags.Static | BindingFlags.NonPublic).SetValue(null, ribbon);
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
        new App().InitializeComponent();
        _ = new Wpf_About();
        using var host = new PaneHost();
        // Office 通过 IDispatch 获取任务窗格的 ContentControl。
        var dispatch = System.Runtime.InteropServices.Marshal.GetIDispatchForObject(host);
        System.Runtime.InteropServices.Marshal.Release(dispatch);
        using var colors = new Use_Color();
        Console.WriteLine("功能区、设置窗体、颜色控件初始化通过");
    }
}


