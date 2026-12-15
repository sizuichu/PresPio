using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Xml.Linq;
using Microsoft.Office.Core;

namespace PresPio
{
    public sealed class RibbonNode
    {
        internal readonly string Kind;
        internal RibbonNode(string kind) { Kind = char.ToLowerInvariant(kind[0]) + kind.Substring(1); }
        internal readonly List<RibbonNode> Items = new List<RibbonNode>();
        internal List<RibbonNode> Groups => Items;
        internal string Name, OfficeImageId, ScreenTip, SuperTip, Title;
        private string label;
        internal string Label { get => label; set => Update(ref label, value); }
        internal bool ShowImage, ShowLabel = true;
        internal RibbonControlSize ControlSize;
        internal RibbonNode DialogLauncher;
        internal event EventHandler Click, DialogLauncherClick;
        internal void Invoke() => Click?.Invoke(this, EventArgs.Empty);
        internal void Launch(object sender, EventArgs e) => DialogLauncherClick?.Invoke(this, e);

        internal IRibbonUI UI;
        private bool enabled = true, visible = true, pressed;
        private Image image;
        private void Update<T>(ref T field, T value)
        {
            if (Equals(field, value)) return;
            field = value;
            UI?.Invalidate();
        }
        internal bool Enabled { get => enabled; set => Update(ref enabled, value); }
        internal bool Visible { get => visible; set => Update(ref visible, value); }
        internal bool Checked { get => pressed; set => Update(ref pressed, value); }
        internal Image Image { get => image; set => Update(ref image, value); }
    }

    public partial class MyRibbon
    {
        private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/2009/07/customui";
        private readonly List<RibbonNode> Tabs = new List<RibbonNode>();
        internal readonly List<RibbonNode> ContextMenus = new List<RibbonNode>();
        internal readonly Dictionary<string, RibbonNode> Nodes = new Dictionary<string, RibbonNode>();
        internal void Load(IRibbonUI ui)
        {
            Ribbon1_Load(this, EventArgs.Empty);
            foreach (var node in Nodes.Values) node.UI = ui;
            ui.Invalidate();
        }

        internal string Xml()
        {
            RibbonIcons.Apply(this); // 生成 XML 前先写入自定义 SVG 图标（决定 getImage/imageMso 分支）
            Nodes.Clear();
            var tabs = new XElement(Ns + "tabs");
            foreach (var tab in Tabs) tabs.Add(Render(tab, "tabs"));
            var contextMenus = ContextMenus.Count == 0 ? null
                : new XElement(Ns + "contextMenus", ContextMenus.Select(menu => Render(menu, "contextMenus")));
            return new XElement(Ns + "customUI", new XAttribute("onLoad", "RibbonLoaded"),
                new XElement(Ns + "ribbon", tabs), contextMenus).ToString(SaveOptions.DisableFormatting);
        }

        private XElement Render(RibbonNode node, string parent)
        {
            var kind = node.Kind;
            var id = node.Name;
            // contextMenu 是内置菜单（idMso），不进入 Nodes 回调字典。
            bool standard = kind != "contextMenu";
            if (standard) Nodes.Add(id, node);
            bool menu = parent == "menu";
            if (kind == "separator" && menu) kind = "menuSeparator";
            var element = new XElement(Ns + kind, standard ? new XAttribute("id", id) : new XAttribute("idMso", id));
            if (kind == "menuSeparator") element.SetAttributeValue("title", node.Title);
            if (kind == "separator" || kind == "menuSeparator") return element;
            if (standard) element.SetAttributeValue("getVisible", "IsVisible");
            if (kind == "splitButton")
            {
                element.SetAttributeValue("getEnabled", "IsEnabled");
                element.SetAttributeValue("showLabel", node.ShowLabel);
                var main = new XElement(Ns + "button", new XAttribute("id", id + "_main"));
                Nodes.Add(id + "_main", node);
                Decorate(main, node);
                main.SetAttributeValue("onAction", "ClickControl");
                var list = new XElement(Ns + "menu", new XAttribute("id", id + "_menu"));
                foreach (var item in node.Items) list.Add(Render(item, "menu"));
                element.Add(main, list);
            }
            else
            {
                if (kind == "tab" || kind == "group") element.SetAttributeValue("label", node.Label);
                // contextMenu 自身只接受 idMso 与 getVisible，装饰属性只用于其中的子控件。
                else if (kind != "buttonGroup" && kind != "contextMenu")
                {
                    Decorate(element, node);
                    element.SetAttributeValue("getEnabled", "IsEnabled");
                    if (kind != "checkBox" && !menu)
                    {
                        element.SetAttributeValue("showLabel", node.ShowLabel);
                        element.SetAttributeValue("showImage", node.ShowImage || node.Image != null);
                    }
                    if (kind == "button") element.SetAttributeValue("onAction", "ClickControl");
                    if (kind == "toggleButton" || kind == "checkBox")
                    {
                        element.SetAttributeValue("onAction", "ToggleControl");
                        element.SetAttributeValue("getPressed", "IsPressed");
                    }
                }
                foreach (var item in node.Items) element.Add(Render(item, kind));
                if (node.DialogLauncher != null)
                {
                    var launcher = node.DialogLauncher;
                    launcher.Click -= node.Launch;
                    launcher.Click += node.Launch;
                    Nodes.Add(id + "_dialog", launcher);
                    element.Add(new XElement(Ns + "dialogBoxLauncher",
                        new XElement(Ns + "button", new XAttribute("id", id + "_dialog"),
                            new XAttribute("onAction", "ClickControl"))));
                }
            }
            if (parent == "group" && node.ControlSize == RibbonControlSize.RibbonControlSizeLarge)
                element.SetAttributeValue("size", "large");
            return element;
        }

        private static void Decorate(XElement element, RibbonNode node)
        {
            // 用 getLabel 而非静态 label，使运行时修改 Label（如 checkBox2 切换文案）能被 Invalidate 刷新。
            if (!string.IsNullOrEmpty(node.Label)) element.SetAttributeValue("getLabel", "ControlLabel");
            element.SetAttributeValue("screentip", node.ScreenTip);
            element.SetAttributeValue("supertip", node.SuperTip);
            if (node.Image != null) element.SetAttributeValue("getImage", "ControlImage");
            else element.SetAttributeValue("imageMso", node.OfficeImageId);
        }
    }
}


