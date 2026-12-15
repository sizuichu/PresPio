using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using PresPio.MaterialLibrary;
using WpfMenuItem = System.Windows.Controls.MenuItem;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 素材库 WPF 内容控件（宿主于自定义任务窗格的 ElementHost 中）。
    /// UI 布局对齐源项目 PPTShapeLibrary 的 LibraryView（React 版）：
    /// 顶栏（搜索+排序+库管理菜单）、76px 图标分组侧栏（含新建）、
    /// 类型行（全部/形状/样式）、二级分类行（全部胶囊+下拉）、状态行、
    /// 最近使用横条（Top6）、双列卡片网格、空态提示。
    /// 缩略图从 items\{id}\preview.png 加载，与源插件数据格式一致。
    /// </summary>
    public partial class Wpf_MaterialLibrary : UserControl
    {
        private string _group = "全部";
        private string _category = "全部";
        private string _kind = "全部";
        private string _sort = "最新";
        private bool _trashMode;
        private bool _suppressCategoryEvent;
        private const string HostKey = "MaterialLibraryPanel";
        /// <summary>与原版一致：这些分组没有 形状/样式 类型区分。</summary>
        private static readonly string[] FixedKindGroups = { "素材", "文字", "背景", "图例" };
        private static readonly Color Accent = Color.FromRgb(0x2B, 0x6C, 0xB0);

        public Wpf_MaterialLibrary()
        {
            InitializeComponent();
            MaterialCaptureService.Initialize(() => AddinState.PowerPointAddIn?.Application);
            LoadGroups();
            LoadCategories();
            UpdateFilterRows();
            InitSort();
            RefreshList();
        }

        // ---------------- 分组 / 分类 / 类型 ----------------

        private void LoadGroups()
        {
            GroupPanel.Children.Clear();
            var groups = new List<string> { "全部" };
            groups.AddRange(MaterialLibraryService.GetUserGroups());
            foreach (var g in groups) GroupPanel.Children.Add(BuildSideButton(g));
        }

        private Button BuildSideButton(string g)
        {
            bool active = g == _group && !_trashMode;
            var glyph = new TextBlock { FontSize = 14, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
            switch (g)
            {
                case "我的": glyph.Text = "\uE735"; glyph.FontFamily = new FontFamily("Segoe MDL2 Assets"); break;
                case "模板": glyph.Text = "▦"; glyph.FontFamily = new FontFamily("Segoe UI Symbol"); break;
                case "素材": glyph.Text = "▤"; glyph.FontFamily = new FontFamily("Segoe UI Symbol"); break;
                case "文字": glyph.Text = "文"; break;
                case "背景": glyph.Text = "▩"; glyph.FontFamily = new FontFamily("Segoe UI Symbol"); break;
                case "图例": glyph.Text = "◐"; glyph.FontFamily = new FontFamily("Segoe UI Symbol"); break;
                default: glyph.Text = "\uE8B7"; glyph.FontFamily = new FontFamily("Segoe MDL2 Assets"); break;
            }
            glyph.Foreground = active ? Brushes.White : new SolidColorBrush(Color.FromRgb(0x66, 0x66, 0x66));

            var iconBox = new Border
            {
                Width = 34,
                Height = 34,
                CornerRadius = new CornerRadius(10),
                Background = active ? new SolidColorBrush(Accent) : Brushes.Transparent,
                Child = glyph
            };
            var label = new TextBlock
            {
                Text = g,
                FontSize = 11,
                Margin = new Thickness(0, 3, 0, 0),
                Foreground = active ? new SolidColorBrush(Accent) : new SolidColorBrush(Color.FromRgb(0x55, 0x55, 0x55)),
                FontWeight = active ? FontWeights.SemiBold : FontWeights.Normal,
                HorizontalAlignment = HorizontalAlignment.Center,
                TextTrimming = TextTrimming.CharacterEllipsis,
                MaxWidth = 68
            };
            var content = new StackPanel { Margin = new Thickness(0, 2, 0, 4) };
            content.Children.Add(iconBox);
            content.Children.Add(label);

            var btn = new Button
            {
                Content = content,
                Cursor = Cursors.Hand,
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                Padding = new Thickness(0),
                Margin = new Thickness(2, 0, 2, 2),
                ToolTip = g
            };
            btn.Click += (s, e) => SwitchGroup(g);
            return btn;
        }

        private void SwitchGroup(string g)
        {
            _group = g;
            _kind = "全部"; // 与原版一致：切组默认看全部类型
            _trashMode = false;
            LoadGroups();
            LoadCategories();
            UpdateFilterRows();
            RefreshList();
        }

        private void LoadCategories()
        {
            var cats = MaterialLibraryService.GetAllCategories();
            _suppressCategoryEvent = true;
            try
            {
                CmbCategory.ItemsSource = cats;
                CmbCategory.SelectedItem = (_category != "全部" && cats.Contains(_category)) ? _category : null;
            }
            finally { _suppressCategoryEvent = false; }
            CatAll.Tag = _category == "全部" ? "Selected" : null;
            UpdateCatHint();
        }

        private void UpdateCatHint()
        {
            if (CatHint != null)
                CatHint.Visibility = CmbCategory.SelectedItem == null ? Visibility.Visible : Visibility.Collapsed;
        }

        private void CatAll_Click(object sender, RoutedEventArgs e)
        {
            _category = "全部";
            LoadCategories();
            RefreshList();
        }

        private void CmbCategory_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressCategoryEvent) return;
            _category = (CmbCategory.SelectedItem as string) ?? "全部";
            CatAll.Tag = _category == "全部" ? "Selected" : null;
            UpdateCatHint();
            RefreshList();
        }

        private void TypeAll_Click(object sender, RoutedEventArgs e) => SetKind("全部");
        private void TypeShape_Click(object sender, RoutedEventArgs e) => SetKind("Shape");
        private void TypeStyle_Click(object sender, RoutedEventArgs e) => SetKind("Style");

        private void SetKind(string k)
        {
            if (_kind == k) return;
            _kind = k;
            UpdateFilterRows();
            RefreshList();
        }

        private void UpdateFilterRows()
        {
            bool showType = !_trashMode && _group != "全部" && Array.IndexOf(FixedKindGroups, _group) < 0;
            TypeRow.Visibility = showType ? Visibility.Visible : Visibility.Collapsed;
            TypeAll.Tag = _kind == "全部" ? "Selected" : null;
            TypeShape.Tag = _kind == "Shape" ? "Selected" : null;
            TypeStyle.Tag = _kind == "Style" ? "Selected" : null;
        }

        private void InitSort()
        {
            foreach (var item in CmbSort.Items.OfType<ComboBoxItem>())
                if (item.Content.ToString() == _sort) CmbSort.SelectedItem = item;
        }

        // ---------------- 列表 ----------------

        private void RefreshList()
        {
            // XAML 中 CmbSort 的 IsSelected="True" 会在 InitializeComponent 期间触发
            // SelectionChanged，此时 ItemsGrid/TxtStatus 尚未创建，早退避免 NRE；
            // 构造函数末尾会显式调用本方法完成首次加载。
            if (ItemsGrid == null || TxtStatus == null || TxtCount == null) return;
            try
            {
                var settings = MaterialLibraryService.LoadSettings();
                settings.LastGroup = _group == "全部" ? null : _group;
                settings.LastCategory = _category == "全部" ? null : _category;
                settings.Sort = _sort;
                settings.Save();

                List<LibMeta> metas;
                if (_trashMode) metas = MaterialLibraryService.ListTrash();
                else metas = MaterialLibraryService.Query(_group, _category, _kind, TxtSearch.Text.Trim(), _sort);

                var vms = new List<LibItemVm>();
                foreach (var m in metas) vms.Add(BuildVm(m));
                ItemsGrid.ItemsSource = vms;
                TxtCount.Text = "共 " + vms.Count + " 项";
                TxtStatus.Text = _trashMode ? "回收站（右键可恢复/彻底删除）" : "单击卡片插入";

                // 空态提示（对齐原版）
                bool filtered = _group != "全部" || _category != "全部" || _kind != "全部" || TxtSearch.Text.Trim().Length > 0;
                EmptyTitle.Text = _trashMode ? "回收站为空"
                    : filtered ? "没有符合筛选条件的素材" : "素材库还是空的";
                EmptyHint.Text = _trashMode ? "删除的素材会暂存在回收站，右键卡片可恢复"
                    : filtered ? "试试清空搜索词、切换分组 / 分类"
                    : "在演示文稿中选中形状，点上方「＋收藏形状」等按钮收录素材";
                EmptyState.Visibility = vms.Count == 0 ? Visibility.Visible : Visibility.Collapsed;

                // 最近使用横条：仅全部视图且无筛选时显示 Top6（对齐原版 recentTop）
                bool showRecent = !_trashMode && !filtered;
                RecentRow.Visibility = showRecent ? Visibility.Visible : Visibility.Collapsed;
                if (showRecent)
                {
                    var recents = MaterialLibraryService.Query("全部", "全部", "全部", "", "最近使用").Take(6).ToList();
                    var rvms = new List<LibItemVm>();
                    foreach (var m in recents) rvms.Add(BuildVm(m));
                    RecentList.ItemsSource = rvms;
                }
            }
            catch (Exception ex)
            {
                TxtStatus.Text = "加载失败：" + ex.Message;
            }
        }

        private static LibItemVm BuildVm(LibMeta m)
        {
            var vm = new LibItemVm
            {
                Meta = m,
                Name = m.Name,
                Group = m.GetGroup(),
                Category = m.GetCategory(),
                KindLabel = m.Kind,
                UseInfo = m.UseCount > 0 ? ("用" + m.UseCount + "次") : ""
            };
            var png = MaterialLibraryService.LoadPreviewImage(m.Id);
            if (png != null && png.Length > 0)
            {
                try
                {
                    var bmp = new BitmapImage();
                    using (var ms = new MemoryStream(png))
                    {
                        bmp.BeginInit();
                        bmp.CacheOption = BitmapCacheOption.OnLoad;
                        bmp.StreamSource = ms;
                        bmp.DecodePixelWidth = 240;
                        bmp.EndInit();
                        bmp.Freeze();
                    }
                    vm.Preview = bmp;
                }
                catch { }
            }
            return vm;
        }

        // ---------------- 筛选交互 ----------------

        private void TxtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (SearchHint != null)
                SearchHint.Visibility = string.IsNullOrEmpty(TxtSearch.Text) ? Visibility.Visible : Visibility.Collapsed;
            RefreshList();
        }

        private void CmbSort_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var item = CmbSort.SelectedItem as ComboBoxItem;
            if (item == null) return;
            _sort = item.Content.ToString();
            RefreshList();
        }

        // ---------------- 收藏 ----------------

        private void BtnCollect_Click(object sender, RoutedEventArgs e)
        {
            string id = MaterialCaptureService.CollectSelection();
            if (id != null) { TxtStatus.Text = "已收藏"; RefreshList(); LoadCategories(); LoadGroups(); }
        }

        private void BtnCollectPage_Click(object sender, RoutedEventArgs e)
        {
            string id = MaterialCaptureService.CollectCurrentPage();
            if (id != null) { TxtStatus.Text = "已收藏整页"; RefreshList(); LoadCategories(); }
        }

        private void BtnCollectClip_Click(object sender, RoutedEventArgs e)
        {
            string id = MaterialCaptureService.CollectClipboard();
            if (id != null) { TxtStatus.Text = "已收藏剪贴板形状"; RefreshList(); LoadCategories(); }
        }

        private void BtnCollectStyle_Click(object sender, RoutedEventArgs e)
        {
            string id = MaterialCaptureService.CollectStyle();
            if (id != null) { TxtStatus.Text = "已收藏样式"; RefreshList(); LoadCategories(); }
        }

        // ---------------- 库管理（⋯ 菜单） ----------------

        private void BtnMore_Click(object sender, RoutedEventArgs e)
        {
            var menu = new ContextMenu();
            menu.Items.Add(MenuItem(_trashMode ? "退出回收站" : "回收站", (s, ev) => ToggleTrash()));
            menu.Items.Add(MenuItem("导入素材包…", (s, ev) => BtnImportPack_Click(s, ev)));
            menu.Items.Add(MenuItem("去重清理…", (s, ev) => ShowDupes()));
            menu.Items.Add(MenuItem("关于素材库", (s, ev) => BtnAbout_Click(s, ev)));
            menu.PlacementTarget = BtnMore;
            menu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
            menu.IsOpen = true;
        }

        private void ToggleTrash()
        {
            _trashMode = !_trashMode;
            LoadGroups();
            UpdateFilterRows();
            TxtStatus.Text = _trashMode ? "回收站（右键可恢复/彻底删除）" : "单击卡片插入";
            RefreshList();
        }

        private void ShowDupes()
        {
            var dups = MaterialLibraryService.FindExactDuplicates();
            var multi = dups.Where(g => g.Count > 1).ToList();
            int redundant = multi.Sum(g => g.Count - 1);
            if (multi.Count == 0)
                System.Windows.MessageBox.Show("未发现完全重复的素材。", "去重清理", MessageBoxButton.OK, MessageBoxImage.Information);
            else
                System.Windows.MessageBox.Show(
                    "发现 " + multi.Count + " 组完全重复的素材，冗余 " + redundant + " 条。\n\n可在卡片右键「删除（移入回收站）」手动清理。",
                    "去重清理", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void BtnNewGroup_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new InputDialog("新建一级分组", "");
            if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.InputText))
            {
                try { MaterialLibraryService.CreateUserGroup(dlg.InputText.Trim()); }
                catch (Exception ex) { TxtStatus.Text = "创建失败：" + ex.Message; }
                LoadGroups();
            }
        }

        private void BtnImportPack_Click(object sender, RoutedEventArgs e)
        {
            using (var dlg = new System.Windows.Forms.OpenFileDialog
            {
                Title = "导入素材包",
                Filter = "素材包 (*.ppack.zip;*.zip)|*.ppack.zip;*.zip|全部文件 (*.*)|*.*",
                Multiselect = true
            })
            {
                if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
                int total = 0, totalConflicts = 0; string lastError = null;
                foreach (var file in dlg.FileNames)
                {
                    var imported = PackService.ImportPack(file, out int conflicts, out string error, out var meta);
                    if (imported > 0) { total += imported; totalConflicts += conflicts; }
                    if (error != null && imported == 0) lastError = error;
                }
                if (total > 0)
                    TxtStatus.Text = $"导入 {total} 条素材包内容" + (totalConflicts > 0 ? $"（{totalConflicts} 条 id 冲突已重写）" : "");
                else
                    TxtStatus.Text = lastError ?? "未导入任何条目";
                RefreshList();
                LoadCategories();
            }
        }

        private void BtnAbout_Click(object sender, RoutedEventArgs e)
        {
            System.Windows.MessageBox.Show(
                "素材库（移植自 PPTShapeLibrary 素材管理功能）\n" +
                "存储目录：" + MaterialLibraryService.RootDir + "\n" +
                "收藏形状/整页/剪贴板 → 单击卡片插入 → 右键管理 → 回收站恢复。",
                "关于素材库", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        // ---------------- 卡片交互 ----------------

        private void Card_Click(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            string id = border?.Tag as string;
            if (string.IsNullOrEmpty(id)) return;

            if (e.ChangedButton == MouseButton.Right)
            {
                ShowContextMenu(border, id);
                return;
            }

            if (_trashMode) return;

            var meta = MaterialLibraryService.LoadMeta(id);
            if (meta != null && meta.Kind == "Style")
            {
                TxtStatus.Text = "样式条目请右键「应用样式到选中形状」";
                return;
            }

            if (e.ClickCount >= 2 || MaterialLibraryService.LoadSettings().ClickToInsert)
            {
                var ok = MaterialCaptureService.Insert(id, out string error);
                TxtStatus.Text = ok ? "已插入" : (error ?? "插入失败");
            }
        }

        private void RecentItem_Click(object sender, RoutedEventArgs e)
        {
            var vm = (sender as FrameworkElement)?.DataContext as LibItemVm;
            if (vm?.Meta == null) return;
            if (vm.Meta.Kind == "Style")
            {
                var ok = MaterialCaptureService.ApplyStyle(vm.Meta.Id, out string err);
                TxtStatus.Text = ok ? "样式已应用" : (err ?? "应用失败");
            }
            else
            {
                var ok = MaterialCaptureService.Insert(vm.Meta.Id, out string err);
                TxtStatus.Text = ok ? "已插入" : (err ?? "插入失败");
            }
        }

        private void ShowContextMenu(Border card, string id)
        {
            var menu = new ContextMenu();
            var meta = MaterialLibraryService.LoadMeta(id);

            if (_trashMode)
            {
                menu.Items.Add(MenuItem("恢复", (s, e) =>
                {
                    TxtStatus.Text = MaterialLibraryService.RestoreTrashItem(id) ? "已恢复" : "恢复失败";
                    RefreshList();
                }));
                menu.Items.Add(MenuItem("彻底删除", (s, e) =>
                {
                    if (System.Windows.MessageBox.Show("彻底删除不可恢复，确认？", "素材库", MessageBoxButton.YesNo) == MessageBoxResult.Yes)
                    {
                        MaterialLibraryService.HardDelete(id);
                        RefreshList();
                    }
                }));
            }
            else
            {
                if (meta != null && meta.Kind == "Style")
                {
                    menu.Items.Add(MenuItem("应用样式到选中形状", (s, e) =>
                    {
                        var ok = MaterialCaptureService.ApplyStyle(id, out string error);
                        TxtStatus.Text = ok ? "样式已应用" : (error ?? "应用失败");
                    }));
                    menu.Items.Add(new Separator());
                }
                menu.Items.Add(MenuItem("重命名…", (s, e) =>
                {
                    var dlg = new InputDialog("重命名素材", meta?.Name ?? "");
                    if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.InputText))
                    {
                        MaterialLibraryService.RenameItem(id, dlg.InputText);
                        RefreshList();
                    }
                }));
                menu.Items.Add(MenuItem("导出素材包…", (s, e) =>
                {
                    using (var dlg = new System.Windows.Forms.SaveFileDialog
                    {
                        Title = "导出素材包",
                        FileName = (meta?.Name ?? "素材") + ".ppack.zip",
                        Filter = "素材包 (*.ppack.zip)|*.ppack.zip"
                    })
                    {
                        if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
                        if (PackService.ExportPack(new[] { id }, dlg.FileName, out string error))
                            TxtStatus.Text = "已导出素材包：" + dlg.FileName;
                        else
                            TxtStatus.Text = error ?? "导出失败";
                    }
                }));
                menu.Items.Add(MenuItem("移动到分组…", (s, e) => ShowPickList("选择分组", MaterialLibraryService.GetUserGroups(),
                    g => { MaterialLibraryService.SetGroup(id, g); RefreshList(); })));
                menu.Items.Add(MenuItem("移动到分类…", (s, e) => ShowPickList("选择分类", MaterialLibraryService.GetAllCategories(),
                    c => { MaterialLibraryService.SetCategory(id, c); RefreshList(); LoadCategories(); })));
                menu.Items.Add(new Separator());
                menu.Items.Add(MenuItem("打开所在文件夹", (s, e) =>
                {
                    try { System.Diagnostics.Process.Start("explorer.exe", MaterialLibraryService.ItemsDir); } catch { }
                }));
                menu.Items.Add(MenuItem("删除（移入回收站）", (s, e) =>
                {
                    if (System.Windows.MessageBox.Show("删除后可在回收站恢复。确认？", "素材库", MessageBoxButton.YesNo) == MessageBoxResult.Yes)
                    {
                        MaterialLibraryService.DeleteItem(id);
                        RefreshList();
                    }
                }));
            }
            menu.PlacementTarget = card;
            menu.IsOpen = true;
        }

        private WpfMenuItem MenuItem(string header, RoutedEventHandler click)
        {
            var item = new WpfMenuItem { Header = header };
            item.Click += click;
            return item;
        }

        private void ShowPickList(string title, List<string> options, Action<string> onPick)
        {
            var win = new Window { Title = title, Width = 320, Height = 400,
                WindowStartupLocation = WindowStartupLocation.CenterScreen };
            var list = new ListBox { Margin = new Thickness(10) };
            foreach (var o in options) list.Items.Add(o);
            list.MouseDoubleClick += (s, e) =>
            {
                if (list.SelectedItem is string v) { onPick(v); win.Close(); }
            };
            win.Content = list;
            win.ShowDialog();
        }
    }
}
