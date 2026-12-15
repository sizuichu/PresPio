using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using PresPio.MaterialLibrary;

namespace PresPio.MaterialLibrary
{
    /// <summary>
    /// 素材收藏/插入引擎。移植自 PPTShapeLibrary.ShapeExporter 的核心算法。
    /// 关键机制全部保留：
    ///   1. 形状收藏走 Copy→Paste 到临时文稿 + 归一到 (0,0) + 缩略图导出 + 存为 shape.pptx；
    ///   2. 设计唯一改名（Lib{id}-*）+ 主题色表复制，保证插入到任意主题文稿不变色；
    ///   3. 点击插入：剪贴板快照→清剪贴板→Copy/退避重试/Paste→还原剪贴板→超大等比缩放→居中→选中；
    ///   4. 整页快照走 Slides.InsertFromFile（不碰剪贴板），Index 语义=插到第 Index 页之后；
    ///   5. 库文稿句柄池，空闲回收，库变更前强制关闭避免占用。
    /// 通过 Initialize 注入 Application 获取器，避免与宿主强耦合。
    /// </summary>
    public static class MaterialCaptureService
    {
        private static Func<PowerPoint.Application> _appProvider;
        private static readonly object PoolLock = new object();
        private static readonly Dictionary<string, PoolEntry> LibPool = new Dictionary<string, PoolEntry>();
        private const int PoolMax = 4;
        private static readonly TimeSpan IdleTtl = TimeSpan.FromSeconds(5);

        private class PoolEntry
        {
            public PowerPoint.Presentation Pres;
            public DateTime LastUsed;
        }

        public static void Initialize(Func<PowerPoint.Application> appProvider)
        {
            _appProvider = appProvider;
            MaterialLibraryService.LibraryWillMutate += () => SweepPool(true);
        }

        private static PowerPoint.Application App
        {
            get
            {
                var app = _appProvider?.Invoke();
                if (app == null) throw new InvalidOperationException("PowerPoint 未就绪。");
                return app;
            }
        }

        // ---------------- 库文稿句柄池 ----------------

        private static PowerPoint.Presentation OpenLibraryPresentation(string path)
        {
            lock (PoolLock)
            {
                SweepPool(false);
                if (LibPool.TryGetValue(path, out var entry) && entry.Pres != null)
                {
                    entry.LastUsed = DateTime.Now;
                    return entry.Pres;
                }
                var pres = App.Presentations.Open(path, MsoTriState.msoTrue, MsoTriState.msoFalse, MsoTriState.msoFalse);
                if (LibPool.Count >= PoolMax) SweepPool(true);
                LibPool[path] = new PoolEntry { Pres = pres, LastUsed = DateTime.Now };
                return pres;
            }
        }

        private static void SweepPool(bool forceAll)
        {
            lock (PoolLock)
            {
                var now = DateTime.Now;
                foreach (var key in LibPool.Keys.ToList())
                {
                    var e = LibPool[key];
                    bool close = forceAll || (now - e.LastUsed) > IdleTtl;
                    if (close)
                    {
                        try { e.Pres?.Close(); } catch { }
                        LibPool.Remove(key);
                    }
                }
            }
        }

        /// <summary>当前用户文稿（绝不返回库条目文件，防止整稿工具误改收藏）。</summary>
        private static PowerPoint.Presentation ActiveUserPresentation()
        {
            try
            {
                var root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "iDeskPlus", "MaterialLibrary");
                var app = App;
                var active = app.ActivePresentation;
                if (active != null)
                {
                    string full = SafeFullName(active);
                    if (string.IsNullOrEmpty(full) || !full.StartsWith(root, StringComparison.OrdinalIgnoreCase)) return active;
                }
                for (int i = 1; i <= app.Presentations.Count; i++)
                {
                    var p = app.Presentations[i];
                    string full = SafeFullName(p);
                    if (string.IsNullOrEmpty(full) || !full.StartsWith(root, StringComparison.OrdinalIgnoreCase)) return p;
                }
            }
            catch { }
            return null;
        }

        private static string SafeFullName(PowerPoint.Presentation p)
        {
            try { return p.FullName; } catch { return null; }
        }

        // ---------------- 收藏 ----------------

        /// <summary>收藏当前选中的形状/组合。返回新条目 id，失败返回 null。</summary>
        public static string CollectSelection(string name = null)
        {
            PowerPoint.Presentation tempPres = null;
            string id = MaterialLibraryService.NewId();
            try
            {
                var app = App;
                if (app.ActiveWindow == null) throw new InvalidOperationException("请先打开演示文稿。");
                var selection = app.ActiveWindow.Selection;
                if (selection == null || selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes || selection.ShapeRange.Count == 0)
                    throw new InvalidOperationException("请先选中要收藏的形状。");
                var range = selection.ShapeRange;

                // 去重提示
                if (!string.IsNullOrEmpty(MaterialLibraryService.FindDuplicate("Shape", range.Count, SumW(range), SumH(range))))
                {
                    if (MessageBox.Show("检测到可能重复的收藏。仍要收藏吗？", "素材库",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return null;
                }

                MaterialLibraryService.CreateItemDir(id);
                tempPres = app.Presentations.Add(MsoTriState.msoFalse);
                tempPres.PageSetup.SlideSize = PowerPoint.PpSlideSizeType.ppSlideSizeOnScreen;
                var slide = tempPres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);

                var clip = ClipboardGuard.Snapshot();
                PowerPoint.ShapeRange pasted;
                try { pasted = CopyPasteWithRetry(() => range.Copy(), slide.Shapes); }
                finally { ClipboardGuard.Restore(clip); }

                // 设计唯一改名 + 主题色复制（颜色一致性根基）
                try { MakeDesignUniqueForLibrary(tempPres, id); } catch { }
                try { CopyThemeColors(CurrentMaster(), tempPres); } catch { }

                // 归一化到 (0,0)
                float minL = float.MaxValue, minT = float.MaxValue;
                foreach (PowerPoint.Shape s in pasted)
                {
                    minL = Math.Min((float)s.Left, minL);
                    minT = Math.Min((float)s.Top, minT);
                }
                foreach (PowerPoint.Shape s in pasted) { s.Left -= minL; s.Top -= minT; }

                // 缩略图：从库文稿内已归一化的形状导出（与插入内容一致）
                string tmpPng = Path.Combine(MaterialLibraryService.ItemsDir, id + "_tmp.png");
                try
                {
                    pasted.Export(tmpPng, PowerPoint.PpShapeFormat.ppShapeFormatPNG);
                    MaterialLibraryService.SavePreviewImage(id, File.ReadAllBytes(tmpPng));
                }
                catch { }
                finally { TryDelete(tmpPng); }

                // 保存库文件
                tempPres.SaveAs(MaterialLibraryService.ShapeFile(id), PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);

                var meta = new LibMeta
                {
                    Id = id,
                    Name = string.IsNullOrWhiteSpace(name) ? GetAutoName(range) + " " + DateTime.Now.ToString("MM-dd HH:mm") : name.Trim(),
                    Kind = "Shape",
                    CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    ShapeCount = range.Count,
                    SourceSlide = SourceInfo(),
                    Group = MaterialLibraryService.LoadSettings().LastGroup ?? LibMeta.DefaultGroup,
                    Category = MaterialLibraryService.LoadSettings().LastCategory ?? "未分类",
                    ColorHex = GetPrimaryColorHex(range),
                    LastUsedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    SortOrder = Environment.TickCount,
                    Width = SumW(range),
                    Height = SumH(range)
                };
                MaterialLibraryService.SaveMeta(meta);
                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("收藏失败：" + ex.Message, "素材库", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
            finally
            {
                if (tempPres != null) { try { tempPres.Close(); } catch { } }
            }
        }

        /// <summary>收藏当前整页（含背景/版式，以页为单位插入）。返回新条目 id。</summary>
        public static string CollectCurrentPage(string name = null)
        {
            PowerPoint.Presentation tempPres = null;
            string id = MaterialLibraryService.NewId();
            try
            {
                var app = App;
                if (app.ActiveWindow == null) throw new InvalidOperationException("请先打开演示文稿。");
                var slide = app.ActiveWindow.View.Slide;
                if (slide == null) throw new InvalidOperationException("当前没有可用幻灯片。");

                MaterialLibraryService.CreateItemDir(id);
                tempPres = app.Presentations.Add(MsoTriState.msoFalse);
                // 保留源页面尺寸，防止 16:9 被压成 4:3
                try
                {
                    var srcPres = ActiveUserPresentation();
                    tempPres.PageSetup.SlideWidth = srcPres.PageSetup.SlideWidth;
                    tempPres.PageSetup.SlideHeight = srcPres.PageSetup.SlideHeight;
                }
                catch { }

                var clip = ClipboardGuard.Snapshot();
                try
                {
                    slide.Copy();
                    System.Threading.Thread.Sleep(120);
                    tempPres.Slides.Paste();
                }
                finally { ClipboardGuard.Restore(clip); }

                int pageIdx = 1;
                try { pageIdx = slide.SlideIndex; } catch { }
                var target = tempPres.Slides[1];
                try { MakeDesignUniqueForLibrary(tempPres, id); } catch { }
                try { CopyThemeColors(CurrentMaster(), tempPres); } catch { }

                string tmpPng = Path.Combine(MaterialLibraryService.ItemsDir, id + "_tmp.png");
                try
                {
                    target.Export(tmpPng, "PNG", 960, 0);
                    MaterialLibraryService.SavePreviewImage(id, File.ReadAllBytes(tmpPng));
                }
                catch { }
                finally { TryDelete(tmpPng); }

                tempPres.SaveAs(MaterialLibraryService.ShapeFile(id), PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);

                var settings = MaterialLibraryService.LoadSettings();
                var meta = new LibMeta
                {
                    Id = id,
                    Name = string.IsNullOrWhiteSpace(name) ? "整页 " + DateTime.Now.ToString("MM-dd HH:mm") : name.Trim(),
                    Kind = "Shape",
                    CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    ShapeCount = 0,
                    SnapshotPage = true,
                    SourceSlide = SourceInfo(),
                    Group = settings.LastGroup ?? LibMeta.DefaultGroup,
                    Category = settings.LastCategory ?? "未分类",
                    LastUsedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    SortOrder = Environment.TickCount
                };
                MaterialLibraryService.SaveMeta(meta);
                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("收藏整页失败：" + ex.Message, "素材库");
                return null;
            }
            finally
            {
                if (tempPres != null) { try { tempPres.Close(); } catch { } }
            }
        }

        /// <summary>收藏剪贴板中的形状（无需预选）。返回新条目 id。</summary>
        public static string CollectClipboard(string name = null)
        {
            PowerPoint.Presentation tempPres = null;
            string id = MaterialLibraryService.NewId();
            try
            {
                var app = App;
                MaterialLibraryService.CreateItemDir(id);
                tempPres = app.Presentations.Add(MsoTriState.msoFalse);
                tempPres.PageSetup.SlideSize = PowerPoint.PpSlideSizeType.ppSlideSizeOnScreen;
                var slide = tempPres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);

                PowerPoint.ShapeRange pasted = null;
                for (int i = 1; i <= 5 && pasted == null; i++)
                {
                    try { pasted = slide.Shapes.Paste(); }
                    catch { System.Threading.Thread.Sleep(60 * i); }
                }
                if (pasted == null || pasted.Count == 0) throw new InvalidOperationException("剪贴板中没有可收藏的形状。");

                try { MakeDesignUniqueForLibrary(tempPres, id); } catch { }
                float minL = float.MaxValue, minT = float.MaxValue;
                foreach (PowerPoint.Shape s in pasted) { minL = Math.Min(minL, (float)s.Left); minT = Math.Min(minT, (float)s.Top); }
                foreach (PowerPoint.Shape s in pasted) { s.Left -= minL; s.Top -= minT; }

                string tmpPng = Path.Combine(MaterialLibraryService.ItemsDir, id + "_tmp.png");
                try
                {
                    pasted.Export(tmpPng, PowerPoint.PpShapeFormat.ppShapeFormatPNG);
                    MaterialLibraryService.SavePreviewImage(id, File.ReadAllBytes(tmpPng));
                }
                catch { }
                finally { TryDelete(tmpPng); }

                tempPres.SaveAs(MaterialLibraryService.ShapeFile(id), PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation);
                var settings = MaterialLibraryService.LoadSettings();
                var meta = new LibMeta
                {
                    Id = id,
                    Name = string.IsNullOrWhiteSpace(name) ? "剪贴板形状 " + DateTime.Now.ToString("MM-dd HH:mm") : name.Trim(),
                    Kind = "Shape", CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    ShapeCount = pasted.Count, SourceSlide = "剪贴板",
                    Group = settings.LastGroup ?? LibMeta.DefaultGroup,
                    Category = settings.LastCategory ?? "未分类",
                    LastUsedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    SortOrder = Environment.TickCount, Width = SumW(pasted), Height = SumH(pasted)
                };
                MaterialLibraryService.SaveMeta(meta);
                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("收藏剪贴板失败：" + ex.Message, "素材库");
                return null;
            }
            finally
            {
                if (tempPres != null) { try { tempPres.Close(); } catch { } }
            }
        }

        // ---------------- 插入 ----------------

        /// <summary>点击插入：形状→Copy/Paste，整页快照→InsertFromFile。返回是否成功。</summary>
        public static bool Insert(string id, out string error)
        {
            error = null;
            var meta = MaterialLibraryService.LoadMeta(id);
            if (meta == null) { error = "收藏条目不存在。"; return false; }
            if (meta.SnapshotPage) return InsertPageSnapshot(id, "after", out error);

            try
            {
                var app = App;
                string path = MaterialLibraryService.ShapeFile(id);
                if (!File.Exists(path)) { error = "收藏文件不存在，可能已被移动或删除。"; return false; }

                var libPres = OpenLibraryPresentation(path);
                var slide = libPres.Slides[1];
                if (slide.Shapes.Count == 0) { error = "该收藏没有可插入的形状。"; return false; }

                int[] idx = Enumerable.Range(1, slide.Shapes.Count).ToArray();
                PowerPoint.ShapeRange range = slide.Shapes.Range(idx);

                var userPres = ActiveUserPresentation() ?? app.ActivePresentation;
                if (userPres == null) { error = "请先新建或打开演示文稿。"; return false; }
                PowerPoint.Shapes targetShapes = app.ActiveWindow.View.Slide.Shapes;

                var clip = ClipboardGuard.Snapshot();
                PowerPoint.ShapeRange pasted;
                try { pasted = CopyPasteWithRetry(() => range.Copy(), targetShapes); }
                finally { ClipboardGuard.Restore(clip); }

                float sw = userPres.PageSetup.SlideWidth, sh = userPres.PageSetup.SlideHeight;
                float minL = float.MaxValue, minT = float.MaxValue, maxR = float.MinValue, maxB = float.MinValue;
                RecalcBounds(pasted, ref minL, ref minT, ref maxR, ref maxB);

                float groupW = maxR - minL, groupH = maxB - minT;
                float maxW = sw * 0.9f, maxH = sh * 0.9f;
                if (groupW > maxW || groupH > maxH)
                {
                    float scale = Math.Min(maxW / groupW, maxH / groupH);
                    pasted.ScaleWidth(scale, MsoTriState.msoFalse, MsoScaleFrom.msoScaleFromMiddle);
                    pasted.ScaleHeight(scale, MsoTriState.msoFalse, MsoScaleFrom.msoScaleFromMiddle);
                    minL = float.MaxValue; minT = float.MaxValue; maxR = float.MinValue; maxB = float.MinValue;
                    RecalcBounds(pasted, ref minL, ref minT, ref maxR, ref maxB);
                }

                if (MaterialLibraryService.LoadSettings().InsertPosition != "original")
                {
                    float dx = (sw - (maxR - minL)) / 2f - minL;
                    float dy = (sh - (maxB - minT)) / 2f - minT;
                    foreach (PowerPoint.Shape s in pasted) { s.Left += dx; s.Top += dy; }
                }

                MaterialLibraryService.TouchUsed(id);
                try { pasted.Select(); } catch { }
                return true;
            }
            catch (Exception ex)
            {
                error = "插入失败：" + ex.Message;
                return false;
            }
        }

        /// <summary>整页插入：唯一通道 Slides.InsertFromFile，不碰剪贴板。position: after / end / newDoc。</summary>
        public static bool InsertPageSnapshot(string id, string position, out string error)
        {
            error = null;
            string pos = string.IsNullOrWhiteSpace(position) ? "after" : position;
            bool newDoc = pos == "newDoc";
            string shapePath = MaterialLibraryService.ShapeFile(id);
            try
            {
                var app = App;
                if (!newDoc && app.Presentations.Count == 0) { error = "请先新建或打开演示文稿。"; return false; }
                if (!File.Exists(shapePath)) { error = "整页文件缺失。"; return false; }

                if (newDoc)
                {
                    var np = app.Presentations.Add(MsoTriState.msoTrue);
                    int before = np.Slides.Count;
                    np.Slides.InsertFromFile(shapePath, before, 1, 1);
                    for (int i = before; i >= 1; i--) { try { np.Slides[i].Delete(); } catch { } }
                }
                else
                {
                    var pres = ActiveUserPresentation() ?? app.ActivePresentation;
                    // InsertFromFile 的 Index = 插到第 Index 页【之后】，合法 0..Count
                    int insertAfter = pos == "end" ? pres.Slides.Count : app.ActiveWindow.View.Slide.SlideIndex;
                    if (insertAfter > pres.Slides.Count) insertAfter = pres.Slides.Count;
                    if (insertAfter < 0) insertAfter = 0;
                    pres.Slides.InsertFromFile(shapePath, insertAfter, 1, 1);
                }
                MaterialLibraryService.TouchUsed(id);
                return true;
            }
            catch (Exception ex) { error = "插入整页失败：" + ex.Message; return false; }
        }

        // ---------------- 样式 ----------------

        /// <summary>收藏选中形状的样式（存 style.json + 缩略图 + 元数据）。返回新条目 id。</summary>
        public static string CollectStyle(string name = null)
        {
            string id = MaterialLibraryService.NewId();
            try
            {
                var app = App;
                if (app.ActiveWindow == null) throw new InvalidOperationException("请先打开演示文稿。");
                var selection = app.ActiveWindow.Selection;
                if (selection == null || selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selection.ShapeRange == null || selection.ShapeRange.Count == 0)
                    throw new InvalidOperationException("请先选中要收藏样式的形状。");
                var range = selection.ShapeRange;

                MaterialLibraryService.CreateItemDir(id);
                var preset = ShapeStyleExtractor.Extract(range, name);
                MaterialLibraryService.SaveStyleJson(id, ShapeStyleExtractor.ToJson(preset));

                // 自然尺寸导出缩略图，避免固定宽高导致文字/形状比例错位
                string tmpPng = Path.Combine(MaterialLibraryService.ItemsDir, id + "_tmp.png");
                try
                {
                    range.Export(tmpPng, PowerPoint.PpShapeFormat.ppShapeFormatPNG);
                    MaterialLibraryService.SavePreviewImage(id, File.ReadAllBytes(tmpPng));
                }
                catch { }
                finally { TryDelete(tmpPng); }

                var settings = MaterialLibraryService.LoadSettings();
                var meta = new LibMeta
                {
                    Id = id,
                    Name = string.IsNullOrWhiteSpace(name) ? "样式 " + DateTime.Now.ToString("MM-dd HH:mm") : name.Trim(),
                    Kind = "Style",
                    CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    ShapeCount = range.Count,
                    SourceSlide = SourceInfo(),
                    Group = settings.LastGroup ?? LibMeta.DefaultGroup,
                    Category = settings.LastCategory ?? "未分类",
                    ColorHex = GetPrimaryColorHex(range),
                    LastUsedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    SortOrder = Environment.TickCount,
                    SourceAutoType = GetAutoType(range[1])
                };
                MaterialLibraryService.SaveMeta(meta);
                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("收藏样式失败：" + ex.Message, "素材库");
                return null;
            }
        }

        /// <summary>把库中样式应用到当前选中形状（含组合递归）。</summary>
        public static bool ApplyStyle(string id, out string error)
        {
            error = null;
            try
            {
                var app = App;
                if (app.ActiveWindow == null) { error = "请先打开演示文稿。"; return false; }
                string json = MaterialLibraryService.LoadStyleJson(id);
                if (json == null) { error = "样式文件不存在。"; return false; }
                var selection = app.ActiveWindow.Selection;
                if (selection == null || selection.Type != PowerPoint.PpSelectionType.ppSelectionShapes ||
                    selection.ShapeRange == null || selection.ShapeRange.Count == 0)
                {
                    error = "请先在页面上选中要应用样式的形状。";
                    return false;
                }
                var preset = ShapeStyleExtractor.FromJson(json);
                if (preset == null) { error = "样式解析失败。"; return false; }
                ShapeStyleExtractor.Apply(selection.ShapeRange, preset);
                MaterialLibraryService.TouchUsed(id);
                return true;
            }
            catch (Exception ex) { error = "应用样式失败：" + ex.Message; return false; }
        }

        private static int GetAutoType(PowerPoint.Shape shape)
        {
            try { return (int)shape.AutoShapeType; } catch { return 0; }
        }

        // ---------------- 核心辅助算法 ----------------

        /// <summary>Copy→Paste 退避重试（6 次，40+50*attempt ms），Copy 与 Paste 之间不读剪贴板。</summary>
        private static PowerPoint.ShapeRange CopyPasteWithRetry(Action copy, PowerPoint.Shapes target)
        {
            Exception last = null;
            for (int attempt = 1; attempt <= 6; attempt++)
            {
                try
                {
                    try { Clipboard.Clear(); } catch { }
                    System.Threading.Thread.Sleep(40 + 50 * attempt);
                    copy();
                    System.Threading.Thread.Sleep(80 + 50 * attempt);
                    return target.Paste();
                }
                catch (Exception ex)
                {
                    last = ex;
                    try { System.Threading.Thread.Sleep(40 + 50 * attempt); } catch { }
                }
            }
            throw new Exception("剪贴板被其他程序占用或复制未生效（运行截图/剪贴板类工具时常见）。请重试或暂时关闭该类工具。原始错误：" + (last?.Message ?? "未知"));
        }

        /// <summary>设计唯一改名：Lib{id}-D/M/L，迫使目标文稿导入我们的设计（整页插入保真前提）。</summary>
        private static void MakeDesignUniqueForLibrary(PowerPoint.Presentation pres, string id)
        {
            try
            {
                string tag = "Lib" + id;
                for (int d = 1; d <= pres.Designs.Count; d++)
                {
                    PowerPoint.Design design = null;
                    try { design = pres.Designs[d]; } catch { continue; }
                    if (design == null) continue;
                    try { design.Name = tag + "-D" + d; } catch { }
                    PowerPoint.Master master = null;
                    try { master = design.SlideMaster; } catch { }
                    if (master == null) continue;
                    try { master.Name = tag + "-M" + d; } catch { }
                    try
                    {
                        for (int li = 1; li <= master.CustomLayouts.Count; li++)
                            try { master.CustomLayouts[li].Name = tag + "-L" + d + "-" + li; } catch { }
                    }
                    catch { }
                }
            }
            catch { }
        }

        /// <summary>主题色表复制：把源母版 12 个主题色复制到工作文稿，从根上解决颜色漂移。</summary>
        private static void CopyThemeColors(PowerPoint.Master srcMaster, PowerPoint.Presentation dst)
        {
            if (srcMaster == null || dst == null) return;
            try
            {
                ThemeColorScheme src = null;
                try { src = srcMaster.Theme.ThemeColorScheme; } catch { }
                if (src == null) return;
                for (int d = 1; d <= dst.Designs.Count; d++)
                {
                    try
                    {
                        var dstScheme = dst.Designs[d].SlideMaster.Theme.ThemeColorScheme;
                        if (dstScheme == null) continue;
                        for (int i = 1; i <= 12; i++)
                        {
                            try
                            {
                                var idx = (MsoThemeColorSchemeIndex)i;
                                int rgb = src.Colors(idx).RGB;
                                dstScheme.Colors(idx).RGB = rgb;
                            }
                            catch { }
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static PowerPoint.Master CurrentMaster()
        {
            try { return App.ActiveWindow.View.Slide.Design.SlideMaster; } catch { }
            try { return ActiveUserPresentation()?.SlideMaster; } catch { }
            return null;
        }

        private static void RecalcBounds(PowerPoint.ShapeRange pasted, ref float minL, ref float minT, ref float maxR, ref float maxB)
        {
            foreach (PowerPoint.Shape s in pasted)
            {
                minL = Math.Min(minL, (float)s.Left);
                minT = Math.Min(minT, (float)s.Top);
                maxR = Math.Max(maxR, (float)(s.Left + s.Width));
                maxB = Math.Max(maxB, (float)(s.Top + s.Height));
            }
        }

        private static float SumW(PowerPoint.ShapeRange range)
        {
            float t = 0; foreach (PowerPoint.Shape s in range) t += (float)s.Width; return t;
        }

        private static float SumH(PowerPoint.ShapeRange range)
        {
            float t = 0; foreach (PowerPoint.Shape s in range) t += (float)s.Height; return t;
        }

        private static string SourceInfo()
        {
            try
            {
                var p = ActiveUserPresentation();
                return (p == null ? "" : p.Name) + " · 第" + App.ActiveWindow.View.Slide.SlideIndex + "页";
            }
            catch { return ""; }
        }

        private static string GetPrimaryColorHex(PowerPoint.ShapeRange range)
        {
            try
            {
                foreach (PowerPoint.Shape s in range)
                {
                    try
                    {
                        if (s.Fill.Visible == MsoTriState.msoTrue && s.Fill.ForeColor.Type != MsoColorType.msoColorTypeMixed)
                        {
                            int rgb = s.Fill.ForeColor.RGB;
                            return rgb.ToString("X6");
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return null;
        }

        private static string GetAutoName(PowerPoint.ShapeRange range)
        {
            try
            {
                if (range.Count == 1)
                {
                    switch (range[1].AutoShapeType)
                    {
                        case MsoAutoShapeType.msoShapeRectangle: return "矩形";
                        case MsoAutoShapeType.msoShapeRoundedRectangle: return "圆角矩形";
                        case MsoAutoShapeType.msoShapeOval: return "椭圆";
                        case MsoAutoShapeType.msoShapeDiamond: return "菱形";
                        case MsoAutoShapeType.msoShapeRightArrow: return "右箭头";
                        case MsoAutoShapeType.msoShapeLeftArrow: return "左箭头";
                        case MsoAutoShapeType.msoShapeHeart: return "心形";
                        case MsoAutoShapeType.msoShape5pointStar: return "五角星";
                        case MsoAutoShapeType.msoShapeFlowchartProcess: return "流程图框";
                        case MsoAutoShapeType.msoShapeFlowchartDecision: return "流程图判定";
                        default: return "形状";
                    }
                }
                if (range.Count > 1) return "组合(" + range.Count + ")";
            }
            catch { }
            return "形状";
        }

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }
    }
}
