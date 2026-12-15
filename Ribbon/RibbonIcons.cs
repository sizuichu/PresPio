using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using SharpVectors.Converters;
using SharpVectors.Renderers.Wpf;
using Color = System.Windows.Media.Color;

namespace PresPio
    {
    /// <summary>
    /// Ribbon 自定义 SVG 图标加载器（iDeck 图标库 200 枚，源文件位于 Ribbon/Icons）。
    /// 原理：SVG 作为嵌入资源随程序集分发，运行时由 SharpVectors 渲染为位图，
    /// 通过 RibbonNode.Image + getImage（ControlImage）回调显示。
    /// 换色：默认保留 SVG 原始配色；调用 SetPrimaryColor 后会把 SVG 中出现的
    /// 颜色按亮度映射到目标色的深浅梯度，再调用 Apply 重新渲染并刷新 Ribbon。
    /// </summary>
    internal static class RibbonIcons
        {
        private const string ResourcePrefix = "RibbonIcons.";
        private const int BitmapSize = 64; // Ribbon 大图标 32pt，按 2 倍余量渲染保证高清缩放

        private static readonly Dictionary<string, Bitmap> Cache = new();
        private static Color? _primaryColor;

        /// <summary>控件名 → 图标编号（IDE-001 ~ IDE-200，对应 Ribbon/Icons 下的 SVG 文件）。</summary>
        private static readonly Dictionary<string, string> Map = new()
            {
            // ── 关于我们 ──
            ["menu1"] = "IDE-200",        // iDesk plus
            ["button1"] = "IDE-193",      // 全局设置
            ["button71"] = "IDE-121",     // 主题设置
            ["button6"] = "IDE-171",      // 安装位置
            // ── 配色组 ──
            ["splitButton16"] = "IDE-129", // 配色
            ["toggleButton1"] = "IDE-122", // 配色色盘
            ["button228"] = "IDE-124",    // 配色色卡
            ["button3"] = "IDE-121",      // 主题
            ["button4"] = "IDE-123",      // 字体
            ["menu21"] = "IDE-029",       // 配色
            ["button54"] = "IDE-030",     // 随机
            ["button52"] = "IDE-075",     // 同系
            ["button127"] = "IDE-064",    // 互补
            ["button132"] = "IDE-151",    // 对比
            // ── 编辑组 ──
            ["splitButton18"] = "IDE-128", // AI助手
            ["toggleButton4"] = "IDE-133", // 超级AI
            ["menu2"] = "IDE-021",        // 段落
            ["button120"] = "IDE-019",    // 段落拆分
            ["button121"] = "IDE-037",    // 文字拆分
            ["button253"] = "IDE-025",    // 文稿加粗
            ["button122"] = "IDE-034",    // 段落合并
            ["button123"] = "IDE-036",    // 文字合并
            ["button226"] = "IDE-040",    // 清除换行
            ["button172"] = "IDE-028",    // 删除空格
            ["button125"] = "IDE-039",    // 清除边距
            ["button73"] = "IDE-186",     // 形文分离
            ["menu9"] = "IDE-048",        // 矢量
            ["button76"] = "IDE-021",     // 段落矢量
            ["button119"] = "IDE-022",    // 文字矢量
            ["button77"] = "IDE-041",     // 笔画矢量
            ["button112"] = "IDE-009",    // 形文适应
            ["splitButton15"] = "IDE-020", // 备注
            ["button124"] = "IDE-178",    // 备注助手
            ["button214"] = "IDE-076",    // 备注导入
            ["button213"] = "IDE-171",    // 备注导出
            ["button178"] = "IDE-040",    // 清除备注
            ["splitButton13"] = "IDE-040", // 清除
            ["splitButton10"] = "IDE-040", // 文本清除
            ["button149"] = "IDE-018",    // 本页内容
            ["button148"] = "IDE-013",    // 所选页面
            ["button150"] = "IDE-019",    // 全部文档
            ["button176"] = "IDE-010",    // 空白母版
            ["button177"] = "IDE-005",    // 空白页面
            ["button190"] = "IDE-021",    // 空白文本
            ["button208"] = "IDE-041",    // 画外图形
            ["button179"] = "IDE-179",    // 文档属性
            ["button195"] = "IDE-050",    // 形状边框
            ["button180"] = "IDE-008",    // 清空占位
            ["button189"] = "IDE-053",    // 清除组合
            ["button181"] = "IDE-007",    // 删除图片
            ["button182"] = "IDE-007",    // 删除表格
            ["button183"] = "IDE-007",    // 删除图表
            ["button184"] = "IDE-007",    // 删除图示
            ["button186"] = "IDE-007",    // 删除Smart
            ["button91"] = "IDE-007",     // 删除动画
            ["button188"] = "IDE-007",    // 删除评论
            ["button187"] = "IDE-007",    // 删除墨迹
            ["button185"] = "IDE-007",    // 删除标注
            ["button192"] = "IDE-007",    // 删除音频
            ["button191"] = "IDE-007",    // 删除视频
            ["button193"] = "IDE-007",    // 其他媒体
            ["button194"] = "IDE-007",    // 混合媒体
            ["button175"] = "IDE-031",    // 左对齐
            ["button209"] = "IDE-032",    // 居中对齐
            ["button210"] = "IDE-033",    // 右对齐
            ["button222"] = "IDE-034",    // 两端对齐
            ["button224"] = "IDE-059",    // 分散对齐
            ["button223"] = "IDE-105",    // 段落窗格
            ["splitButton11"] = "IDE-038", // 缩进
            ["button211"] = "IDE-038",    // 右侧缩进
            ["splitButton9"] = "IDE-035", // 行距
            ["button98"] = "IDE-035",     // 1.0倍行距
            ["button133"] = "IDE-035",    // 1.2倍行距
            ["button134"] = "IDE-035",    // 1.3倍行距
            ["button135"] = "IDE-035",    // 1.5倍行距
            ["button136"] = "IDE-035",    // 2.0倍行距
            ["button137"] = "IDE-173",    // 行距设置
            // ── 图形组 ──
            ["splitButton7"] = "IDE-089", // 图库
            ["button151"] = "IDE-188",    // SVG粘贴
            ["button229"] = "IDE-172",    // 导出素材
            ["button220"] = "IDE-157",    // 二维码生成
            ["button97"] = "IDE-088",     // 压缩图片
            ["button12"] = "IDE-115",     // 重置大小
            ["button99"] = "IDE-162",     // 另存图片
            ["menu3"] = "IDE-070",        // 文稿标签
            ["button35"] = "IDE-070",     // 空白标签
            ["button36"] = "IDE-005",     // 新增标签
            ["button37"] = "IDE-009",     // 转换标签
            ["button139"] = "IDE-153",    // 定稿标签
            ["button23"] = "IDE-008",     // 空白版式
            ["menu6"] = "IDE-084",        // 内容衬底
            ["button57"] = "IDE-130",     // 英文修饰
            ["button58"] = "IDE-022",     // 拼音修饰
            ["button254"] = "IDE-047",    // 线段圆头
            ["button108"] = "IDE-037",    // 形状编号
            ["button59"] = "IDE-177",     // 角标修饰
            ["button61"] = "IDE-042",     // 矩形修饰
            ["button62"] = "IDE-044",     // 圆形修饰
            ["button118"] = "IDE-043",    // 矩形衬底
            ["button117"] = "IDE-086",    // 圆形衬底
            ["menu5"] = "IDE-041",        // 形状增强
            ["button55"] = "IDE-046",     // 沿线分布
            ["button60"] = "IDE-081",     // 图转形状
            ["button74"] = "IDE-082",     // 形状裁图
            ["button90"] = "IDE-058",     // 对象偏移
            ["button89"] = "IDE-125",     // 对象背景
            ["button47"] = "IDE-087",     // 以图换形
            ["button48"] = "IDE-094",     // 以图换图
            ["button49"] = "IDE-056",     // 以形换形
            ["button113"] = "IDE-048",    // 平滑顶点
            ["menu10"] = "IDE-052",       // 超级组合
            ["button249"] = "IDE-132",    // 智能树状
            ["button250"] = "IDE-134",    // 智能网格
            ["button252"] = "IDE-052",    // 同类组合
            ["button152"] = "IDE-059",    // 周围组合
            ["button78"] = "IDE-052",     // 超级组合
            ["button79"] = "IDE-053",     // 取消组合
            ["button116"] = "IDE-189",    // 全选组内
            ["button80"] = "IDE-053",     // 脱离组合
            ["splitButton3"] = "IDE-010", // 母版转换
            ["button21"] = "IDE-135",     // 新增母版
            ["button22"] = "IDE-010",     // 移至母版
            ["button26"] = "IDE-077",     // 刷新版式
            ["button24"] = "IDE-008",     // 母版补全
            ["button25"] = "IDE-007",     // 清除母版
            ["splitButton6"] = "IDE-041", // 快速形状
            ["button227"] = "IDE-133",    // 形状生成
            ["button251"] = "IDE-050",    // 矩形轮廓
            ["button109"] = "IDE-047",    // 形状衔接
            ["button75"] = "IDE-042",     // 全屏矩形
            ["button111"] = "IDE-043",    // 圆角矩形
            ["button110"] = "IDE-173",    // 形状设置
            ["splitButton2"] = "IDE-162", // 快速转图
            ["button16"] = "IDE-162",     // 原位转PNG
            ["button17"] = "IDE-165",     // 原位转JPG
            ["button53"] = "IDE-100",     // 图元增强
            ["button114"] = "IDE-163",    // 全页转图
            ["button86"] = "IDE-169",     // 高清导图
            ["button72"] = "IDE-084",     // 页面覆图
            ["button19"] = "IDE-172",     // 批量PNG
            ["button18"] = "IDE-171",     // 批量JPG
            ["button174"] = "IDE-174",    // 批量BMP
            ["button20"] = "IDE-166",     // 批量EMF
            ["splitButton4"] = "IDE-013", // 跨页工具
            ["button50"] = "IDE-187",     // 跨页复制
            ["button51"] = "IDE-152",     // 多页衔接
            ["button107"] = "IDE-034",    // 段落统一
            ["splitButton8"] = "IDE-051", // 质感增强
            ["button10"] = "IDE-051",     // 阴影质感
            ["button9"] = "IDE-102",      // 发光质感
            ["button203"] = "IDE-086",    // 磨砂质感
            ["splitButton5"] = "IDE-011", // 便捷显隐
            ["button70"] = "IDE-011",     // 对象显示
            ["splitButton19"] = "IDE-134", // 阵列
            ["button7"] = "IDE-069",      // 矩形阵列
            ["splitButton17"] = "IDE-056", // 互换
            ["splitButton20"] = "IDE-057", // 镜像
            ["button240"] = "IDE-075",    // 颜色镜像
            ["button243"] = "IDE-115",    // 尺寸镜像
            ["button246"] = "IDE-058",    // 角度镜像
            ["button244"] = "IDE-185",    // 格式镜像
            ["button245"] = "IDE-059",    // 位置镜像
            ["button248"] = "IDE-101",    // 动画效果
            ["button247"] = "IDE-130",    // 文本格式
            ["button241"] = "IDE-062",    // 高度统一
            ["button242"] = "IDE-065",    // 宽度统一
            ["splitButton14"] = "IDE-187", // 复制
            ["button219"] = "IDE-187",    // 复制
            ["button14"] = "IDE-187",     // 左侧复制
            ["button153"] = "IDE-187",    // 右侧复制
            ["button154"] = "IDE-187",    // 顶部复制
            ["button157"] = "IDE-187",    // 底部复制
            ["button215"] = "IDE-187",    // 左上复制
            ["button216"] = "IDE-187",    // 左下复制
            ["button217"] = "IDE-187",    // 右上复制
            ["button218"] = "IDE-187",    // 右下复制
            ["button96"] = "IDE-073",     // 顶点
            ["button13"] = "IDE-186",     // 剪裁
            ["splitButton12"] = "IDE-059", // 对齐增强
            ["button140"] = "IDE-031",    // 左对齐
            ["button141"] = "IDE-032",    // 横向居中
            ["button142"] = "IDE-033",    // 右对齐
            ["button143"] = "IDE-031",    // 顶对齐
            ["button144"] = "IDE-032",    // 纵向对齐
            ["button145"] = "IDE-033",    // 底对齐
            ["button146"] = "IDE-059",    // 横向等距
            ["button147"] = "IDE-059",    // 纵向等距
            ["button155"] = "IDE-032",    // 横向居中（集合）
            ["button156"] = "IDE-032",    // 纵向居中（集合）
            ["to_slide"] = "IDE-018",     // 页面对齐
            ["to_shape"] = "IDE-041",     // 形状对齐
            // ── 工具组 ──
            ["splitButton1"] = "IDE-153", // 定稿
            ["button94"] = "IDE-176",     // 超级水印
            ["button255"] = "IDE-192",    // 定稿扩展
            ["button129"] = "IDE-091",    // 便捷样机
            ["button8"] = "IDE-012",      // 摘要地图
            ["button15"] = "IDE-013",     // 批量拆分
            ["button158"] = "IDE-006",    // 单页拆分
            ["button173"] = "IDE-152",    // 文稿合并
            ["button28"] = "IDE-161",     // 导出PDF
            ["button30"] = "IDE-162",     // 导出BMP
            ["button29"] = "IDE-121",     // 导出模板
            ["button34"] = "IDE-004",     // 导出副本
            ["button131"] = "IDE-165",    // 导出副本（图）
            ["button202"] = "IDE-158",    // 导出HTML
            ["button130"] = "IDE-007",    // 属性删除
            ["button31"] = "IDE-190",     // 文稿检测
            ["button32"] = "IDE-179",     // 兼容检测
            ["button33"] = "IDE-180",     // 发送到Word
            ["menu4"] = "IDE-139",        // 画布
            ["button82"] = "IDE-009",     // 页面大小
            ["button38"] = "IDE-099",     // 画布适应
            ["button39"] = "IDE-124",     // 图形适应
            ["button40"] = "IDE-136",     // 微信封面
            ["button42"] = "IDE-089",     // 聚合封面
            ["button41"] = "IDE-094",     // 微信小图
            ["button43"] = "IDE-043",     // 名片尺寸
            ["button44"] = "IDE-090",     // 电商图标
            ["button45"] = "IDE-164",     // 视频封面
            ["button46"] = "IDE-044",     // 胶囊主图
            ["menu7"] = "IDE-189",        // 选择
            ["button115"] = "IDE-189",    // 同类选择
            ["button85"] = "IDE-108",     // 反向选择
            ["button128"] = "IDE-115",    // 尺寸大小
            ["button126"] = "IDE-041",    // 自选图形
            ["button27"] = "IDE-049",     // 填充颜色
            ["button63"] = "IDE-050",     // 边框颜色
            ["button64"] = "IDE-027",     // 线宽大小
            ["button65"] = "IDE-041",     // 形状类型
            ["button66"] = "IDE-023",     // 字体大小
            ["button67"] = "IDE-029",     // 字体颜色
            ["button68"] = "IDE-022",     // 字体名称
            ["menu8"] = "IDE-060",        // 参考
            ["button69"] = "IDE-060",     // 便捷参考
            ["button84"] = "IDE-060",     // 对象参考
            ["button95"] = "IDE-060",     // 水平参考
            ["button100"] = "IDE-060",    // 垂直参考
            ["button93"] = "IDE-040",     // 清除参考
            ["button83"] = "IDE-073",     // 对象尺子
            ["button101"] = "IDE-060",    // 原生参考
            ["menu19"] = "IDE-014",       // 便捷导航
            ["button239"] = "IDE-130",    // 演示字体
            ["button238"] = "IDE-156",    // PPT世界
            ["button237"] = "IDE-158",    // AboutPPT导航
            ["menu13"] = "IDE-089",       // 高清大图
            ["button56"] = "IDE-081",     // Unsplash
            ["button159"] = "IDE-087",    // Pixabay
            ["button160"] = "IDE-094",    // Pexels
            ["button161"] = "IDE-085",    // Hippopx
            ["menu14"] = "IDE-090",       // 免扣素材
            ["button162"] = "IDE-090",    // TopPNG
            ["button164"] = "IDE-082",    // Pngimg
            ["button165"] = "IDE-041",    // 3D icons
            ["button163"] = "IDE-131",    // 觅元素
            ["menu16"] = "IDE-129",       // 配色方案
            ["button166"] = "IDE-122",    // Picular
            ["button167"] = "IDE-049",    // Grabient
            ["button169"] = "IDE-064",    // Paletton
            ["button168"] = "IDE-030",    // Color Lisa
            ["menu15"] = "IDE-022",       // 字体图标
            ["button170"] = "IDE-130",    // 字体天下
            ["menu17"] = "IDE-127",       // 设计灵感
            ["button201"] = "IDE-127",    // 花瓣网
            ["button204"] = "IDE-128",    // 站酷网
            ["button205"] = "IDE-133",    // UI中国
            ["button206"] = "IDE-134",    // Dribbble
            ["menu18"] = "IDE-082",       // 抠图工具
            ["button198"] = "IDE-082",    // 佐糖抠图
            ["button199"] = "IDE-086",    // 皮卡抠图
            ["button200"] = "IDE-084",    // Pixmiller
            ["menu12"] = "IDE-198",       // 学习网站
            ["button196"] = "IDE-198",    // AboutPPT·音律
            ["button197"] = "IDE-199",    // PPT世界
            ["menu11"] = "IDE-012",       // 对象定位
            ["button81"] = "IDE-014",     // 页面定位
            ["button5"] = "IDE-120",      // 取消定位
            ["button102"] = "IDE-012",    // 文档分节
            ["button103"] = "IDE-108",    // 折叠分节
            ["button104"] = "IDE-105",    // 展开分节
            ["button105"] = "IDE-007",    // 删除分节
            ["button106"] = "IDE-007",    // 移除分节
            ["button87"] = "IDE-175",     // 对象锁定
            ["button88"] = "IDE-175",     // 对象解锁
            ["button92"] = "IDE-191",     // 规整名称
            ["button171"] = "IDE-192",    // AI实验室
            ["button256"] = "IDE-126",    // 素材库
            };

        /// <summary>
        /// 设置图标统一主色：SVG 中出现的颜色按亮度排序，映射到该颜色的深浅梯度。
        /// 传 null 恢复 SVG 原始配色。调用后需再调 Apply 生效（Ribbon 会自动 Invalidate）。
        /// </summary>
        public static void SetPrimaryColor(Color? primary)
            {
            _primaryColor = primary;
            Cache.Clear();
            }

        /// <summary>把映射表中的图标渲染后写入 Ribbon 控件（幂等，可在每次生成 Ribbon XML 前调用）。</summary>
        internal static void Apply(MyRibbon ribbon)
            {
            if (ribbon == null) return;
            if (System.Windows.Application.Current == null) new App().InitializeComponent();
            var type = typeof(MyRibbon);
            foreach (var kv in Map)
                {
                var field = type.GetField(kv.Key, BindingFlags.Instance | BindingFlags.NonPublic);
                if (field?.GetValue(ribbon) is not RibbonNode node) continue;
                try { node.Image = GetImage(kv.Value); }
                catch { /* 单个图标失败不影响其余控件 */ }
                }
            }

        private static Bitmap GetImage(string iconId)
            {
            var key = (_primaryColor.HasValue ? (_primaryColor.Value.R << 16 | _primaryColor.Value.G << 8 | _primaryColor.Value.B) : 0) + "|" + iconId;
            if (Cache.TryGetValue(key, out var cached)) return cached;
            var bmp = Render(iconId);
            Cache[key] = bmp;
            return bmp;
            }

        private static string LoadSvg(string iconId)
            {
            var asm = Assembly.GetExecutingAssembly();
            var name = asm.GetManifestResourceNames().FirstOrDefault(n =>
                n.StartsWith(ResourcePrefix, StringComparison.OrdinalIgnoreCase) &&
                n.Contains(iconId + "_", StringComparison.OrdinalIgnoreCase));
            if (name == null) throw new FileNotFoundException($"未找到图标嵌入资源：{iconId}");
            using var stream = asm.GetManifestResourceStream(name);
            using var reader = new StreamReader(stream, Encoding.UTF8);
            return reader.ReadToEnd();
            }

        /// <summary>把 SVG 文本中的十六进制颜色按亮度映射到主色深浅梯度（主色为空时原样返回）。</summary>
        private static string Recolor(string svg)
            {
            if (_primaryColor == null) return svg;
            var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Match m in Regex.Matches(svg, "#[0-9a-fA-F]{6}"))
                found.Add(m.Value);
            if (found.Count == 0) return svg;

            // 按亮度升序映射：最暗 → 主色深色变体，最亮 → 主色浅色变体，中点为主色
            var ordered = found.OrderBy(Luminance).ToList();
            var map = new Dictionary<string, string>();
            for (int i = 0 ; i < ordered.Count ; i++)
                {
                double t = ordered.Count == 1 ? 0.5 : i / (double)(ordered.Count - 1);
                map[ordered[i]] = ToHex(Ramp(_primaryColor.Value, t));
                }
            foreach (var kv in map)
                svg = Regex.Replace(svg, Regex.Escape(kv.Key), kv.Value, RegexOptions.IgnoreCase);
            return svg;
            }

        private static double Luminance(string hex)
            {
            int r = Convert.ToInt32(hex.Substring(1, 2), 16);
            int g = Convert.ToInt32(hex.Substring(3, 2), 16);
            int b = Convert.ToInt32(hex.Substring(5, 2), 16);
            return 0.299 * r + 0.587 * g + 0.114 * b;
            }

        private static Color Ramp(Color primary, double t)
            {
            var dark = Color.FromRgb((byte)(primary.R * 0.5), (byte)(primary.G * 0.5), (byte)(primary.B * 0.5));
            var light = Color.FromRgb(
                (byte)(primary.R + (255 - primary.R) * 0.55),
                (byte)(primary.G + (255 - primary.G) * 0.55),
                (byte)(primary.B + (255 - primary.B) * 0.55));
            var (from, to, k) = t <= 0.5 ? (dark, primary, t * 2) : (primary, light, (t - 0.5) * 2);
            return Color.FromRgb(
                (byte)(from.R + (to.R - from.R) * k),
                (byte)(from.G + (to.G - from.G) * k),
                (byte)(from.B + (to.B - from.B) * k));
            }

        private static string ToHex(Color c) => $"#{c.R:X2}{c.G:X2}{c.B:X2}";

        private static Bitmap Render(string iconId)
            {
            string svg = Recolor(LoadSvg(iconId));
            var settings = new WpfDrawingSettings { IncludeRuntime = true };
            var reader = new FileSvgReader(settings);
            DrawingGroup drawing;
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(svg)))
                {
                drawing = reader.Read(stream);
                }
            if (drawing == null || drawing.Bounds.Width <= 0 || drawing.Bounds.Height <= 0)
                throw new InvalidOperationException($"SVG 渲染失败：{iconId}");

            var bounds = drawing.Bounds;
            double padding = 2;
            double scale = Math.Min(
                (BitmapSize - padding * 2) / bounds.Width,
                (BitmapSize - padding * 2) / bounds.Height);
            var visual = new DrawingVisual();
            using (var dc = visual.RenderOpen())
                {
                dc.PushTransform(new TranslateTransform(
                    (BitmapSize - bounds.Width * scale) / 2 - bounds.X * scale,
                    (BitmapSize - bounds.Height * scale) / 2 - bounds.Y * scale));
                dc.PushTransform(new ScaleTransform(scale, scale));
                dc.DrawDrawing(drawing);
                }
            var rtb = new RenderTargetBitmap(BitmapSize, BitmapSize, 96, 96, PixelFormats.Pbgra32);
            rtb.Render(visual);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(rtb));
            byte[] png;
            using (var outMs = new MemoryStream())
                {
                encoder.Save(outMs);
                png = outMs.ToArray();
                }
            return new Bitmap(new MemoryStream(png));
            }
        }
    }
