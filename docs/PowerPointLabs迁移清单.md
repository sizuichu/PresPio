# PowerPointLabs 功能与迁移清单

参考 [sizuichu/PowerPointLabs 的 79e6be4 快照](https://github.com/sizuichu/PowerPointLabs/tree/79e6be4882b736a0cb4828e06a96286de9b3aed6)，提交时间为 2020-05-16。此清单针对这个分支快照。源工程是 .NET Framework 4.5 VSTO，目标是 iDesk plus 的 .NET 10 COM 加载项。原仓库附有 [GPL v2](https://github.com/sizuichu/PowerPointLabs/blob/79e6be4882b736a0cb4828e06a96286de9b3aed6/LICENSE)。本批根据操作行为独立实现，代码、界面和图标使用主项目自己的实现。

## 本批可以直接使用的命令

在「iDesk plus → 图形组 → 位置工具」中使用前 11 项。先单击基准对象，再按住 Ctrl 依次选择其余对象。以 PowerPoint 返回的选区顺序为准。若选中的是组合，请选择整个组合。

| 命令 | 最少选择 | 操作结果 |
|---|---:|---|
| 横向贴靠 | 2 | 固定首选对象，按左边界顺序向左右两侧消除间隙，各对象保留原高度位置。 |
| 纵向贴靠 | 2 | 固定首选对象，按上边界顺序向上下两侧贴靠，各对象保留原水平位置。 |
| 横向等距 | 2 | 固定首选对象，按左边界顺序使相邻对象的外框间距等于原间距平均值；有重叠时退化为贴靠。 |
| 纵向等距 | 2 | 固定首选对象，按上边界顺序使相邻对象的外框间距相等，规则同横向等距。 |
| 横向贴靠并居中 | 2 | 贴靠后各对象中心落在首选对象的水平中线上。 |
| 纵向贴靠并居中 | 2 | 贴靠后各对象中心落在首选对象的垂直中线上。 |
| 径向对齐 | 3 | 第一个对象为圆心，第二个确定半径，其余对象沿各自方向移到同一圆周。 |
| 整圆等角分布 | 3 | 首选对象为圆心，第二个为起点。将其余对象按原角度顺序等分整圆，保留各自半径。 |
| 圆弧等角分布 | 4 | 前三个对象分别确定圆心、起点、终点，其余对象等分从起点到终点的顺时针弧。 |
| 长边转水平 | 1 | 按对象宽高与当前旋转角选取最近的横向姿态。 |
| 长边转垂直 | 1 | 按对象宽高与当前旋转角选取最近的纵向姿态。 |

「位置工具」菜单末尾有「朝向圆心」开关：开启后，径向对齐与两种角分布在移动对象的同时，把对象旋转到前向指向圆心（普通形状以右向为前向，箭头等竖直符号以上向为前向）。

「编辑组 → 增强粘贴」另有完整适配粘贴、铺满粘贴为图片和原位粘贴（粘贴到鼠标光标所在位置、保持原始尺寸，光标在页面外时收敛到页内）；「工具组 → 定稿」的「选中页另存为 PPTX」会记忆上次保存目录作为下次对话框的默认位置。

**示例**　把 6 个图标排成正六边形时，先选中心参考对象，再选第一个图标和其他 5 个图标。先执行「径向对齐」统一半径，接着执行「整圆等角分布」。相邻图标的中心夹角为 60°。若对象与圆心重合，请先将它移开。

**边界**　贴靠依据旋转后的矩形外框，不计算阴影和不规则轮廓。角分布采用对象中心和固定朝向。另存输出为普通 PPTX，适合提取幻灯片，宏与自定义放映、跨页链接等文稿级内容需另行核对。

## 20 个模块逐项对照

下表按依赖和实现成本排列。「部分迁移」表示本批已交付表中列出的命令。「可复用」表示 iDesk plus 已有相关入口，仍需按样例比对。「待开发」表示本次只完成源码分析。源码路径相对于 [PowerPointLabs/PowerPointLabs](https://github.com/sizuichu/PowerPointLabs/tree/79e6be4882b736a0cb4828e06a96286de9b3aed6/PowerPointLabs/PowerPointLabs)。

| 模块及状态 | 参考代码与功能 | 对接位置、剩余工作及验收 |
|---|---|---|
| PositionsLab · 已迁移 | PositionsLabMain.cs、PositionsLabSettings.cs。贴靠、径向对齐、角分布、方向校正、交换、网格、旋转复制。 | 已接入位置工具 11 项：原 9 项加横向/纵向等距，另加「朝向圆心」动态朝向开关。用宽度不同的图标检查等距间隙和朝向。 |
| SaveLab · 已迁移 | SaveLabMain.cs、SaveLabSettings.cs。按幻灯片 ID 保留选中页，设置保存位置。 | 已接入定稿菜单，成功保存后记忆目录作为下次默认位置。验证非连续选页、隐藏页、备注与目标冲突。 |
| ResizeLab · 已迁移 | ResizeLabMain.Equalize.cs、Match、FitToSlide、ShrinkStretch、AdjustProportionally 等分部。区分实际尺寸与旋转后的可见尺寸。 | 「尺寸增强」8 项已接入：同宽/同高/同宽高、视觉宽高匹配、页宽页高适配与完整适配，配合 9 宫格锚点；旋转 90° 后以可见宽度对齐已实测。 |
| CropLab · 已迁移 | CropToShape.cs、CropToSlide.cs、CropToSame.cs、CropToAspectRatio.cs、CropOutPadding.cs。形状裁切、越界裁剪、同尺寸、比例和去透明边。 | 「智能裁剪」7 项已接入：四种比例、裁成首张尺寸、裁掉画布外部分与去除透明边，重复执行不再继续裁内容（实测）。 |
| PasteLab · 已迁移 | PasteToFitSlide.cs、PasteToFillSlide.cs、ReplaceWithClipboard.cs、PasteIntoGroup.cs、PasteAtCursorPosition.cs。另含原位粘贴。 | 「增强粘贴」5 项已接入并实测：完整适配粘贴、铺满粘贴为图片、原位粘贴（光标坐标反算）、替换选中对象（等比适配原选区旋转外框包围盒，剪贴板无形状时原对象保留）、粘贴进组合（COM 不自动并入时解散重编组兜底）。 |
| ShortcutsLab · 已迁移 | ActionFramework/ShortcutsLab/ContextMenuContentHandler.cs。按选区提供重命名、隐藏、转图片、入组、铺满、收藏、导图与粘贴。 | 形状右键 9 项（同宽/同高/同宽同高/同步填充/同步描边/转为图片/组合对象/收藏到素材库/重命名）、图片右键 6 项（去除透明边/裁掉画布外/正方形/宽屏/转为图片/铺满页面）。重命名复用现成的形状改名窗口，收藏走素材库 CollectSelection（含 Application 提供器幂等注入），转图片用 Shape.Export 导出 PNG 后按原旋转外框重建、不占用剪贴板，铺满页面复用 PictureFrame 铺满裁剪。「隐藏」因 PowerPoint 对象模型无形状级显隐暂缓，可后续以放映期隐藏或移出画布另行评估。 |
| ColorsLab · 已迁移 | ColorsLabPaneWPF.xaml.cs、ColorHelper.cs、Magnifier.xaml.cs。主色、选色放大镜、派生色和收藏色板。 | 复用现有配色体系：主色（Wpf_ColorThief/ColorAnalyzer）、调色与渐变（Wpf_ColorAdjust/Wpf_Gradient）、主题色（Wpf_ColorTheme）、收藏与最近色板（Page_ColorPane + RecentColors 设置）、派生色（GenerateSubColors）。2026-12-15 补齐屏幕取色放大镜（Views/Windows/Color/Wpf_Magnifier）：跟随光标放大显示屏幕区域，左键拾取中心像素，走配色窗格统一流程（当前色/最近颜色/派生色/应用）。保存一组配色后重开文稿，核对 RGB 和收藏顺序。 |
| ShapesLab · 可复用 | CustomShapePane.cs、ShapesLabUtils.cs。自定义形状收藏、管理与插入。 | 对接 Services/MaterialLibrary。验证带图片的组合跨稿插入后仍可编辑，并检查缩略图。 |
| SyncLab · 已迁移 | SyncFormatUtil.cs、SyncLabShapeStorage.cs。保存并选择性同步填充、线条、文字、效果和位置。 | 「格式同步」5 项已接入：纯色填充、描边、字体、阴影、角度。2026-12-15 修复阴影同步：新版 PowerPoint 写入预设 Shadow.Type 会吞掉后续属性写入，改为按属性逐项同步。属性勾选面板（仅同步描边时保留目标文字/字体/填充/位置）仍待开发。 |
| HighlightLab · 部分迁移 | HighlightBulletsText.cs、HighlightBulletsBackground.cs、HighlightTextFragments.cs、RemoveHighlighting.cs。强调项目符号或局部文字。 | 「编辑组 → 文字强调」已接入：强调项目符号（每段生成黄色背景矩形，置于文字下方，重复执行不叠加）与移除强调（按 Tag 只删本插件生成的矩形，原文字、字体与手工标色不受影响）。剩余：局部文字片段强调（需要片段级边界与输入界面）。选中文英文混排文字验证清除后原字体及手工标色。 |
| AgendaLab · 待开发 | AgendaLabMain.cs、AgendaLabTemplateSyncLogic.cs。按节生成文字、视觉、侧边栏目录，支持更新和移除。 | 复用文档分节入口。重命名与移动节后更新目录，检查跳转目标，删除时仅清理生成内容。 |
| TimerLab · 待开发 | TimerLabPaneWPF.xaml.cs。正计时、倒计时、刻度、进度条、滑块动画。 | 工具组参数窗体。放映 60 秒与 90 秒样例，核对结束时间和二次放映。 |
| TooltipsLab · 待开发 | CreateTooltip.cs、ConvertToTooltip.cs。创建触发器、标注及关联动画，支持已有形状转换。 | 在图形组接入，放映时点击不同触发器，检查标注与对象对应关系。 |
| EffectsLab · 部分迁移 | Spotlight.cs、EffectsLabBlur.cs、EffectsLabRecolor.cs。聚光、放大、透明、选区或背景模糊及重着色。 | 「图形组 → 图形效果」5 项已接入并实测：聚光（全页 40% 黑幕+所选对象明亮副本置顶，任意形状适用）、背景模糊（图片副本放大铺页+SoftEdge 30 置底，原图清晰）、放大副本（1.5 倍同中心）、半透明填充（50%）、移除效果（按 Tag 清理副本，不动原始对象）。副本统一用 Copy/Paste 克隆——Shape.Duplicate() 在无窗口宿主下不落页。剩余：重着色（COM 无图片重着色接口，需像素级处理）、选区局部模糊细化。 |
| ZoomLab · 待开发 | AutoZoom.cs、ZoomToArea.cs。下钻、返回和区域放大。 | 对接已有图片工具。检查放映中的缩放起止位置、裁剪边界和回退。与 SlideSCI 静态局部放大图分别验收。 |
| AnimationLab · 待开发 | AnimateInSlide.cs、AutoAnimate.cs、FrameMotionAnimation.cs。按多选顺序生成路径，或在相邻页间生成过渡动画页。 | 先做页内路径，再做跨页匹配。测试重复名称、原有动画与撤销后页数。 |
| PictureSlidesLab · 可复用 | PictureSlidesLab.cs、Service/StylesDesigner.cs、Service/EffectsDesigner 系列。图片版式、预览变体、遮罩、文本与来源页。 | 接图片仓库。先实现一种图文样式，验证预览与生成页一致、文字可编辑、来源信息完整。 |
| CaptionsLab · 可复用 | NotesToCaptions.cs。把备注转为字幕，移除字幕与清除备注为独立操作。 | 接备注助手。对空备注、分段备注和重复生成做验证；删除字幕应保留原备注。 |
| NarrationsLab · 可复用 | ActionFramework/NarrationsLab、NarrationsLab 下的录音窗格。添加、录制、移除旁白与语音设置。 | 复用语音助手。先测本地语音、取消录制和手工音频保留；云端接口单独评估。 |
| ELearningLab · 待开发 | Service/ELearningService.cs（位于 ELearningLab 目录）。将点击序列、讲解、音频、字幕和提示整合在工作窗格。 | 等触发器、字幕与旁白稳定后接入。两次点击设置不同讲解，保存重开并核对同步。 |

## 源码入口和迁移顺序

1. 从 [Ribbon1.xml](https://github.com/sizuichu/PowerPointLabs/blob/79e6be4882b736a0cb4828e06a96286de9b3aed6/PowerPointLabs/PowerPointLabs/Ribbon1.xml) 核对真实入口。主选项卡有 7 组、60 个带 onAction 的控件和 6 个动态菜单。60 个控件包含设置、帮助和开关。XML 中可解析出 13 个右键上下文，其中 10 个动态加载。被注释的表格、SmartArt 等入口未计入。
2. 从 Ribbon1.cs 的 OnAction、GetEnabled、GetContent 进入 ActionFramework/Common/Factory/ActionHandlerFactory.cs 等工厂，按 id 或 tag 找到处理程序。以另存为例，SavePresentations 对应 ActionFramework/SaveLab/SaveLabButton/SaveLabButtonActionHandler.cs，再进入 SaveLab/SaveLabMain.cs。另见[设计说明](https://github.com/sizuichu/PowerPointLabs/blob/79e6be4882b736a0cb4828e06a96286de9b3aed6/doc/SoftwareDesign.md)。
3. iDesk plus 的注册入口在 [MyRibbon.Designer.cs](../Ribbon/MyRibbon.Designer.cs)，命令在 [PositionTools.cs](../Ribbon/PositionTools.cs) 和 [SaveSelectedSlides.cs](../Ribbon/SaveSelectedSlides.cs)。[位置计算](../Services/PositionLayout.cs)先生成完整目标结果，再统一写入 PowerPoint。若某个对象写入失败，尝试还原已改动的对象。另存命令只在临时副本上删页，校验后交付目标文件。
4. 2026-12-15 批次已落地：位置工具补齐横向/纵向等距与「朝向圆心」动态朝向，选中页另存记忆默认目录，「增强粘贴」5 项全部接入（含原位粘贴、替换选中对象、粘贴进组合），形状/图片右键上下文菜单 15 项（含转图片、铺满页面、组合对象、收藏到素材库、重命名形状），「编辑组 → 文字强调」（HighlightLab 部分迁移），配色窗格补齐屏幕取色放大镜（ColorsLab 已迁移）；ResizeLab、CropLab、SyncLab 的对应能力此前已就绪并随本批回归确认。功能区原生不支持横向滑动，窗口变窄时组自动折叠（点击折叠组展开全部内容，属 Office 内置机制）；已把工具组与 AI 助手移到第二页签「工具箱」并默认显示以缓解主页签折叠，其余组保持不动。建议下一批做 HighlightLab 局部片段强调与 ZoomLab 区域放大，两者可复用现有文字边界与图片克隆代码。独立的帮助、教程、反馈、关于、保持选项卡焦点和自动压缩开关属于宿主配套，另行评估。

## 如何复验

在仓库根目录执行以下命令。第二条需关闭已打开的 PowerPoint，测试会创建并清理临时演示文稿。

```powershell
dotnet run --project Tests -p:AutoRegisterDebug=false
dotnet run --project Tests -p:AutoRegisterDebug=false -- --labs-office
```

[测试代码](../Tests/PowerPointLabsTests.cs)覆盖空选区、同心对象、旋转后外框、整圆和跨零角度的顺时针弧，本批新增横向/纵向等距与朝向圆心的布局断言。[Tests/ShapeToolsTests.cs](../Tests/ShapeToolsTests.cs)覆盖尺寸 8 项、格式同步 5 项（含阴影同步修复）、裁剪 7 项、五种粘贴（适配/铺满/原位/替换/进组合）、文字强调（生成、叠加去重、移除）。[Tests/Program.cs](../Tests/Program.cs)校验功能区 XML 结构（含 contextMenus 两个内置菜单共 15 个命令）并经 OpenXmlValidator 验证。64 位 PowerPoint 实测覆盖 11 个位置操作、选中页另存、智能裁剪与三种粘贴。另存用例反向传入第 3、1 页 ID，检查输出为第 1、3 页，第三页隐藏属性和备注仍在，原稿仍有 3 页。测试直接调用宿主操作，另存文件选择对话框和手动选区顺序需要在界面核验。
