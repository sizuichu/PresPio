# PowerPointLabs 功能与迁移清单

参考 [sizuichu/PowerPointLabs 的 79e6be4 快照](https://github.com/sizuichu/PowerPointLabs/tree/79e6be4882b736a0cb4828e06a96286de9b3aed6)，提交时间为 2020-05-16。此清单针对这个分支快照。源工程是 .NET Framework 4.5 VSTO，目标是 iDesk plus 的 .NET 10 COM 加载项。原仓库附有 [GPL v2](https://github.com/sizuichu/PowerPointLabs/blob/79e6be4882b736a0cb4828e06a96286de9b3aed6/LICENSE)。本批根据操作行为独立实现，代码、界面和图标使用主项目自己的实现。

## 本批可以直接使用的 10 个命令

在「iDesk plus → 图形组 → 位置工具」中使用前 9 项。先单击基准对象，再按住 Ctrl 依次选择其余对象。以 PowerPoint 返回的选区顺序为准。若选中的是组合，请选择整个组合。

| 命令 | 最少选择 | 操作结果 |
|---|---:|---|
| 横向贴靠 | 2 | 固定首选对象，按左边界顺序向左右两侧消除间隙，各对象保留原高度位置。 |
| 纵向贴靠 | 2 | 固定首选对象，按上边界顺序向上下两侧贴靠，各对象保留原水平位置。 |
| 横向贴靠并居中 | 2 | 贴靠后各对象中心落在首选对象的水平中线上。 |
| 纵向贴靠并居中 | 2 | 贴靠后各对象中心落在首选对象的垂直中线上。 |
| 径向对齐 | 3 | 第一个对象为圆心，第二个确定半径，其余对象沿各自方向移到同一圆周。 |
| 整圆等角分布 | 3 | 首选对象为圆心，第二个为起点。将其余对象按原角度顺序等分整圆，保留各自半径。 |
| 圆弧等角分布 | 4 | 前三个对象分别确定圆心、起点、终点，其余对象等分从起点到终点的顺时针弧。 |
| 长边转水平 | 1 | 按对象宽高与当前旋转角选取最近的横向姿态。 |
| 长边转垂直 | 1 | 按对象宽高与当前旋转角选取最近的纵向姿态。 |
| 选中页另存为 PPTX | 1 页 | 在缩略图栏或幻灯片浏览视图选页，通过「工具组 → 定稿」的下拉菜单保存为单份 PPTX，沿用源文稿页序。 |

**示例**　把 6 个图标排成正六边形时，先选中心参考对象，再选第一个图标和其他 5 个图标。先执行「径向对齐」统一半径，接着执行「整圆等角分布」。相邻图标的中心夹角为 60°。若对象与圆心重合，请先将它移开。

**边界**　贴靠依据旋转后的矩形外框，不计算阴影和不规则轮廓。角分布采用对象中心和固定朝向。另存输出为普通 PPTX，适合提取幻灯片，宏与自定义放映、跨页链接等文稿级内容需另行核对。

## 20 个模块逐项对照

下表按依赖和实现成本排列。「部分迁移」表示本批已交付表中列出的命令。「可复用」表示 iDesk plus 已有相关入口，仍需按样例比对。「待开发」表示本次只完成源码分析。源码路径相对于 [PowerPointLabs/PowerPointLabs](https://github.com/sizuichu/PowerPointLabs/tree/79e6be4882b736a0cb4828e06a96286de9b3aed6/PowerPointLabs/PowerPointLabs)。

| 模块及状态 | 参考代码与功能 | 对接位置、剩余工作及验收 |
|---|---|---|
| PositionsLab · 部分迁移 | PositionsLabMain.cs、PositionsLabSettings.cs。贴靠、径向对齐、角分布、方向校正、交换、网格、旋转复制。 | 已接入位置工具 9 项。后续补边界等距与动态朝向；用宽度不同的图标检查间隙和朝向。 |
| SaveLab · 部分迁移 | SaveLabMain.cs、SaveLabSettings.cs。按幻灯片 ID 保留选中页，设置保存位置。 | 已接入定稿菜单。独立默认目录设置待补。验证非连续选页、隐藏页、备注与目标冲突。 |
| ResizeLab · 可复用 | ResizeLabMain.Equalize.cs、Match、FitToSlide、ShrinkStretch、AdjustProportionally 等分部。区分实际尺寸与旋转后的可见尺寸。 | 接「图形组」高度、宽度统一。优先补同宽高、视觉尺寸和锚点；旋转 90° 后以可见宽度对齐，检查锚点。 |
| CropLab · 可复用 | CropToShape.cs、CropToSlide.cs、CropToSame.cs、CropToAspectRatio.cs、CropOutPadding.cs。形状裁切、越界裁剪、同尺寸、比例和去透明边。 | 接现有形状裁图。先测带透明边 PNG、全透明图及已裁剪图；不能因重复执行继续裁掉内容。 |
| PasteLab · 可复用 | PasteToFitSlide.cs、PasteToFillSlide.cs、ReplaceWithClipboard.cs、PasteIntoGroup.cs、PasteAtCursorPosition.cs。另含原位粘贴。 | 复用剪贴板保护和图片替换入口。先做完整适配与铺满裁切，再验证替换后动画及组内层次。 |
| ShortcutsLab · 可复用 | ActionFramework/ShortcutsLab/ContextMenuContentHandler.cs。按选区提供重命名、隐藏、转图片、入组、铺满、收藏、导图与粘贴。 | 在 Com/Ribbon.cs 增加上下文菜单，复用现有命令。分别检查缩略图、文本编辑、形状和图片右键菜单。 |
| ColorsLab · 可复用 | ColorsLabPaneWPF.xaml.cs、ColorHelper.cs、Magnifier.xaml.cs。主色、选色放大镜、派生色和收藏色板。 | 接配色助手与颜色窗格。保存一组配色后重开文稿，核对 RGB 和收藏顺序。 |
| ShapesLab · 可复用 | CustomShapePane.cs、ShapesLabUtils.cs。自定义形状收藏、管理与插入。 | 对接 Services/MaterialLibrary。验证带图片的组合跨稿插入后仍可编辑，并检查缩略图。 |
| SyncLab · 可复用 | SyncFormatUtil.cs、SyncLabShapeStorage.cs。保存并选择性同步填充、线条、文字、效果和位置。 | 扩展已有样式收藏，提供属性勾选；仅同步描边时，目标文字、字体、填充与位置应保留。 |
| HighlightLab · 待开发 | HighlightBulletsText.cs、HighlightBulletsBackground.cs、HighlightTextFragments.cs、RemoveHighlighting.cs。强调项目符号或局部文字。 | 接编辑组。选择部分中文和英文混排文字，验证清除后原字体及手工标色。 |
| AgendaLab · 待开发 | AgendaLabMain.cs、AgendaLabTemplateSyncLogic.cs。按节生成文字、视觉、侧边栏目录，支持更新和移除。 | 复用文档分节入口。重命名与移动节后更新目录，检查跳转目标，删除时仅清理生成内容。 |
| TimerLab · 待开发 | TimerLabPaneWPF.xaml.cs。正计时、倒计时、刻度、进度条、滑块动画。 | 工具组参数窗体。放映 60 秒与 90 秒样例，核对结束时间和二次放映。 |
| TooltipsLab · 待开发 | CreateTooltip.cs、ConvertToTooltip.cs。创建触发器、标注及关联动画，支持已有形状转换。 | 在图形组接入，放映时点击不同触发器，检查标注与对象对应关系。 |
| EffectsLab · 可复用 | Spotlight.cs、EffectsLabBlur.cs、EffectsLabRecolor.cs。聚光、放大、透明、选区或背景模糊及重着色。 | 接图形效果入口。先测聚光与背景模糊对原对象、透明区域和层级的影响。 |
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
4. 建议下一批先补 ResizeLab 的视觉尺寸与锚点，再补 CropLab 的透明边裁剪和 PasteLab 的完整适配、铺满。这些功能可共享图形边界与图片比例测试。独立的帮助、教程、反馈、关于、保持选项卡焦点和自动压缩开关属于宿主配套，另行评估。

## 如何复验

在仓库根目录执行以下命令。第二条需关闭已打开的 PowerPoint，测试会创建并清理临时演示文稿。

```powershell
dotnet run --project Tests -p:AutoRegisterDebug=false
dotnet run --project Tests -p:AutoRegisterDebug=false -- --labs-office
```

[测试代码](../Tests/PowerPointLabsTests.cs)覆盖空选区、同心对象、旋转后外框、整圆和跨零角度的顺时针弧。64 位 PowerPoint 实测覆盖 9 个位置操作和选中页另存。另存用例反向传入第 3、1 页 ID，检查输出为第 1、3 页，第三页隐藏属性和备注仍在，原稿仍有 3 页。测试直接调用宿主操作，另存文件选择对话框和手动选区顺序需要在界面核验。
