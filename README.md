# iDesk plus

适用于 Windows 桌面版 PowerPoint 的 .NET 10 COM 加载项。主选项卡为「iDesk plus」，可在设置中显示「实验室」。

项目为纯 COM 加载项：通过 `IDTExtensibility2` / `IRibbonExtensibility` / `ICustomTaskPaneConsumer` 接口与 PowerPoint 交互，并以 `.comhost.dll` 承载 .NET 运行时。不依赖 VSTO（`Microsoft.Office.Tools.*`），没有 `.vsto` 清单，也没有 `ThisAddIn` / `Globals` 等 VSTO 模板名称——加载项宿主为 `PowerPointAddIn`，全局状态访问器为 `AddinState`。

## 构建和安装

开发机需要 .NET 10 SDK、Office 互操作程序集和 Extensibility（项目中的引用路径指向 Windows GAC）。运行机需要与 PowerPoint 位数一致的 .NET 10 桌面运行时，网页窗格另需 WebView2 Runtime。

关闭 PowerPoint，在项目根目录执行以下 PowerShell 命令。

```powershell
dotnet build "iDesk plus.csproj" -c Release
.\Register.ps1 Install
```

默认适用于 64 位 Office。32 位 Office 请在构建时加上 `-r win-x86`，注册与卸载时加上 `-Runtime win-x86`。脚本将当前用户的 COM 注册指向构建输出目录，移动文件前应先运行 `.\Register.ps1 Uninstall`。可通过 `-Directory` 指定完整部署目录。原 PresPio 加载项需在 PowerPoint 中单独管理。仓库旧版发布目录不适用于新项目。

## 目录结构

源码按职责分层，目录采用 PascalCase 英文语义命名；所有编译项在 `iDesk plus.csproj` 中显式声明（`EnableDefaultItems=false`）。

```
iDesk plus.sln / iDesk plus.csproj   解决方案与项目文件
App.xaml / App.xaml.cs               应用入口
AddIn/PowerPointAddIn.cs             加载项宿主：启动、连接与关闭生命周期
Com/                                 COM 互操作：连接、任务窗格、Ribbon 回调、WPF 宿主
  Connect.cs / Pane.cs / Ribbon.cs / WpfHost.cs
Ribbon/MyRibbon.*                    功能区控件树（Designer）、命令实现与图标资源
TaskPane/                            任务窗格控制器、自定义窗格与辅助工具
Helpers/                             通用工具：图像、COM、图标、旋转、翻译
Views/Controls/                      用户控件：文本工具、颜色选取、独立窗口
Views/Pages/                         任务窗格页面：颜色、笔记、精灵、主题、文本容器
Views/Windows/Color/                 取色、配色主题、渐变、材质导出
Views/Windows/Shape/                 形状复制/聚合/发光/阴影/样式、多边形、工具箱
Views/Windows/Text/                  文稿、统一命名、段落处理
Views/Windows/Media/                 图片导出、图库、发布、拆分、二维码
Views/Windows/Layout/                跨页、页面尺寸、水印、样机
Views/Windows/System/                关于、母版设置、操作指南、语音、文件管家、剪贴板、AI 助手
Models/                              数据模型：图像信息、设置信息
Services/                            业务服务：颜色分析、数据存储
Data/GuideData.xml                   嵌入的操作指南数据
Properties/                          程序集信息、设置与资源生成代码
Resources/                           字体与缩略图资源
Images/                              图标、形状、界面图片资源
Tests/                               功能区与窗体功能验证程序
PuPlish/、publish/、bin/、obj/        发布与构建产物
```

命名约定：目录使用 PascalCase 且语义明确，移除旧 `Public_*` 前缀；界面文件保留 `Wpf_*` / `Page_*` 前缀以区分类型，并统一为 PascalCase（如 `Wpf_ColorTheme`、`Wpf_PageSize`、`Wpf_QrCode`）；类名与文件名保持一致。命名空间仍为 `PresPio.*`，资源清单名通过 `LogicalName` 固定，确保 XAML、COM 注册与运行时资源查找不受目录调整影响。

## 验证

```powershell
dotnet build "iDesk plus.csproj" -c Release -p:AutoRegisterDebug=false
dotnet run --project Tests -c Release
```

`Tests` 校验功能区结构（2 个选项卡、6 个分组、281 个按钮、20 个 splitButton）、回调绑定、Ribbon XML 以及设置窗体/任务窗格初始化。默认 `dotnet run --project Tests` 使用 Debug 配置，会触发 Debug 自动注册；若 PowerPoint 正在运行会锁定 Debug 输出目录中的 DLL，建议改用上面的 Release 命令，或先关闭 PowerPoint。关闭 PowerPoint 且尚未注册新加载项时，可先构建 Debug，再用 Windows PowerShell 运行 `Tests\PowerPoint.ps1` 临时注册并检查 64 位 Office 界面。

## 主要功能

### 1. 文本处理
- 文本框合并与拆分
- 智能文本格式化
- 文本样式快速应用
- 段落间距调整

### 2. 形状处理
- 形状对齐与分布
- 形状组合与拆分
- 形状属性批量修改
- 智能形状排列

### 3. 颜色与主题
- 主题颜色提取与应用
- 配色方案管理
- 字体方案管理
- 颜色调整与转换

### 4. 媒体处理
- 图片处理与优化
- SVG文件导入
- 视频导入
- 媒体文件管理

### 5. 布局辅助
- 智能对齐
- 间距调整
- 位置锁定
- 布局模板

### 6. 动画效果
- 动画快速添加
- 动画效果预设
- 动画时间线管理

## 功能迁移

- [PowerPointLabs 迁移清单](docs/PowerPointLabs迁移清单.md)列出 20 个模块和首批 10 项操作。选中对象后打开「图形组 → 位置工具」。多选幻灯片后使用「工具组 → 定稿 → 选中页另存为 PPTX」。
- [PPTShapeLibrary 与 SlideSCI 学习清单](docs/功能学习与迁移清单.md)包含素材库、比例尺等功能的源码入口和验收样例。

## 更新日志
详见[CHANGELOG.md](CHANGELOG.md)

## 许可证
本项目采用MIT许可证
