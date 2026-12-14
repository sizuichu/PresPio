# iDesk plus

适用于 Windows 桌面版 PowerPoint 的 .NET 10 COM 加载项。主选项卡为「iDesk plus」，可在设置中显示「实验室」。

## 构建和安装

开发机需要 .NET 10 SDK、Office 互操作程序集和 Extensibility（项目中的引用路径指向 Windows GAC）。运行机需要与 PowerPoint 位数一致的 .NET 10 桌面运行时，网页窗格另需 WebView2 Runtime。

关闭 PowerPoint，在项目根目录执行以下 PowerShell 命令。

```powershell
dotnet build "iDesk plus.csproj" -c Release
.\Register.ps1 Install
```

默认适用于 64 位 Office。32 位 Office 请在构建时加上 `-r win-x86`，注册与卸载时加上 `-Runtime win-x86`。脚本将当前用户的 COM 注册指向构建输出目录，移动文件前应先运行 `.\Register.ps1 Uninstall`。可通过 `-Directory` 指定完整部署目录。原 PresPio 加载项需在 PowerPoint 中单独管理。仓库旧版发布目录不适用于新项目。

## 项目结构和验证

- Com/Connect.cs 负责 Office 连接、功能区回调及断开连接。
- MyRibbon.Designer.cs 保存控件树，Com/Ribbon.cs 生成 Office Ribbon XML，MyRibbon.cs 保留原命令。
- Com/Pane.cs 对接 Office 任务窗格。Public_Customize、Public_Pages 和 Public_Wpf 保存控件、页面与窗体。
- 保留 PresPio 内部命名空间和历史数据目录，以兼容资源和原有数据。
- 运行 `dotnet run --project Tests` 检查功能区结构、图标与设置窗体。关闭 PowerPoint 且尚未注册新加载项时，可先构建 Debug，再用 Windows PowerShell 运行 `Tests\PowerPoint.ps1` 临时注册并检查 64 位 Office 界面。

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

## 更新日志
详见[CHANGELOG.md](CHANGELOG.md)

## 许可证
本项目采用MIT许可证