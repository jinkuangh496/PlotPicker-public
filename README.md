# PlotPicker 1.0.0

**从论文和截图里提取曲线、散点和图表数据，导出到 Excel。**

[下载 Windows 版](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [看图学取数](docs/walkthrough.md) · [详细手册](docs/guide-zh-CN.md) · [下载 Word 说明书](https://github.com/jinkuangh496/PlotPicker-public/raw/refs/heads/main/docs/PlotPicker-1.0-Manual.docx)

![识别点线叠加](docs/screens/overlay.png)

这张应力应变图里，试验点和预测线挤在一起。点 **一键识图** 后，彩色点线直接叠在原图上。右侧显示本次识别出 **339 个点**，其中 **42 个疑点** 值得复核。按 **V** 随时对照原图，满意就导出。

## 从原图到可编辑的结果

| 同一张图里的三个子图 | 识别后逐图查看点线 |
|:---:|:---:|
| ![多子图原图](docs/screens/panels.png) | ![多子图识别结果](docs/screens/linked.png) |

多幅子图共用一个变量时，可以选主图和配图，按公共轴与工况配读。导出前检查各条曲线是否对应同一组试验。

| 图片里的流程图 | Excel 中重绘的节点与连线 |
|:---:|:---:|
| ![流程图原图](docs/screens/flow.png) | ![Excel重绘流程图](docs/screens/excel.png) |

流程图也能在工作簿里重绘。请对照原图检查文字、分支与箭头方向。下方截图可点击放大。

| 轴值不对？重新指定四个已知刻度 | 个别点偏了？选中修改，支持撤销 |
|:---:|:---:|
| ![坐标标定](docs/screens/calibration.png) | ![更新单点](docs/screens/edit.png) |

**想先试一张图？** 启动后选择首页的「XY · 应力应变」，无需准备文件。也可以粘贴截图或直接拖入图片。处理整篇文献时，使用「批量取图」自动找图、识别并导出。

[浏览 25 张实机截图，跟着操作](docs/walkthrough.md) · [查阅批量处理、配读与工程管理](docs/guide-zh-CN.md)

[简体中文](docs/guide-zh-CN.md) · [繁體中文](docs/guide-zh-TW.md) · [English](docs/guide-en.md) · [日本語](docs/guide-ja.md) · [한국어](docs/guide-ko.md) · [Deutsch](docs/guide-de.md) · [Français](docs/guide-fr.md) · [Español](docs/guide-es.md) · [Português (Brasil)](docs/guide-pt-BR.md) · [Русский](docs/guide-ru.md)

**Windows x64** · [EXE / ZIP](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [SHA-256](#install) · [第一次取点](#first-point) · [命令行示例](#cli)

请在 **设置 → 语言 / Language** 选择界面语言。安装时会按 Windows 显示语言预选，升级保留已有语言设置。按 F1 打开对应语言的离线手册。

Select the interface language under **设置 → 语言 / Language**. Setup suggests your Windows display language. Upgrades preserve your preference. F1 opens offline help in the current interface language.

已确认的点线数据还可导出为 TXT 或 DAT。

<a name="install"></a>
## 下载与安装

适用于 Windows 10 和 Windows 11 x64，无需另装 Python。在[发行页](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0)的 Assets 中选择独立 EXE 或完整 ZIP。ZIP 请先解压，两者内含相同的安装程序。保存工程并退出旧版后运行安装器。启动后可在帮助菜单查看版本。

| 附件 | 字节数 | SHA-256 |
| --- | ---: | --- |
| [PlotPicker-1.0.0-Setup-x64.exe](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v1.0.0/PlotPicker-1.0.0-Setup-x64.exe) | 283391398 | `ef7b7fd82b66dbc3b5ef262516b3808352e11437e573726f0fb3e2892f7690e7` |
| [PlotPicker-1.0.0-Full-x64.zip](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v1.0.0/PlotPicker-1.0.0-Full-x64.zip) | 283392720 | `68860e4e1ee4483f6e12cb553ecaa1b5d03106b8e9d11ced77cb3df01ac2da7b` |
| [PlotPicker-1.0.0-Qt-Sources.zip](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v1.0.0/PlotPicker-1.0.0-Qt-Sources.zip) | 86712398 | `7c940c9c92ba0b481e3468841e5e2b58fdaf1fe63a6c303181b19b11f42e999e` |

Windows 安装程序未附 Authenticode 签名。请在下载目录用 PowerShell 运行对应命令。文件大小或摘要不符时请停止安装并重新下载。

~~~powershell
Get-FileHash -Algorithm SHA256 .\PlotPicker-1.0.0-Setup-x64.exe
Get-FileHash -Algorithm SHA256 .\PlotPicker-1.0.0-Full-x64.zip
Get-FileHash -Algorithm SHA256 .\PlotPicker-1.0.0-Qt-Sources.zip
~~~

Qt 对应源码 ZIP 供需要自行构建或替换 Qt 组件的用户下载，含官方 Qt、PySide6 6.12.1 开源模块及构建与替换说明。PlotPicker 的专有应用源码不在其中。

## 1.0.0 更新内容

- 单图先一键识图，随时切换原图或按系列查看识别的点线。满意后导出数据，需要调整时可直接进入手工修正。
- 增加多种坐标图的自动判型与取数，支持 XY 轴各选两个已知刻度进行标定。改进圆图记录仪、多系列曲线、柱状图及饼图处理，Excel 可重绘多类图表。
- 新增图表案例、主题配色、悬停提示开关和文件夹记忆。复杂图、双量程及纸盘时间请对照原图核实。
- 适用于 Windows 10 或 11 的 64 位系统。安装前请保存工程并退出旧版。

<a name="first-point"></a>
## 第一次识图

1. 从首页示例开始，或选择、粘贴、拖入自己的图片。点“一键识图”。
2. 点“只看原图”隐藏叠加点线，再点一次恢复。可以全选、全不选或逐系列核对。
3. 检查端点、交叉处、坐标和单位。需要调整时进入“手工修正”。XY 图可以在横纵轴上各选两个已知刻度做标定。
4. 满意后点“导出数据”，在 Excel 核对读数与重绘图表。文献批量取图仍会自动找图、识别并导出。

按 F1 打开离线练习。解压练习包，导入 P01.png。安装版的文档取数测试读到 16 个测点。曲线采样行数可能与测点数量不同。

<a name="cli"></a>

## 在安装目录试用命令行

在安装目录打开 PowerShell，每段都能单独运行。示例使用随附的命令行和图片。

**查看工作台接口**　下列命令列出可用操作，输出中包含查看状态的 state 和读取坐标的 points。

~~~powershell
.\plotpicker.cmd ui describe
~~~

**从练习图提取曲线**　下列命令在临时目录中创建一个新文件夹，生成 Excel 工作簿、可复核的工程和批量取图清单。请对照原图核实测点和坐标。

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

**查看本机 MCP 配置**　运行后会显示指向当前安装目录的 JSON 配置，入口参数为 `--cli` 和 `mcp`。此命令只输出配置。

~~~powershell
.\plotpicker.cmd mcp-config
~~~

## 交付前再看一遍

对照原图抽查每组首点、末点、峰值和交叉处。检查左右轴、对数刻度、负号和单位，保留无法确认的位置。图上读数受分辨率和印刷线宽影响。更多示例见[坐标练习](docs/guide-zh-CN.md#scales)、[预测线取样](docs/guide-zh-CN.md#sample)、[配读与回折](docs/guide-zh-CN.md#pair)和[常见问题](docs/guide-zh-CN.md#faq)。

由 [jinkuangh496](https://github.com/jinkuangh496) 发布。第三方组件的署名和许可见安装目录中的 `resources/third-party/THIRD-PARTY-NOTICES.txt`。详情见 [公开声明](https://github.com/jinkuangh496/PlotPicker-public/blob/main/NOTICE.md)。
