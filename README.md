# PlotPicker 0.1.0

[查看 0.1.0 发布页](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.1.0)

从曲线图和散点图中读取坐标，复核后导出 Excel、TXT 或 DAT。首版支持从图片、PDF 和 Word 文档提取图表，可手动标定取点，也能生成曲线初稿、分段复核、配读多幅图并保存到工程库。

## 下载与安装

适用于 **Windows x64**。下列两个附件任选一个即可，安装时无需联网、另装 Python 或下载组件。

- **完整离线 ZIP** 内含安装程序和中文校验说明，适合留存或转交。请先完整解压。
- **独立 EXE** 可直接安装，与 ZIP 内的安装程序逐字节相同。

在发布页的 Assets 区下载。GitHub 自动生成的 Source code 压缩包只包含本仓库的公开说明，不能安装软件。

| 下载 | 字节数 | SHA-256 |
| --- | ---: | --- |
| [PlotPicker-0.1.0-Full-x64.zip](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v0.1.0/PlotPicker-0.1.0-Full-x64.zip) | 86288117 | `78affa3fa78224ffb5f39cb0a45b48ef2fad46cf797c2c48bcc587c3d216ca29` |
| [PlotPicker-0.1.0-Setup-x64.exe](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v0.1.0/PlotPicker-0.1.0-Setup-x64.exe) | 86286389 | `0a8256ae8baf4f9bc5b82e9a104a3266a49f692ce8e0240257427fa9d91c8448` |

## 核对文件

在下载目录打开 PowerShell，根据实际下载的文件运行对应命令。

~~~powershell
Get-FileHash -Algorithm SHA256 .\PlotPicker-0.1.0-Full-x64.zip
Get-FileHash -Algorithm SHA256 .\PlotPicker-0.1.0-Setup-x64.exe
~~~

比对上表中的完整摘要，大小写不影响结果。若不一致，请停止安装并重新下载。安装程序未附 Windows Authenticode 数字签名。软件内的更新清单使用独立的 Ed25519 签名。

## 第一次使用

1. 保存工作并退出已打开的 PlotPicker，运行 EXE，按向导为当前用户安装。
2. 启动后从“帮助 → 关于 PlotPicker”核对版本 0.1.0。试用期为 30 天，激活入口在“帮助 → 注册与授权”。
3. 按 F1 打开中文手册，跟随 05a 示例练习。请对照原图核查自动取数结果，特别留意双轴、交叉和遮挡处。

**自动更新检查**　安装版每次启动约 4 秒后在后台检查更新。仅发现更高版本时才提示，下载和安装分别征得你的确认。离线时可照常使用。需要立即检查时，打开“帮助 → 关于 PlotPicker”并选择“是”。

旧版二进制 DOC 和 WPS 文字文档可能需要本机另装转换器，也可先另存为 DOCX 或 PDF。

## 在安装目录试用命令行

在安装目录打开 PowerShell，每段都能单独运行。示例使用随附的命令行和图片。

**查看工作台接口**　下列命令列出可用操作，输出中包含查看状态的 state 和读取坐标的 points。

~~~powershell
.\plotpicker.cmd ui describe
~~~

**从练习图提取曲线**　下列命令在临时目录中创建一个新文件夹，生成 Excel 工作簿、可复核的工程和批量取图清单。打开工作簿，对照原图检查曲线与坐标。

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

**查看本机 MCP 配置**　运行后会显示指向当前安装目录的 JSON 配置，入口参数为 `--cli` 和 `mcp`。此命令只输出配置。

~~~powershell
.\plotpicker.cmd mcp-config
~~~

由 [jinkuangh496](https://github.com/jinkuangh496) 发布。第三方组件的署名和许可见安装目录中的 `resources/third-party/THIRD-PARTY-NOTICES.txt`。详情见 [公开声明](https://github.com/jinkuangh496/PlotPicker-public/blob/v0.1.0/NOTICE.md)。
