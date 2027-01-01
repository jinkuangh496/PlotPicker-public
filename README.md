# PlotPicker 0.9.0

[简体中文](docs/guide-zh-CN.md) · [繁體中文](docs/guide-zh-TW.md) · [English](docs/guide-en.md) · [日本語](docs/guide-ja.md) · [한국어](docs/guide-ko.md) · [Deutsch](docs/guide-de.md) · [Français](docs/guide-fr.md) · [Español](docs/guide-es.md) · [Português (Brasil)](docs/guide-pt-BR.md) · [Русский](docs/guide-ru.md)

**Windows x64** · [EXE / ZIP](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) · [SHA-256](#install) · [视频教程（60 集）](#video-tutorials) · [第一次取点](#first-point) · [命令行示例](#cli)

| Language | PlotPicker | 05a → Excel |
| --- | --- | --- |
| **[简体中文](docs/guide-zh-CN.md)** | 从图片或 PDF 读取数据，在 Excel 里核对原图和曲线。 [下载](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [第一次取点](docs/guide-zh-CN.md#first) · [一键识图导出](docs/guide-zh-CN.md#guide) |
| **[繁體中文](docs/guide-zh-TW.md)** | 從圖片或 PDF 擷取圖表資料，在 Excel 中對照原圖與曲線。 [下載](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [第一次取點](docs/guide-zh-TW.md#first) · [一鍵辨識匯出](docs/guide-zh-TW.md#guide) |
| **[English](docs/guide-en.md)** | Digitize charts in images and PDFs. Compare the extracted curves with the original in Excel. [Download](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Pick your first point](docs/guide-en.md#first) · [Auto export](docs/guide-en.md#guide) |
| **[日本語](docs/guide-ja.md)** | 画像や PDF のグラフを数値化し、Excel で元の図と曲線を照合できます。 [ダウンロード](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [最初の 1 点を読む](docs/guide-ja.md#first) · [自動出力](docs/guide-ja.md#guide) |
| **[한국어](docs/guide-ko.md)** | 이미지와 PDF의 그래프에서 데이터를 추출하고 Excel에서 원본과 곡선을 비교하세요. [다운로드](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [첫 점 찍기](docs/guide-ko.md#first) · [자동 내보내기](docs/guide-ko.md#guide) |
| **[Deutsch](docs/guide-de.md)** | Lesen Sie Werte aus Diagrammen in Bildern und PDFs ab. Vergleichen Sie die Kurven in Excel mit dem Original. [Herunterladen](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Ersten Punkt bestimmen](docs/guide-de.md#first) · [Autoexport](docs/guide-de.md#guide) |
| **[Français](docs/guide-fr.md)** | Extrayez les données des graphiques d’images ou de PDF et comparez les courbes à l’original dans Excel. [Télécharger](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Relever un premier point](docs/guide-fr.md#first) · [Export automatique](docs/guide-fr.md#guide) |
| **[Español](docs/guide-es.md)** | Extraiga datos de gráficos en imágenes y PDF. Compare las curvas con el original en Excel. [Descargar](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Marcar el primer punto](docs/guide-es.md#first) · [Exportación automática](docs/guide-es.md#guide) |
| **[Português (Brasil)](docs/guide-pt-BR.md)** | Extraia dados de gráficos em imagens e PDFs e compare as curvas com o original no Excel. [Baixar](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Marcar o primeiro ponto](docs/guide-pt-BR.md#first) · [Exportação automática](docs/guide-pt-BR.md#guide) |
| **[Русский](docs/guide-ru.md)** | Получите данные графиков из изображений и PDF. Сравните кривые с оригиналом в Excel. [Скачать](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0) | [Снять первую точку](docs/guide-ru.md#first) · [Автоэкспорт](docs/guide-ru.md#guide) |

**Excel · Python**　[热图复原](docs/guide-zh-CN.md#redraw) · [Heatmap reconstruction](docs/guide-en.md#redraw) · [ヒートマップの再現](docs/guide-ja.md#redraw)

请在 **设置 → 语言 / Language** 选择界面语言。安装时会按 Windows 显示语言预选，升级保留已有语言设置。按 F1 打开对应语言的离线手册。

Select the interface language under **设置 → 语言 / Language**. Setup suggests your Windows display language. Upgrades preserve your preference. F1 opens offline help in the current interface language.

**从图片和文档中的图表读取数据，在 Excel 对照原图和复原图。** 已确认的点线数据还可导出为 TXT 或 DAT。

<a name="video-tutorials"></a>
## 一分钟学取数 · 60 集视频教程

**[下载 60 集离线合集（359 MiB）](https://github.com/jinkuangh496/PlotPicker-public/releases/download/tutorials-001-060/PlotPicker-001-060.zip)** · [单独下载练习文件（2 MiB）](https://github.com/jinkuangh496/PlotPicker-public/releases/download/tutorials-001-060/PlotPicker-Practice-001-060.zip) · [分集目录与 SHA-256 校验值](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/tutorials-001-060)

每集约 1 分钟，普通话讲解，1080p 画面配中英文字幕和鼠标点击提示。合集内含练习文件、离线播放器和独立字幕。**完整解压后打开 `lessons.html`**，可搜索集号或主题，点击讲解文字跳到对应操作。

- **第一次使用**　目录默认显示 45 集新课。切换到「全部 60 集」，从 PP-001 开始。解压 `取数练习-0.5.0.zip`，打开 `01-002.png`，试着读出 12 个点并核对最低点。
- **处理 PDF**　单页矢量图用 `Ctrl+Alt+I` 原样导入。提取整份文档看 PP-009，指定页码或手动补框看 PP-010、011。
- **复核和导出**　手工标定与编辑看 PP-013 至 032，导出已有点位看 PP-038，预测曲线取样看 PP-042 至 046，识别表编辑看 PP-047 至 051。
- **多图和矢量图**　PP-052 至 056 演示 05a 的图例配对与疑点复核。PP-057 至 060 用默认库的沉降图练习区分同色符号、折线节点和日期读数。

新课使用 PlotPicker 0.5.0，另保留 15 集早期课程。早期画面中的「原图识别」在 0.9.0 中对应「一键识图导出」。

## 按你的任务选择入口

| 我想做什么 | 从哪里开始 | 如何判断成功 |
| --- | --- | --- |
| 一张图直接出表 | 首页选图、拖入或粘贴 → [一键识图导出](docs/guide-zh-CN.md#guide) | 在输出目录打开工作簿，先看“识图摘要”和各页“读数” |
| 复制同工况的 X、Y | [设置 → Excel 导出列](docs/guide-zh-CN.md#export) | “读数 1”每个系列独占一对坐标列，按需增加像素、方法和提示 |
| 读柱形图和混合图 | [按类别核对柱端和折线](docs/guide-zh-CN.md#bars) | 逐项检查图上标注、读数空格及百分比右轴 |
| 查看色场或重画热图 | [设置 → Excel 特殊图形复原](docs/guide-zh-CN.md#redraw) | 切换高清图片或单元格像素，复制“Python 复原 1”中的脚本 |
| 按公共 q 读出三个量 | [双图配读](docs/guide-zh-CN.md#pair) | 从“三列配读”复制 εₐ、q、p，检查分支和缺值 |
| 读取几个准确的点 | [框选和标定](docs/guide-zh-CN.md#axes) → 手动取点 | 用没参与标定的刻度验证，再查原始像素和 X、Y |
| 读出多组点线 | 自动读轴 → [核对图例](docs/guide-zh-CN.md#legend) → 自动识别 → [复核](docs/guide-zh-CN.md#repair) | 对照交叉、峰谷和端点，确认结果后保存 |
| 从 PDF、Word、WPS 取图 | 智能助手 → [批量取图](docs/guide-zh-CN.md#document-batch) | 逐图检查工作簿，有点线工程的图可用 Ctrl+O 重开待核稿 |
| 比较试验与预测 | [同 X 比 Y、同 Y 比 X](docs/guide-zh-CN.md#compare) | 核对来源节点、分支和差值方向。空白表示需要检查 |
| 双轴、多子图或回折曲线 | [整图检查](docs/guide-zh-CN.md#whole) → [双图配读](docs/guide-zh-CN.md#multi) | 分开看左右轴和单位，检查重合段及多解 |
| 下次继续或交给同事 | [工程库与工作文件](docs/guide-zh-CN.md#library) | Ctrl+O 重开文件，确认原图、系列、点和分段可恢复 |
| 使用智能助手或外部客户端 | [模型设置](docs/guide-zh-CN.md#assistant) · [WorkBuddy、MCP、CLI](docs/guide-zh-CN.md#automation) | 先只读核对会话和点数，再授权执行操作 |

<a name="install"></a>

## 下载、安装和升级

**[查看 PlotPicker 0.9.0 正式发行页](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v0.9.0)**

适用于 **Windows 10 / 11 x64**。请在发行页的 Assets 中下载独立 EXE 或完整 ZIP。安装无需另装 Python。ZIP 内的安装程序与独立 EXE 完全相同，另附中文校验说明。请完整解压后再安装。

Qt 对应源码 ZIP 供需要自行构建或替换 Qt 组件的用户下载，含官方 Qt、PySide6 6.12.1 开源模块及构建与替换说明。PlotPicker 的专有应用源码不在其中。 GitHub 自动生成的 Source code 归档只含公开说明，安装时无需下载。

| 附件 | 字节数 | SHA-256 |
| --- | ---: | --- |
| [PlotPicker-0.9.0-Setup-x64.exe](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v0.9.0/PlotPicker-0.9.0-Setup-x64.exe) | 290411197 | `08a62476cdf233cd37178ec21e83459e73821bcc068b00a25586c1abf0788262` |
| [PlotPicker-0.9.0-Full-x64.zip](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v0.9.0/PlotPicker-0.9.0-Full-x64.zip) | 290412519 | `adc2aa38eab62c8440d1fab4bee10c4d64c2778ddfa616ccb789a2b71ef7de28` |
| [PlotPicker-0.9.0-Qt-Sources.zip](https://github.com/jinkuangh496/PlotPicker-public/releases/download/v0.9.0/PlotPicker-0.9.0-Qt-Sources.zip) | 86712398 | `b67164d4e6a5a2eb895f9897ab724bff6d730eb7b11d7e51ad1b988f588c34ec` |

## 0.9.0 更新内容

- 新版采用 QT880 界面。打开、拖入或粘贴图片后可直接识图导出 Excel，需要调整时再进入工作台修正。
- 改进对数轴、反向轴、虚线趋势、多系列曲线及密集标记的识别。重叠、遮挡、轴标题和单位仍请对照原图核实。
- 更新离线帮助，增加五组自制练习、参考工作簿和重绘对照。
- 安装前请保存工程并退出旧版。请在 Windows 10 或 11 的 64 位环境使用。

### 先识图，必要时再修正

拖入或粘贴图片，也可在首页直接点“一键识图导出”选图。点“打开 Excel”检查图表、读数及原图。需要修改时点“在工作台修正”，按 Ctrl+E 导出修正结果。再次识别将重新读取原图。

### 从工作台核对三端操作

在首页点“手动修正”进入工作台。在内置智能助手中输入“帮我点一下当前的阶段引导，转到它推荐的位置”，核对操作计划和实际跳转。也可以在安装目录打开 PowerShell，运行 `.\plotpicker.cmd ui audit` 检查控件登记，再用 `.\plotpicker.cmd ui state` 查看当前阶段和点数。MCP 客户端可连接同一工作台。处理文档时请等待任务结束，打开实际输出文件检查结果。

### 选择 PDF 入口

- 一张单页矢量图用 **Ctrl+Alt+I** 原样导入，放大检查曲线和标记。
- 按页挑图用 **Ctrl+B** 打开文献页，选择 PDF 和草稿目录，填写页码后查找图框。核对勾选项再运行，打开草稿复核。
- 需要整份文档的结果时在助手中选择 **批量取图**，在输出目录查看工作簿和清单。

## 核对文件

在下载目录打开 PowerShell，根据实际下载的文件运行对应命令。

~~~powershell
Get-FileHash -Algorithm SHA256 .\PlotPicker-0.9.0-Full-x64.zip
Get-FileHash -Algorithm SHA256 .\PlotPicker-0.9.0-Setup-x64.exe
~~~

比对上表中的完整摘要，大小写不影响结果。若不一致，请停止安装并重新下载。安装程序未附 Windows Authenticode 数字签名。软件内的更新清单使用独立的 Ed25519 签名。

## 安装或升级到 0.9.0

1. 保存项目和待核稿，退出正在运行的 PlotPicker。首次安装直接运行已核验的 EXE，覆盖升级请保留原安装目录。桌面快捷方式默认勾选，可取消。
2. 已安装旧版也可以在“帮助 → 关于 PlotPicker”检查更新。核对版本和文件大小后确认下载。程序校验通过后会再次询问是否退出并安装。选择“否”可继续工作。
3. 启动后在“帮助 → 关于 PlotPicker”核对版本 0.9.0。按 F1 打开带图示、练习图和搜索功能的多语言离线帮助。30 天试用和激活方法见[授权说明](docs/guide-zh-CN.md#keys)。

安装版启动约 4 秒后在后台检查更新。离线仍可用本机取数功能。下载或校验失败时请保留旧版并稍后重试。

## 快速出表与导出修订稿

**试试离线练习**　按 F1 打开帮助，解压练习包到可写目录，拖入 P01.png，再点“一键识图导出”。在 Excel 的“读数 1”核对测点，在“重绘图表”与原图交叉检查。该示例实测可读出 16 个测点。曲线的采样行数和测点数可能不同。

工作簿通常保存在原图或项目旁边。粘贴的图片、主动载入的示例等没有原文件路径时，查看用户目录下的 `Documents\PlotPicker`。图片裁剪或压缩后结果可能不同。请按“识图摘要”核对图框、疑点和缺失页。

**保留手动修正**　确认初稿并应用修改后按 Ctrl+S 保存项目，再按 Ctrl+E 导出已核对的点。一键识图每次都从当前原图重新读取。它会保留你的编辑，但不会把这些编辑合进一键生成的表格。

<a name="first-point"></a>

## 从 05a 的一个红圈读到 Excel

1. 进入“手动修正”，在示例列表选 **05a 应力应变**，点击“载入示例”。选“框选”，沿左上子图黑框中心线从左上拖到右下，排除数字、轴标题和图框外的空白。
2. 在“标定”页保留原图像素框，横轴 εₐ 设为线性、左 0 右 12、单位 %。纵轴 q 设为线性、下 0 上 150、单位 kPa。
3. 点击“手动取点”，把鼠标悬停在图框中心。底部应约为 X=6、Y=75。若方向不符，先检查 Y1 和 Y2。
4. 选择“VC 试验”，放大到横轴 6 略右，点空心红圈中心。应接近 **6.2%、135 kPa**。若 Y 接近 132，可能点中了下方实线，按 Ctrl+Z 重试。
5. Ctrl+S 保存为 `练习.plotpicker`，Ctrl+E 导出为 `练习.xlsx`。保持默认导出列，工作簿打开后查看“读数 1”中“VC · 试验”的 **A3 和 B3**，应接近 **6.2 和 135**。百分数沿用图面数值。

## 从复原图回到数据

1. 导入一张矩阵热图或带色标的二维色场，点“一键识图导出”。在“读数 1”查看第一列和第二行的坐标或类别，B3 是第一个值。在“重绘图表”对照色阶、行剖面和“导入原图”。
2. **高清图片** 保存导出时的读数效果。若希望改值后颜色立即变化，在“设置 → Excel 特殊图形复原”改选 **单元格像素** 后重新导出。两种方式保留相同读数。
3. 需要独立绘图时，点击图上方的 **Python 1**，复制“Python 复原 1”中 A 列的完整代码。脚本带有导出时的数据，可在配有 NumPy 和 Matplotlib 的 Python 3 环境运行。见[操作步骤和常见问题](docs/guide-zh-CN.md#redraw)。

工作簿包含导入的整张图片。分享文件或脚本前，请先确认其中的图像和读数可以对外提供。

## 怎样选文件格式

| 格式 | 适用场景 | 核对方法 |
| --- | --- | --- |
| .plotpicker / .plotdraft | 继续编辑或稍后复核 | Ctrl+O 打开，检查标定、系列和原图 |
| .xlsx | 图表、物理坐标、导入原图及复核记录 | “读数 1”等工作表第 1 行是分组，第 2 行是字段和单位，第 3 行起为数据 |
| .txt | 保留列名和工况，筛选多系列明细 | UTF-8、制表符分列，名称按文本导入 |
| .dat | 绘图软件读取两列数值 | 跳过 # 注释，用空行区分连续段 |

导出 Excel 后到输出目录找到文件，为 .xlsx 指定 Excel 或 WPS 等默认程序。批量取图和命令行只写入文件。旧版二进制 DOC、WPS 文档可能需要本机转换器，也可以先另存为 DOCX 或 PDF。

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
