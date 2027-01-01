# PlotPicker 1.0.0 user guide

> In 1.0.0, drop or paste an image and run recognition. Toggle the original to check each series. Correct the result if necessary, then export the data. Earlier instructions that combine recognition and export now require these two separate actions. Batch jobs still export automatically. Press F1 for help.

[简体中文](guide-zh-CN.md) · [繁體中文](guide-zh-TW.md) · **English** · [日本語](guide-ja.md) · [한국어](guide-ko.md) · [Deutsch](guide-de.md) · [Français](guide-fr.md) · [Español](guide-es.md) · [Português (Brasil)](guide-pt-BR.md) · [Русский](guide-ru.md)

**Reading a PDF**  Import a single-page vector plot directly to inspect paths and individual markers. For a paper with multiple pages, use the batch workflow to select pages and chart regions. Check axes, units and legends before export. HEIC and HEIF require Windows codecs.

Setup suggests your Windows display language. Press F1 for offline help in the current interface language. The interface offers ten languages. Save a separate working copy from the sample library. Check and edit recognition tables, then export a copy. Ctrl+Alt+R reopens the last successful recognition snapshot. Review each assistant plan and check your data policy before using a cloud service.

With one workspace open, run `.\plotpicker.cmd ui audit` in PowerShell from the installation folder. Use `.\plotpicker.cmd ui state` to read the current tab and point count. After a write, read the control again and verify the result once background processing finishes.

[Home](../README.md)

This guide covers the 34 main topics in the Windows x64 help. Chinese labels match the buttons and worksheet tabs you will see. Start with [one point on 05a](#first) or [one-click Excel export](#guide). Press F1 for the illustrated help and interactive practice charts. Some specialist examples require your own source papers or test figures.

## Contents

1. [Start with a question](#intro)
2. [One-click recognition and Excel](#guide)
3. [Read different chart types and redraw a heatmap](#graphs)
4. [Check bars, labels and a second axis](#bars)
5. [Extract figures from documents](#document-batch)
6. [Save, resume and share](#library)
7. [Choose a model and control sharing](#assistant)
8. [Connect WorkBuddy, Codex or PowerShell](#automation)
9. [Review all panels and both Y axes](#whole)
10. [Dates, stress scales and obscured symbols](#readings)
11. [First measurement with 05a](#first)
12. [Follow a branch or stop at a gap](#journey)
13. [Inspect optional visual assistance](#vision)
14. [Quick extraction and PDF pages](#literature)
15. [Open images and switch projects](#files)
16. [Check automatic calibration](#axes)
17. [Five calibration checks](#scales)
18. [Inner axes and multiple frames](#special)
19. [Match the legend to series](#legend)
20. [Place, move and split points](#pick)
21. [Recognize C14 and confirm a draft](#auto)
22. [Fix crossings and broken lines](#repair)
23. [Resample prediction lines](#sample)
24. [Compare observations with predictions](#compare)
25. [Read two panels together](#multi)
26. [Match two charts at equal q](#pair)
27. [Separate same-color CU curves](#cu-density)
28. [Record decisions and missing returns](#cu-active)
29. [Review alternative paths and extrema](#cu-feedback)
30. [Choose Excel, TXT or DAT](#export)
31. [Run a reproducible batch](#batch)
32. [Shortcuts and activation](#keys)
33. [Install and update on Windows x64](#updates)
34. [Troubleshooting before delivery](#faq)

<a name="intro"></a>

## 1. Start with a question

PlotPicker turns a two-dimensional chart into a table of coordinates. A **series** is one set of markers or one curve. A **condition** groups series from the same test. For example, red circles and a red prediction line need different series names but the same condition, VC. **Calibration** maps pixels to axis values.

* Need a quick table? Import a picture and use [one-click export](#guide).
* Need a few defensible measurements? Follow [the 05a exercise](#first). Check a tick you did not use for calibration.
* Need many curves? Read the axes, assign the legend, generate a draft, review it and then export. Save the editable project separately.

Measurements inherit the resolution and line width of the source. Sampling a visible curve cannot recover the author's original calculation steps. Keep ambiguous crossings flagged.

<a name="guide"></a>

## 2. One-click recognition and Excel

1. Press **Ctrl+I** and choose a PNG, JPEG, BMP, TIFF, WebP or GIF. The limit for one-click recognition is 160 MiB and 40 million pixels.
2. Click the green **一键识图导出** button. It reads the full image currently loaded in memory. Zoom, manual corrections and pending draft points stay untouched. No model key is needed. When you have only the untouched startup example or have closed the project, the button opens a file picker. Cancelling creates no file.
3. After saving, the app opens the output folder and workbook. Check **识图摘要** for warnings or incomplete panels. Follow a sheet link to **读数 1**. Row 1 identifies groups, row 2 gives fields and units, and data begin in row 3. For optional pixel coordinates and review notes, see [Excel settings](#export).
4. Look next to the image or the project. Pasted images and explicitly loaded examples go to **Documents\PlotPicker** in your user folder. The name comes from the caption or the image name followed by “-自动取数.xlsx”. A number prevents collisions.

Try the original **C14** example. Look for four conditions and eight series on one sheet, with the observation and prediction for each condition side by side. Different crops can change those counts. For corrected values, confirm your draft and use **Ctrl+E**. The blue hint at lower left shows what is blocking a grey control.

<a name="graphs"></a>

## 3. Read different chart types and redraw a heatmap

Compare **重绘图表** to **导入原图**, including the units, legend and axis directions. Read yellow cells and their comments before reusing values. A blank may indicate a gap, ambiguity or missing data. Excel draws ordinary lines, bars, scatter and pie charts directly. You can edit their source values in the workbook.

| If your image contains | Check these details |
| --- | --- |
| Axis break, inset or second axis | Each visible range or inset may have its own calibration. Check the axis title before selecting a left or right candidate. An inset may repeat points from the main panel. |
| Intervals, box plots or violins | Error bars report endpoints. Subtract the center from the upper limit and the lower limit from the center for positive and negative errors. A violin supplies an outline. Summary statistics cannot recover individual observations. |
| Dates, percentages or shares | A tick printed as 20% may appear as 0.2 with Excel percentage formatting. A numeric tick of 20 on an axis labeled (%) remains 20. Shares labeled 占比 (%) use 0–100. |
| Polar, radar or ternary plots | Check the angle origin and direction. A radius may be relative to the outer ring. Ternary columns follow the left, right and top vertices and should total about 100. |
| Flow, vectors or projections | Verify arrows manually. Flow width gives relative quantities unless a total is known. Add vector components to the start coordinates. A projection alone cannot identify an occluded point or its depth. |

<a name="redraw"></a>

### Try a heatmap in Excel

1. Choose **设置 → Excel 特殊图形复原 → 高清图片（默认）**. Import a matrix or a 2D field with visible ticks and a color scale, then click **一键识图导出**.
2. In **读数 1**, find the X labels in row 2 and the Y labels in the first column. B3 contains the first value. Compare peaks and orientation with the original. The high-resolution rendering is a snapshot of these data. Smoothing the display adds no measurements.
3. To see colors change when editing, select **单元格像素** and export again. Change B3 to a value near the other end of the scale. Check the first colored cell and row profile, then undo with Ctrl+Z. Both choices preserve the same data and editable profiles. The setting is saved locally for future exports.

### Run a Python reconstruction

In **重绘图表**, follow **Python 1** to **Python 复原 1** for a supported chart. Copy the full range in column A, including its comment lines. If only the first cell is selected, enter the range shown in row 2 into the Excel name box and press Enter. Paste the selection into a UTF-8 text file named `plot.py`. From a writable folder with Python 3, run the following commands.

~~~powershell
python -m pip install -U numpy matplotlib
python plot.py
~~~

The script displays the figure and saves a time-stamped PNG. It includes the exported readings, so it requires neither the original image nor the workbook. Later edits in Excel do not update this copy. Check the data before sharing the script. Viewing the workbook itself requires no macros or Python.

<a name="bars"></a>

## 4. Check bars, labels and a second axis

For a chart with clear ticks and a common baseline, use **一键识图导出**. Compare rows by category and columns by series. Open **重绘数据 1** for a combined bar and line chart. Preserve blanks where a short or obscured bar cannot be measured. To check whether a value came from the bar end (**柱端**) or a printed label (**图上标注**), enable **取数方法** under **设置 → Excel 导出列** before exporting.

For example, a plot showing processing times for 50, 300, 1000 and 3000 iterations may have printed labels of 7, 36, 123 and 332 minutes. Compare the shortest bar with its cell comment. A thick outline can affect the length estimate. For a percentage line over bars, check the right axis and keep the line values separate from bar heights.

<a name="document-batch"></a>

## 5. Extract figures from documents

In **智能助手 → 批量取图**, Ctrl-click multiple reports or images and choose a writable output directory. This local operation works without a model account. When a library is connected, answer Yes to add each successful project or No to write files only. **停止取图** stops subsequent work. Completed results remain.

For a test, insert C14 into a blank DOCX and type “图 1 围压试验曲线” in the paragraph below. Run extraction and find that caption in **批量取图清单.json**. Check the source, page and figure number. Open the XLSX for each recognized figure. When an editable point or line project is available, reopen its **.plotdraft** with Ctrl+O to verify units and points. For a specialized table alone, check the original image in Excel. PDFs can contain embedded bitmaps and vector charts. Old binary DOC or WPS files may require a local converter. If extraction misses a figure, save as DOCX or PDF, or import a high-resolution crop with its axes and legend.

<a name="library"></a>

## 6. Save, resume and share

| What you need | Action | File |
| --- | --- | --- |
| Editable confirmed work | **Ctrl+S** or Save As **Ctrl+Shift+S** | .plotpicker |
| Review in progress | **复核 → 存待核** | .plotdraft |
| Several named projects | **文件 → 工程库 → 新建库** | .plotlibrary |

Add a name and a note, then add the current work. Search by note, title or original filename. Double-click a row to resume. To replace an entry, select it and confirm **更新内容**. Saving a separate file does not refresh the entry. **另存文件** makes a portable copy. **另存库** snapshots the whole library to a new file while keeping the original connected. Disconnect before moving a library. The SQLite library is unencrypted. Protect it like the original images. Deleting a project moves it to the library’s **Recycle bin**. Select it there and choose **Restore as a copy** to recover it under a new ID.

<a name="assistant"></a>

## 7. Choose a model and control sharing

Open **智能助手 → 模型设置**. Choose a provider, confirm the endpoint and model ID, enter your own key, and click **保存并返回**. Saving does not call the provider. Restart and check for a masked key and “已恢复本机加密设置”. Each provider's profile is protected with Windows DPAPI under the current user. You may need to enter a previously unsaved key once.

DeepSeek defaults to 1,048,576 tokens. Enter a smaller integer such as 32768 if required by your model. **最大** restores the default. The budget includes replies. Add units or conventions as background. Use **Ctrl+Enter** to ask for the point count first. Check proposed actions before **确认执行**. **停止** stops future actions and leaves completed changes in place. Send **/清空** to clear the conversation.

A request can send recent messages, workbench state, available controls and operation results to the selected provider. Check what you share. Use a trusted local endpoint for sensitive material. Never paste keys into prompts, project files or shared configurations.

<a name="automation"></a>

## 8. Connect WorkBuddy, Codex or PowerShell

Start PlotPicker under the same Windows account. Open **智能助手 → MCP / CLI**. Check “本机已就绪” and the process ID (PID). **复制 WorkBuddy / MCP 配置** copies JSON. In WorkBuddy open **插件 → MCP 服务器 → 配置 MCP**. Paste the full JSON into an empty configuration, or merge just the plotpicker entry under mcpServers. Save and check the connection. For Codex, use **复制 Codex 配置** and merge the result into config.toml. Regenerate the settings after moving the installation.

Ask the client to call **plotpicker_sessions** and **plotpicker_state** in read-only mode. Compare the point count and busy state with the window. Specify the target PID if there are multiple sessions. From PowerShell in the installation folder you can run these checks directly.

~~~powershell
.\plotpicker.cmd ui sessions
.\plotpicker.cmd ui state
.\plotpicker.cmd ui describe
.\plotpicker.cmd mcp-config
~~~

The last command prints the local executable path and the arguments --cli and mcp. The external client needs no copy of your model key. It may see unsaved work and send results to its own service. To disable external control, set PLOTPICKER_AUTOMATION=0 before starting PlotPicker.

<a name="whole"></a>

## 9. Review all panels and both Y axes

On a freshly imported or pasted image press **Ctrl+Shift+A**. The whole-image check finds frames, axes, legend entries and marks. In **待确认**, switch pages and verify both the side and unit of each Y axis. A chart with three physical panels can have five reading pages when two panels have right axes. In the date-axis example, panel 2 measures joint movement in mm on the left and daily air temperature in °C on the right.

Before confirmation, Ctrl+S saves the group as a draft. Correct obvious mistakes and inspect panels with no readings. Confirm all pages only when ready and save again as a project.

<a name="readings"></a>

## 10. Dates, stress scales and obscured symbols

Open **Ctrl+Shift+J** after the whole-image check. In a date plot, use **日期分列** for individual observations, **日期归并** for one representative observation per series and rounded day, and **曲线节点** for line vertices. Compare minimum and maximum before using a daily value. Empty candidate dates indicate uncertainty. Keep separate axes separate.

For a missing radial scale, verify the companion chart, units and test conditions or enter a known nonzero radius. Without evidence, retain pixels. With overlapping symbols, distinguish a reconstruction from a visible edge from an estimate based on neighboring directions. Retain the reference interval.

<a name="first"></a>

## 11. First measurement with 05a

1. Save any open work. Select **05a 应力应变** and click **载入示例**. Use **框选** on the top-left panel. Drag from the top of the left axis to the right end of the bottom axis, staying on the black frame. Exclude numbers and labels.
2. Under **标定** leave the pixel boxes alone. Use linear X, εₐ (%) from 0 at the left to 12 at the right. Use linear Y, q (kPa) from 0 at the bottom to 150 at the top.
3. Press **手动取点**. Hover at the center. The status bar should show about (6, 75). If Y runs backward, inspect Y1 and Y2.
4. Select **VC 试验** under **当前系列**. Zoom in and click the center of the hollow red circle just right of X=6. The **数据** row should read about **6.2%, 135 kPa**. A value near 132 suggests you clicked the solid prediction line. Undo with Ctrl+Z and retry.
5. Press Ctrl+S to save your work and Ctrl+E to export. In **读数 1**, under **VC · 试验**, check **A3 ≈ 6.2** and **B3 ≈ 135** with default columns. A pixel or two of difference is normal. Try the blue squares under HC 试验 next.

<a name="journey"></a>

## 12. Follow a branch or stop at a gap

Press **Ctrl+Shift+R** and select a row, then **看全段**. Follow the trace into and out of a junction. Click a visibly separated stroke to choose a route. An orange preview changes the data only after **应用预览**. If two lines merge, preserve the shared part or leave a gap when the exit is unclear. **Ctrl+Shift+U** opens a quicker review of unloading branches and starts hidden by an axis.

<a name="vision"></a>

## 13. Inspect optional visual assistance

Confirm calibration and press **Ctrl+Shift+I**. Preview the image tiles before deciding what to share. Check captions, units, marker and line roles, leader arrows and unknown branches individually. Accept, reject or defer each suggestion. After **转入图例** review the legend again and confirm. If you need local inference, start your compatible local vision service first.

<a name="literature"></a>

## 14. Quick extraction and PDF pages

Press **Ctrl+Q** for an open image or **Ctrl+Shift+V** to paste and start quick extraction. Pick the target stroke and inspect segment boundaries before using interpolated values. For a paper, press **Ctrl+B**, choose the PDF and output folder, enter page numbers and select panel frames. Associate a source table only if the series and units match. Rerun just the affected item. Preserve the distinction between measured symbols, sampled trends and interpolation.

<a name="files"></a>

## 15. Open images and switch projects

Use Ctrl+I for files and Ctrl+V for the clipboard. Include the labels, ticks and legend in a screenshot. Transparent pixels appear white and multi-frame images use the first frame. Text fields take precedence for paste. Changing the sample dropdown alone does not switch the image. Click **载入示例**.

Ctrl+O reopens a project with its image and applied calibration even after the source moves. Ctrl+W clears the workbench, while Alt+F4 exits the program. At a save prompt, Cancel keeps you in the current project. Pending inputs or drafts may need a separate decision.

<a name="axes"></a>

## 16. Check automatic calibration

Click **自动读轴** and choose a panel under **选择子图**. Inspect all four edges, units, minus signs, decimal points and scale types. In **核对刻度**, a blue box identifies the current tick, ! marks an excluded tick and * an edited one. A large leave-one-out pixel error means the other ticks predict a different location.

Enter the right value and press Enter or **重算**. Clear a caption mistaken for a tick. Then adjust the anchors. For manual calibration, frame the data area and use two known, well-separated ticks per axis. Hover over an unused intersection to test both axes.

<a name="scales"></a>

## 17. Five calibration checks

Open the F1 chapter **五种坐标练习图**, choose a scale, save the practice PNG, import it and turn snapping off. Frame the rectangle. Enter the printed values directly, even on log axes. Check the middle circle against this table.

| X / Y | Left → right | Bottom → top | Center |
| --- | --- | --- | --- |
| Linear / linear | 0 → 20 | 0 → 100 | 10, 50 |
| Log / linear | 1 → 10000 | 0 → 100 | 100, 50 |
| Linear / log | 0 → 20 | 0.01 → 100 | 10, 1 |
| Log / log | 1 → 10000 | 0.01 → 100 | 100, 1 |
| Reversed linear | 20 → 0 | 60 → −20 | 10, 20 |

Log axes require positive values. If endpoints match while the center is far off, check the axis type first.

<a name="special"></a>

## 18. Inner axes and multiple frames

Switch between **全图** to locate the frame and **子图** to inspect it. If axes cross inside the data area, imagine the outer rectangle and use clearly labeled ticks for the anchors. Keep negative signs on depth axes. A top horizontal axis can run in either direction. When an endpoint is unlabeled, choose an interior reference instead of guessing its value. Save a multi-panel project before beginning a single-image draft.

<a name="legend"></a>

## 19. Match the legend to series

Choose **确认并看图例**. Select a row, locate the matching symbol or leader on the image and verify its color, role and condition. Save each change with **修改本条**. Remove false entries with **排除本条** and keep at least one. Use different names for VC 试验 and VC 预测, with VC as their shared condition. Assign the first to observations and the second to prediction.

Select **确认配对并采用系列**. If points already exist, edit individual entries in **系列管理**. Use **沿用系列** for a prepared example or when the current series are already correct.

<a name="pick"></a>

## 20. Place, move and split points

Show the overlay and unlock the active series. **取点** adds points and **选择** selects existing ones. Zoom with the wheel. Drag with the right or middle button to pan. Pick marker centers and follow a line in traversal order, adding detail at corners. After automatic insertion check the order in **数据**.

With the canvas focused, arrow keys move a point by one source pixel and Shift+arrow by 0.1 pixel. Enter precise X and Y under **应用坐标**. To break the line select the first point of the next segment and click **分段**. **合并** reconnects it. Keep loops in traversal order.

### Insert, erase, reorder and copy points

Focus the canvas on **数据**. Select the active series. Use **I** to insert a missed point between existing neighbors and **P** to resume ordinary picking. Press **Tab** to pin the magnifier and double-click inside it. Press Tab again to unpin.

Press **R**, then drag over points in the desired order within each segment. Check the blue numbers before releasing. With **E**, the red preview marks points for removal. Shift-drag vertically changes the brush size in these two modes. Esc cancels before release and Ctrl+Z undoes the stroke. **V** toggles the source image and all curves, including other panels. Only the current series is edited.

After confirmation, Ctrl+C or Ctrl+Insert copies the current X/Y pairs, retaining breaks. Ctrl+Shift+C includes point details. Ctrl+Alt+C copies details for every nonempty series in the current panel, including hidden series. Copying uses original coordinates before resampling.

<a name="auto"></a>

## 21. Recognize C14 and confirm a draft

Load C14 and run **自动读轴**. Verify X=0–20% and Y=0–14000 kPa. Keep the example's series with **沿用系列**. In **自动识别** check all eight styles for the four conditions. Choose all visible unlocked series or just the current one. A normal batch accepts up to 12 series.

If a legend swatch turns into a data point, draw **框选排除区** tightly around the swatch. Start recognition. When **待确认** appears, use **下一疑点** to inspect orange flags. Correct the trace, check peaks and endpoints even when unflagged, then choose **确认结果**. Review any replacement warning before proceeding.

<a name="repair"></a>

## 22. Fix crossings and broken lines

In **复核**, move through groups and inspect individual points. **标为已核** records a review and preserves the original warning. It does not move the point. Drag isolated errors in **数据**.

For a wrong stretch, select a visible unlocked line. Use **局部重追** between two correct original nodes of the same continuous segment. Shift-click up to 32 guiding locations before choosing the end. For swapped tails, choose another editable curve of the same role, click **交叉换线** at the actual crossing and inspect both highlighted tails before applying.

<a name="sample"></a>

## 23. Resample prediction lines

Open **取样** after confirming the line. Choose a visible unlocked prediction with at least two nodes. Specify a count or spacing. Along X from 0 to 20, a single monotonic segment with 101 points gives a step of 0.2. On a percentage axis this means 0.2 percentage points. For a near-vertical curve use Y. For loops or very different units choose arc length in source pixels.

Preview the new positions. If deviation exceeds one pixel, increase the count or reduce spacing. This measures fidelity to the traced line only. Segments retain their endpoints and no values are interpolated across gaps. Click **应用取样** to apply or **恢复原始节点** to revert. Experimental observations remain unchanged.

<a name="compare"></a>

## 24. Compare observations with predictions

Use the same condition for both roles. In **对比**, hold X fixed to compare Y or hold Y fixed to compare X. Locate an observation and inspect the predicted intersection. Differences always mean **prediction minus observation**. Calculations use original nodes regardless of the output sampling density.

For a loop, inspect each purple candidate in traversal order. Choose **采用此支** for the correct branch. The choice applies to one row and direction only. **清除指定** restores automatic selection. Leave out-of-range values, gaps and unresolved intersections blank. Recheck after changing calibration or geometry.

<a name="multi"></a>

## 25. Read two panels together

Create panels from frames or combine individual projects under **子图**. Try 05a and 05b with a shared X axis. In **配读**, match conditions, confirm units and select A and B. Select a source node on A and inspect its match on B. Check missing segments and other intersections near turns. Save the entire group. Ctrl+Shift+E exports the selected pair. Use the offline review page to move point by point and inspect uncertain locations.

Open **三列配读** to copy three quantities per series, for example εₐ, q and p′. See **双图配读** for the matching evidence. Align by the common variable and branch, since row numbers alone do not identify corresponding measurements. Leave missing values blank. Pair again after changing a calibration or point.

<a name="pair"></a>

## 26. Match two charts at equal q

This specialized workflow requires two confirmed linear-axis projects from **identical source pixels**, even if filenames differ. It expects q in MPa. The ordinary 05a exercise uses kPa.

1. From the full image prepare B, the path plot of p′ (MPa) or e (dimensionless) against q (MPa). Confirm the experimental paths. At least one path needs two nodes. Save B.plotpicker.
2. Reimport the same full image for A. Choose εₐ (%) against q (MPa). Check each leader and its initial pressure or void ratio. Confirm the observations and save A.plotpicker.
3. Open A and press **Ctrl+Shift+E**. Select B and a new workbook. B is read-only. On **按 q 配读**, inspect εₐ, q and p′ or e, the condition, A node and neighboring B nodes.

Keep loading, unloading and reloading in travel order. Sorting all rows by q can merge distinct branches. At a peak or valley compare the strict equal-q result to any stage-based estimate. Keep its basis and the actual q on B.

<a name="cu-density"></a>

## 27. Separate same-color CU curves

For paired Toyoura sand CU plots, prepare A and B as above. Check arrow tips and trace the rising, descending and reloading arms separately. In **CU自适应取样**, the default limit is 49 original nodes per condition. Review high-risk rows first. Compare the strict q match with the constrained peak or valley reading. Use --cu-points to change the count or --cu-uniform for equal arc length in scan or paired export.

<a name="cu-active"></a>

## 28. Record decisions and missing returns

Open **主动复核.html** from a scan result. Compare both complete paths beyond the crossing. Record the supported choice in --cu-answers and keep confirmed decisions in --cu-library. Validate transferred choices on each new image. Where the return path is missing, compare hypotheses and the constant-pressure reference separately. Keep p′ blank in the main table if the evidence does not resolve it.

<a name="cu-feedback"></a>

## 29. Review alternative paths and extrema

Open **候选复核.html** in the image's scan folder and move between candidates with the arrow keys. Compare both arms near a turn before fixing an anchor. Use **折返复核.html** with --cu-route to select a turning path and **峰谷复核.html** with --cu-pins to provide anchors. Rerun into a fresh directory. Compare old and new overlays, including adjacent branches, because one decision can change a longer section.

<a name="export"></a>

## 30. Choose Excel, TXT or DAT

Finish calibration, make sure at least one point exists, apply or cancel previews and confirm the draft. Save the project. Export includes hidden and locked series that have data. Applied sampling controls the output of prediction lines.

**Excel** — Press Ctrl+E and save an XLSX. The system opens it in the default spreadsheet app. Workbook creation works even without Excel. The batch and CLI workflows leave the files on disk without opening them.

| Sheet | What to check |
| --- | --- |
| 图表与标定 | Frame, direction, units, calibration pixels and editable XY chart |
| 读数 1, 读数 2, … | One sheet per panel. Each series has X/Y columns, with a blank column separating conditions. Start at row 3. |
| 重绘数据 | The chart uses formulas linked to the readings. Keep the formulas intact and edit data in the corresponding 读数 sheet. |
| 重绘图表 / 导入原图 | Compare chart and source. Check the full image for private information before sharing. |
| 试验与预测对比 / 复核记录 | Differences, reasons for blanks, source nodes, corrections and review flags |

**TXT** — Choose **文件 → 导出 TXT** for tab-separated UTF-8 with a BOM and column headings. Import condition and series names as text to preserve leading zeros. A leading apostrophe protects formula-like names.

**DAT** — Choose **文件 → 导出 DAT** for UTF-8 without a BOM. Skip lines starting with #. Each data row has two tab-separated numbers, X and Y. Blank lines separate segments. Percent values follow the printed scale, so 12% appears as 12.

**设置 → Excel 导出列** saves four independent choices for future exports. Select **u (px)** for source pixels to the right, **v (px)** for pixels downward, **取数方法** for the reading method and **复核提示** for review notes. All four are initially off. With the original C14 chart and default settings, compare A/B for condition 800 observations with C/D for its prediction. E is the spacer. The next condition starts at F. For common-X or common-Y comparisons, use **试验与预测对比**. Different series can have different sampling positions.

<a name="batch"></a>

## 31. Run a reproducible batch

Open PowerShell in the folder containing plotpicker.cmd. Run this example with the bundled image. Each run creates a fresh output name.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Expect an XLSX, an editable draft and a JSON list. The 0.3.0 test on this image yielded 1,629 candidate points across three reading sheets. This batch processes the entire source image, including other panels.

* **whole** checks each image and groups its reading pages into a draft. Review 整图清单.csv for incomplete items.
* **scan** creates index.json and numbered subfolders with overlay.svg and draft.json. This JSON is for analysis and replay. Use .plotdraft to resume in the workbench.
* **export** reads a saved project. For example, after saving your project as practice.plotpicker, run the command below.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

Use a new destination for each attempt. Directory scanning covers the first level. A replay uses one unchanged image and a picks file up to 256 KiB. If the fingerprint differs, check for cropping or recompression.

<a name="keys"></a>

## 32. Shortcuts and activation

| Keys | Action |
| --- | --- |
| Alt+F / Alt+E / Alt+V / Alt+H | File / Edit / View / Help |
| Ctrl+I / Ctrl+O / Ctrl+S | Import an image / open a project / save |
| Ctrl+Z / Ctrl+Y / Esc | Undo / redo / cancel an edit or preview |
| Ctrl+Shift+A / Ctrl+Shift+R | Check all panels / review a whole segment |
| Ctrl+E / Ctrl+Shift+E | Export all panels with data / export a selected pair |
| F1, then Ctrl+F or Ctrl+P | Search or print the local manual |

The title bar shows the remaining days of the 30-day trial or the activation status. In **帮助 → 注册与授权**, copy the machine code, follow the dialog instructions and use **验证激活码**. After expiry, viewing and saving remain available. Picking, draft creation and confirmation, export and CLI processing require a valid license. Keep activation details private.

<a name="updates"></a>

## 33. Install and update on Windows x64

Use the [installation guide](../README.md#install). In the GitHub release's Assets, choose the standalone EXE or extract the full ZIP first. Verify the SHA-256 listed for the exact file. The automatic source archives contain public documentation only.

The installed app checks for updates about four seconds after startup. Use **帮助 → 关于 PlotPicker** and choose 检查更新 to check manually. Confirm the offered version and size before downloading. Save your work. The client verifies the signed manifest and installer hash, then asks separately whether to install. Decline to keep working or confirm to exit and open Setup. Keep the original installation directory and check the version after restart. Version 0.3.0 selects the desktop shortcut by default.

<a name="faq"></a>

## 34. Troubleshooting before delivery

* **A click adds nothing.** Return to the data tab. Confirm calibration, show the overlay, unlock the current series and switch from selection to point picking.
* **Ordinary export is grey.** Apply edits, close previews, check for at least one point and confirm the draft. Wait for active recognition to finish.
* **The workbook was saved but did not open.** Follow the displayed path. Use Open With to select Excel or WPS for .xlsx. Close any workbook occupying the destination or choose a new name.
* **The counts differ.** Check the panel, axis side, applied sampling and segment boundaries. Verify the first point, last point and extrema of each series against the original before sharing. Keep the project with your exported data.
