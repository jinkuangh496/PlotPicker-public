# PlotPicker 0.2.0 user guide

[Home](../README.md) · [简体中文](guide-zh-CN.md) · [日本語](guide-ja.md)

This guide covers the 32 main topics in the Windows x64 help. Chinese labels match the buttons and worksheet tabs you will see. Start with [one point on 05a](#first) or [one-click Excel export](#guide). Press F1 for the illustrated Chinese help and interactive practice charts. Some specialist examples require your own source papers or test figures.

## Contents

1. [Start with a question](#intro)
2. [One-click recognition and Excel](#guide)
3. [Extract figures from documents](#document-batch)
4. [Save, resume and share](#library)
5. [Choose a model and control sharing](#assistant)
6. [Connect WorkBuddy, Codex or PowerShell](#automation)
7. [Review all panels and both Y axes](#whole)
8. [Dates, stress scales and obscured symbols](#readings)
9. [First measurement with 05a](#first)
10. [Follow a branch or stop at a gap](#journey)
11. [Inspect optional visual assistance](#vision)
12. [Quick extraction and PDF pages](#literature)
13. [Open images and switch projects](#files)
14. [Check automatic calibration](#axes)
15. [Five calibration checks](#scales)
16. [Inner axes and multiple frames](#special)
17. [Match the legend to series](#legend)
18. [Place, move and split points](#pick)
19. [Recognize C14 and confirm a draft](#auto)
20. [Fix crossings and broken lines](#repair)
21. [Resample prediction lines](#sample)
22. [Compare observations with predictions](#compare)
23. [Read two panels together](#multi)
24. [Match two charts at equal q](#pair)
25. [Separate same-color CU curves](#cu-density)
26. [Record decisions and missing returns](#cu-active)
27. [Review alternative paths and extrema](#cu-feedback)
28. [Choose Excel, TXT or DAT](#export)
29. [Run a reproducible batch](#batch)
30. [Shortcuts and activation](#keys)
31. [Install and update on Windows x64](#updates)
32. [Troubleshooting before delivery](#faq)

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
3. Wait for the button to become available again. The default spreadsheet app opens the workbook. Check **识图摘要** for missing panels, warnings, points outside the frame and reasons for failure. The **读数** sheets carry X, Y, source pixels u and v, series, roles and flags. Zero points means no empty workbook.
4. Look next to the image or the project. Pasted images and explicitly loaded examples go to **Documents\PlotPicker** in your user folder. The name comes from the caption or the image name followed by “-自动取数.xlsx”. A number prevents collisions.

Try the original **C14** example. You should get one page and eight series. Our test produced 339 points and 42 review flags. Different crops can change those counts. For corrected values, confirm your draft and use **Ctrl+E**. The blue hint at lower left shows what is blocking a grey control.

<a name="document-batch"></a>

## 3. Extract figures from documents

In **智能助手 → 批量取图**, Ctrl-click multiple reports or images and choose a writable output directory. This local operation works without a model account. When a library is connected, answer Yes to add each successful project or No to write files only. **停止取图** stops subsequent work. Completed results remain.

For a test, insert C14 into a blank DOCX and type “图 1 围压试验曲线” in the paragraph below. Run extraction and find that caption in **批量取图清单.json**. Check the source, page and figure number. A successful figure produces an XLSX plus a matching **.plotdraft**. Reopen the draft with Ctrl+O to verify units and points. PDFs can contain embedded bitmaps and vector charts. Old binary DOC or WPS files may require a local converter. If extraction misses a figure, save as DOCX or PDF, or import a high-resolution crop with its axes and legend.

<a name="library"></a>

## 4. Save, resume and share

| What you need | Action | File |
| --- | --- | --- |
| Editable confirmed work | **Ctrl+S** or Save As **Ctrl+Shift+S** | .plotpicker |
| Review in progress | **复核 → 存待核** | .plotdraft |
| Several named projects | **文件 → 工程库 → 新建库** | .plotlibrary |

Add a name and a note, then add the current work. Search by note, title or original filename. Double-click a row to resume. To replace an entry, select it and confirm **更新内容**. Saving a separate file does not refresh the entry. **另存文件** makes a portable copy. **另存库** snapshots the whole library to a new file while keeping the original connected. Disconnect before moving a library. The SQLite library is unencrypted. Protect it like the original images. Deleting a record cannot be undone.

<a name="assistant"></a>

## 5. Choose a model and control sharing

Open **智能助手 → 模型设置**. Choose a provider, confirm the endpoint and model ID, enter your own key, and click **保存并返回**. Saving does not call the provider. Restart and check for a masked key and “已恢复本机加密设置”. Each provider's profile is protected with Windows DPAPI under the current user. You may need to enter a previously unsaved key once.

DeepSeek defaults to 1,048,576 tokens. Enter a smaller integer such as 32768 if required by your model. **最大** restores the default. The budget includes replies. Add units or conventions as background. Use **Ctrl+Enter** to ask for the point count first. Check proposed actions before **确认执行**. **停止** stops future actions and leaves completed changes in place. Send **/清空** to clear the conversation.

A request can send recent messages, workbench state, available controls and operation results to the selected provider. Check what you share. Use a trusted local endpoint for sensitive material. Never paste keys into prompts, project files or shared configurations.

<a name="automation"></a>

## 6. Connect WorkBuddy, Codex or PowerShell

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

## 7. Review all panels and both Y axes

On a freshly imported or pasted image press **Ctrl+Shift+A**. The whole-image check finds frames, axes, legend entries and marks. In **待确认**, switch pages and verify both the side and unit of each Y axis. A chart with three physical panels can have five reading pages when two panels have right axes. In the date-axis example, panel 2 measures joint movement in mm on the left and daily air temperature in °C on the right.

Before confirmation, Ctrl+S saves the group as a draft. Correct obvious mistakes and inspect panels with no readings. Confirm all pages only when ready and save again as a project.

<a name="readings"></a>

## 8. Dates, stress scales and obscured symbols

Open **Ctrl+Shift+J** after the whole-image check. In a date plot, use **日期分列** for individual observations, **日期归并** for one representative observation per series and rounded day, and **曲线节点** for line vertices. Compare minimum and maximum before using a daily value. Empty candidate dates indicate uncertainty. Keep separate axes separate.

For a missing radial scale, verify the companion chart, units and test conditions or enter a known nonzero radius. Without evidence, retain pixels. With overlapping symbols, distinguish a reconstruction from a visible edge from an estimate based on neighboring directions. Retain the reference interval.

<a name="first"></a>

## 9. First measurement with 05a

1. Save any open work. Select **05a 应力应变** and click **载入示例**. Use **框选** on the top-left panel. Drag from the top of the left axis to the right end of the bottom axis, staying on the black frame. Exclude numbers and labels.
2. Under **标定** leave the pixel boxes alone. Use linear X, εₐ (%) from 0 at the left to 12 at the right. Use linear Y, q (kPa) from 0 at the bottom to 150 at the top.
3. Press **手动取点**. Hover at the center. The status bar should show about (6, 75). If Y runs backward, inspect Y1 and Y2.
4. Select **VC 试验** under **当前系列**. Zoom in and click the center of the hollow red circle just right of X=6. The **数据** row should read about **6.2%, 135 kPa**. A value near 132 suggests you clicked the solid prediction line. Undo with Ctrl+Z and retry.
5. Press Ctrl+S to save your work and Ctrl+E to export. In **试验数据** check **E5 ≈ 6.2** and **F5 ≈ 135**. A pixel or two of difference is normal. Try the blue squares under HC 试验 next.

<a name="journey"></a>

## 10. Follow a branch or stop at a gap

Press **Ctrl+Shift+R** and select a row, then **看全段**. Follow the trace into and out of a junction. Click a visibly separated stroke to choose a route. An orange preview changes the data only after **应用预览**. If two lines merge, preserve the shared part or leave a gap when the exit is unclear. **Ctrl+Shift+U** opens a quicker review of unloading branches and starts hidden by an axis.

<a name="vision"></a>

## 11. Inspect optional visual assistance

Confirm calibration and press **Ctrl+Shift+I**. Preview the image tiles before deciding what to share. Check captions, units, marker and line roles, leader arrows and unknown branches individually. Accept, reject or defer each suggestion. After **转入图例** review the legend again and confirm. If you need local inference, start your compatible local vision service first.

<a name="literature"></a>

## 12. Quick extraction and PDF pages

Press **Ctrl+Q** for an open image or **Ctrl+Shift+V** to paste and start quick extraction. Pick the target stroke and inspect segment boundaries before using interpolated values. For a paper, press **Ctrl+B**, choose the PDF and output folder, enter page numbers and select panel frames. Associate a source table only if the series and units match. Rerun just the affected item. Preserve the distinction between measured symbols, sampled trends and interpolation.

<a name="files"></a>

## 13. Open images and switch projects

Use Ctrl+I for files and Ctrl+V for the clipboard. Include the labels, ticks and legend in a screenshot. Transparent pixels appear white and multi-frame images use the first frame. Text fields take precedence for paste. Changing the sample dropdown alone does not switch the image. Click **载入示例**.

Ctrl+O reopens a project with its image and applied calibration even after the source moves. Ctrl+W clears the workbench, while Alt+F4 exits the program. At a save prompt, Cancel keeps you in the current project. Pending inputs or drafts may need a separate decision.

<a name="axes"></a>

## 14. Check automatic calibration

Click **自动读轴** and choose a panel under **选择子图**. Inspect all four edges, units, minus signs, decimal points and scale types. In **核对刻度**, a blue box identifies the current tick, ! marks an excluded tick and * an edited one. A large leave-one-out pixel error means the other ticks predict a different location.

Enter the right value and press Enter or **重算**. Clear a caption mistaken for a tick. Then adjust the anchors. For manual calibration, frame the data area and use two known, well-separated ticks per axis. Hover over an unused intersection to test both axes.

<a name="scales"></a>

## 15. Five calibration checks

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

## 16. Inner axes and multiple frames

Switch between **全图** to locate the frame and **子图** to inspect it. If axes cross inside the data area, imagine the outer rectangle and use clearly labeled ticks for the anchors. Keep negative signs on depth axes. A top horizontal axis can run in either direction. When an endpoint is unlabeled, choose an interior reference instead of guessing its value. Save a multi-panel project before beginning a single-image draft.

<a name="legend"></a>

## 17. Match the legend to series

Choose **确认并看图例**. Select a row, locate the matching symbol or leader on the image and verify its color, role and condition. Save each change with **修改本条**. Remove false entries with **排除本条** and keep at least one. Use different names for VC 试验 and VC 预测, with VC as their shared condition. Assign the first to observations and the second to prediction.

Select **确认配对并采用系列**. If points already exist, edit individual entries in **系列管理**. Use **沿用系列** for a prepared example or when the current series are already correct.

<a name="pick"></a>

## 18. Place, move and split points

Show the overlay and unlock the active series. **取点** adds points and **选择** selects existing ones. Zoom with the wheel. Drag with the right or middle button to pan. Pick marker centers and follow a line in traversal order, adding detail at corners. After automatic insertion check the order in **数据**.

With the canvas focused, arrow keys move a point by one source pixel and Shift+arrow by 0.1 pixel. Enter precise X and Y under **应用坐标**. To break the line select the first point of the next segment and click **分段**. **合并** reconnects it. Keep loops in traversal order.

<a name="auto"></a>

## 19. Recognize C14 and confirm a draft

Load C14 and run **自动读轴**. Verify X=0–20% and Y=0–14000 kPa. Keep the example's series with **沿用系列**. In **自动识别** check all eight styles for the four conditions. Choose all visible unlocked series or just the current one. A normal batch accepts up to 12 series.

If a legend swatch turns into a data point, draw **框选排除区** tightly around the swatch. Start recognition. When **待确认** appears, use **下一疑点** to inspect orange flags. Correct the trace, check peaks and endpoints even when unflagged, then choose **确认结果**. Review any replacement warning before proceeding.

<a name="repair"></a>

## 20. Fix crossings and broken lines

In **复核**, move through groups and inspect individual points. **标为已核** records a review and preserves the original warning. It does not move the point. Drag isolated errors in **数据**.

For a wrong stretch, select a visible unlocked line. Use **局部重追** between two correct original nodes of the same continuous segment. Shift-click up to 32 guiding locations before choosing the end. For swapped tails, choose another editable curve of the same role, click **交叉换线** at the actual crossing and inspect both highlighted tails before applying.

<a name="sample"></a>

## 21. Resample prediction lines

Open **取样** after confirming the line. Choose a visible unlocked prediction with at least two nodes. Specify a count or spacing. Along X from 0 to 20, a single monotonic segment with 101 points gives a step of 0.2. On a percentage axis this means 0.2 percentage points. For a near-vertical curve use Y. For loops or very different units choose arc length in source pixels.

Preview the new positions. If deviation exceeds one pixel, increase the count or reduce spacing. This measures fidelity to the traced line only. Segments retain their endpoints and no values are interpolated across gaps. Click **应用取样** to apply or **恢复原始节点** to revert. Experimental observations remain unchanged.

<a name="compare"></a>

## 22. Compare observations with predictions

Use the same condition for both roles. In **对比**, hold X fixed to compare Y or hold Y fixed to compare X. Locate an observation and inspect the predicted intersection. Differences always mean **prediction minus observation**. Calculations use original nodes regardless of the output sampling density.

For a loop, inspect each purple candidate in traversal order. Choose **采用此支** for the correct branch. The choice applies to one row and direction only. **清除指定** restores automatic selection. Leave out-of-range values, gaps and unresolved intersections blank. Recheck after changing calibration or geometry.

<a name="multi"></a>

## 23. Read two panels together

Create panels from frames or combine individual projects under **子图**. Try 05a and 05b with a shared X axis. In **配读**, match conditions, confirm units and select A and B. Select a source node on A and inspect its match on B. Check missing segments and other intersections near turns. Save the entire group. Ctrl+Shift+E exports the selected pair. Use the offline review page to move point by point and inspect uncertain locations.

<a name="pair"></a>

## 24. Match two charts at equal q

This specialized workflow requires two confirmed linear-axis projects from **identical source pixels**, even if filenames differ. It expects q in MPa. The ordinary 05a exercise uses kPa.

1. From the full image prepare B, the path plot of p′ (MPa) or e (dimensionless) against q (MPa). Confirm the experimental paths. At least one path needs two nodes. Save B.plotpicker.
2. Reimport the same full image for A. Choose εₐ (%) against q (MPa). Check each leader and its initial pressure or void ratio. Confirm the observations and save A.plotpicker.
3. Open A and press **Ctrl+Shift+E**. Select B and a new workbook. B is read-only. On **按 q 配读**, inspect εₐ, q and p′ or e, the condition, A node and neighboring B nodes.

Keep loading, unloading and reloading in travel order. Sorting all rows by q can merge distinct branches. At a peak or valley compare the strict equal-q result to any stage-based estimate. Keep its basis and the actual q on B.

<a name="cu-density"></a>

## 25. Separate same-color CU curves

For paired Toyoura sand CU plots, prepare A and B as above. Check arrow tips and trace the rising, descending and reloading arms separately. In **CU自适应取样**, the default limit is 49 original nodes per condition. Review high-risk rows first. Compare the strict q match with the constrained peak or valley reading. Use --cu-points to change the count or --cu-uniform for equal arc length in scan or paired export.

<a name="cu-active"></a>

## 26. Record decisions and missing returns

Open **主动复核.html** from a scan result. Compare both complete paths beyond the crossing. Record the supported choice in --cu-answers and keep confirmed decisions in --cu-library. Validate transferred choices on each new image. Where the return path is missing, compare hypotheses and the constant-pressure reference separately. Keep p′ blank in the main table if the evidence does not resolve it.

<a name="cu-feedback"></a>

## 27. Review alternative paths and extrema

Open **候选复核.html** in the image's scan folder and move between candidates with the arrow keys. Compare both arms near a turn before fixing an anchor. Use **折返复核.html** with --cu-route to select a turning path and **峰谷复核.html** with --cu-pins to provide anchors. Rerun into a fresh directory. Compare old and new overlays, including adjacent branches, because one decision can change a longer section.

<a name="export"></a>

## 28. Choose Excel, TXT or DAT

Finish calibration, make sure at least one point exists, apply or cancel previews and confirm the draft. Save the project. Export includes hidden and locked series that have data. Applied sampling controls the output of prediction lines.

**Excel** — Press Ctrl+E and save an XLSX. The system opens it in the default spreadsheet app. Workbook creation works even without Excel. The batch and CLI workflows leave the files on disk without opening them.

| Sheet | What to check |
| --- | --- |
| 图表与标定 | Frame, direction, units, calibration pixels and editable XY chart |
| 试验数据 / 预测数据 | Headers in row 4, values from row 5. A–D give condition, series, segment and order. E/F give X/Y. G/H give source pixels u/v. |
| 重绘数据 | Separate X/Y columns for each series with blank rows between segments. Editing here changes the workbook chart only. |
| 试验与预测对比 / 复核记录 | Differences, reasons for blanks, source nodes, corrections and review flags |

**TXT** — Choose **文件 → 导出 TXT** for tab-separated UTF-8 with a BOM and column headings. Import condition and series names as text to preserve leading zeros. A leading apostrophe protects formula-like names.

**DAT** — Choose **文件 → 导出 DAT** for UTF-8 without a BOM. Skip lines starting with #. Each data row has two tab-separated numbers, X and Y. Blank lines separate segments. Percent values follow the printed scale, so 12% appears as 12.

<a name="batch"></a>

## 29. Run a reproducible batch

Open PowerShell in the folder containing plotpicker.cmd. Run this example with the bundled image. Each run creates a fresh output name.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Expect an XLSX, an editable draft and a JSON list. The 0.2.0 test on this image yielded 1,629 candidate points across three reading sheets. This batch processes the entire source image, including other panels.

* **whole** checks each image and groups its reading pages into a draft. Review 整图清单.csv for incomplete items.
* **scan** creates index.json and numbered subfolders with overlay.svg and draft.json. This JSON is for analysis and replay. Use .plotdraft to resume in the workbench.
* **export** reads a saved project. For example, after saving your project as practice.plotpicker, run the command below.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

Use a new destination for each attempt. Directory scanning covers the first level. A replay uses one unchanged image and a picks file up to 256 KiB. If the fingerprint differs, check for cropping or recompression.

<a name="keys"></a>

## 30. Shortcuts and activation

| Keys | Action |
| --- | --- |
| Alt+F / Alt+E / Alt+V / Alt+H | File / Edit / View / Help |
| Ctrl+I / Ctrl+O / Ctrl+S | Import an image / open a project / save |
| Ctrl+Z / Ctrl+Y / Esc | Undo / redo / cancel an edit or preview |
| Ctrl+Shift+A / Ctrl+Shift+R | Check all panels / review a whole segment |
| Ctrl+E / Ctrl+Shift+E | Export the current chart / export a pair |
| F1, then Ctrl+F or Ctrl+P | Search or print the local Chinese manual |

The title bar shows the remaining days of the 30-day trial or the activation status. In **帮助 → 注册与授权**, copy the machine code, follow the dialog instructions and use **验证激活码**. After expiry, viewing and saving remain available. Picking, draft creation and confirmation, export and CLI processing require a valid license. Keep activation details private.

<a name="updates"></a>

## 31. Install and update on Windows x64

Use the [installation guide](../README.md#install). In the GitHub release's Assets, choose the standalone EXE or extract the full ZIP first. Verify the SHA-256 listed for the exact file. The automatic source archives contain public documentation only.

The installed app checks for updates about four seconds after startup. Use **帮助 → 关于 PlotPicker** and choose Yes to check manually. Confirm the offered version and size before downloading. Save your work. The client verifies the signed manifest and installer hash, then asks separately whether to install. Decline to keep working or confirm to exit and open Setup. Keep the original installation directory and check the version after restart. Version 0.2.0 selects the desktop shortcut by default.

<a name="faq"></a>

## 32. Troubleshooting before delivery

* **A click adds nothing.** Return to the data tab. Confirm calibration, show the overlay, unlock the current series and switch from selection to point picking.
* **Ordinary export is grey.** Apply edits, close previews, check for at least one point and confirm the draft. Wait for active recognition to finish.
* **The workbook was saved but did not open.** Follow the displayed path. Use Open With to select Excel or WPS for .xlsx. Close any workbook occupying the destination or choose a new name.
* **The counts differ.** Check the panel, axis side, applied sampling and segment boundaries. Verify the first point, last point and extrema of each series against the original before sharing. Keep the project with your exported data.
