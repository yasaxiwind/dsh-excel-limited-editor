# dsh-excel-limited-editor

A cell-value editor for `.xlsx` workbooks in the DeepSeek Harness right Sidebar.
It edits existing cells without rebuilding the workbook, and can send one or
more selected blocks to `dsh-data-console` for analysis.

[中文说明](#中文)

## English

### What it is

This plugin opens an `.xlsx` in the right Sidebar, shows a grid, and lets you
change cell values. It is intended for correcting values in a workbook produced
elsewhere, not for authoring a spreadsheet.

It starts in **Restricted** mode. An optional **Unlimited** mode also allows
editing ordinary formula cells, dates, booleans, errors and rich text. Neither
mode adds or removes rows, columns or sheets, changes styles, or changes merged
ranges.

### Features

- Sheet tabs, cell grid, formula bar, keyboard navigation and a save diff.
- Existing text and number cells are editable in Restricted mode.
- Unlimited mode also accepts:
  - ordinary formulas such as `=B3*C3*2`;
  - dates in `YYYY-MM-DD` or `YYYY-MM-DD HH:MM:SS`;
  - booleans as `TRUE`/`FALSE` or `1`/`0`;
  - Excel errors such as `#DIV/0!`;
  - rich text, flattened to plain text.
- Formula cells show the cached result when the file has one. When a formula has
  no cached result, the grid computes common arithmetic, same-sheet/cross-sheet
  references, `SUM`, `AVERAGE`, `MIN`, `MAX`, `ROUND`, `IF`, `COUNTA` and
  `DATE`. Selecting a formula cell shows the formula in the formula bar;
  unsupported functions fall back to showing the formula text.
- Saves are version-guarded and atomic. A normal save rewrites only the
  worksheet XML of the changed sheet; shared strings, styles, merges, charts and
  other package parts are preserved. A formula edit also sets
  `fullCalcOnLoad` in `xl/workbook.xml` so Excel recalculates on open.
- Save As writes the current edits to a new `.xlsx` and leaves the original
  unchanged. It uses the Windows native save dialog when available, otherwise
  an inline path field.
- Non-contiguous selection: drag a range, then hold **Ctrl** (or **Cmd**) while
  dragging another range or clicking a row/column header. Each block is a chip
  that can be activated or removed. Each block has its own first-row header
  switch. In separate mode every block becomes its own Data Console dataset; in
  append mode the blocks are concatenated in selection order after the column
  check, including unsaved edits and computed formula values.
- Selection source metadata records the exact A1 range and header flag, so Data
  Console can refresh a selection or worktable from the workbook later.
- When `dsh-data-console` is installed, a saved workbook can also be opened
  there with one click. The handoff is local and authenticated.
- Formula warning banner: Data Console reads cached formula results, so
  recalculate and save in Excel after changing an input cell.

### Install

Package (0.5.0 is prepared in this checkout and not yet published; use the
local folder/tarball until it is on npm):

```sh
dsh plugin --profile <profile> add dsh-excel-limited-editor@0.5.0
```

From this folder:

```sh
dsh plugin --profile <profile> add ./dsh-excel-limited-editor
```

Restart or reload the plugin bundle after changing the Host half. A client-only
change needs a window refresh.

### Use

1. Open an `.xlsx` from the conversation file tree. If another preview is
   active, choose **XLSX 受限编辑** in the preview selector.
2. Click a cell to select it; double-click or press **Enter** to edit. **Esc**
   cancels and **Enter** commits. The formula bar edits the selected cell.
3. Click **保存** or press **Ctrl+S**. The diff lists the saved cells.
4. Use **受限 / Restricted** for the default mode; switch to **无限制 /
   Unlimited** when formulas, dates, booleans, errors or rich text need editing.
5. To send a selection, drag one range, then hold **Ctrl**/**Cmd** and drag
   additional ranges or click row/column headers. Click **发送选区到数据台**;
   each block has its own first-row header switch. Choose separate or append
   mode. Sending copies values and does not modify the workbook.
6. To open the saved workbook in Data Console, click **在数据台打开**. If the
   plugin is not installed, the panel reports that instead of failing silently.

### Requirements

- DSH `>= 0.2.2-rc.5` with the Web GUI.
- Python 3.9+ available as `python`/`python3`, or set
  `DSH_EXCEL_EDITOR_PYTHON`. The sidecar uses only the Python standard library.
- Optional: `dsh-data-console` for the analysis handoff.

### Limits

- `.xlsx` only; `.xls`, `.xlsm`, encrypted and macro workbooks are not
  supported.
- Only cells that already exist can be edited; empty cells are read-only.
- The grid shows up to 400 rows × 50 columns (16,000 cells).
- Merged ranges: only the top-left cell is editable.
- Shared/array formulas and protected worksheets are read-only in both modes.
- Rich text becomes plain text in Unlimited mode.
- Formula display is a small evaluator, not an Excel calculation engine.
  Functions without a cached result and without evaluator support show their
  formula text.
- Data Console append requires identical column names and order; mismatches are
  reported. Use the Data Console worktable manager to map columns when the
  names differ.
- Refreshing a selection in Data Console needs the A1 range/header metadata
  written by 0.5.0; selections sent by older versions can be re-sent.
- Save As writes a copy; the editor stays on the original workbook.

### Privacy

The plugin reads and writes local files. It makes no network calls and does not
upload workbook data. The optional Data Console handoff uses local authenticated
routes.

### Tests

```sh
python -m pytest tests -p no:cacheprovider
node --test tests/host/*.test.mjs
node scripts/verify-package.mjs
```

The Python tests create workbooks with openpyxl/XlsxWriter and verify that a
save changes only the intended cell values and worksheet part.

### License

MIT

## 中文

### 这是什么

在 DeepSeek Harness 右侧边栏打开 `.xlsx`，显示表格并修改单元格的值。适合修正别人发来的报表中的几个值，不是用来从零制作表格的 Excel 替代品。

默认是**受限**模式；可切换到**无限制**模式，额外允许编辑普通公式、日期、布尔值、错误值和富文本。两种模式都不会增删行列/工作表、改样式或改合并区域。

### 功能

- 工作表标签、单元格网格、公式栏、键盘导航和保存 diff。
- 受限模式可编辑已存在的文本/数字单元格。
- 无限制模式额外支持：
  - 普通公式，例如 `=B3*C3*2`；
  - 日期 `YYYY-MM-DD` 或 `YYYY-MM-DD HH:MM:SS`；
  - 布尔值 `TRUE`/`FALSE` 或 `1`/`0`；
  - Excel 错误值，例如 `#DIV/0!`；
  - 富文本（会压平成纯文本）。
- 公式单元格有缓存值时显示缓存结果；没有缓存值时，显示层会计算常见四则运算、同表/跨表引用、`SUM`、`AVERAGE`、`MIN`、`MAX`、`ROUND`、`IF`、`COUNTA`、`DATE`。选中公式单元格时公式栏显示公式原文；不支持的函数回退显示公式文本。
- 保存带内容哈希版本守卫和原子写回。普通保存只重写目标 worksheet XML，共享字符串、样式、合并、图表等其他部件保持不变；编辑公式时还会在 `xl/workbook.xml` 设置 `fullCalcOnLoad`，让 Excel 打开时重算。
- 另存为会把当前修改写到新的 `.xlsx`，原文件不变。Windows 上使用原生保存对话框，不可用时使用路径输入。
- 支持不连续多段选择：先拖选一段，再按住 **Ctrl**（或 **Cmd**）拖选其他区域或点击行/列头。每个区域显示为可切换/移除的块，每块可独立决定是否使用首行作为列名。独立数据集模式下每块成为独立数据集；追加模式下按选区顺序在列检查后纵向拼接，包含未保存修改和公式显示值。
- 选区来源元数据会记录精确的 A1 范围和表头标记，数据台之后可以从工作簿刷新选区或工作集。
- 安装 `dsh-data-console` 后，已保存的工作簿可以一键在数据台打开；交接走本机认证路由。
- 工作簿含公式时显示重算提示：数据台读取缓存值，修改输入后请先在 Excel 重算并保存。

### 安装

包（0.5.0 已在本目录准备，尚未发布；发布前请用本地目录或 tarball 安装）：

```sh
dsh plugin --profile <profile> add dsh-excel-limited-editor@0.5.0
```

从本地目录安装：

```sh
dsh plugin --profile <profile> add ./dsh-excel-limited-editor
```

修改 Host 侧后需要重启或重载插件；只改客户端后刷新页面即可。

### 使用

1. 在对话文件树中打开 `.xlsx`；如果已有其他预览，在预览选择器中选择 **XLSX 受限编辑**。
2. 单击单元格选中；双击或按 **Enter** 编辑；**Esc** 取消，**Enter** 提交。公式栏也可以编辑当前单元格。
3. 点击 **保存** 或按 **Ctrl+S**；diff 会列出保存的单元格。
4. 默认使用 **受限**；需要编辑公式、日期、布尔值、错误值或富文本时切换到 **无限制**。
5. 拖选一段区域，再按住 **Ctrl**/**Cmd** 拖选其他区域或点击行/列头；然后点击 **发送选区到数据台**。每块可独立选择是否使用首行作为列名，并选择独立数据集或追加模式。发送只复制，不修改原工作簿。
6. 保存后点击 **在数据台打开**；如果未安装数据台插件，会明确提示，而不是静默失败。

### 环境要求

- DSH `>= 0.2.2-rc.5`，使用 Web GUI。
- Python 3.9+（`python`/`python3`，或设置 `DSH_EXCEL_EDITOR_PYTHON`）。sidecar 只使用 Python 标准库。
- 可选：`dsh-data-console`，用于数据分析交接。

### 限制

- 仅支持 `.xlsx`；`.xls`、`.xlsm`、加密文件和宏工作簿不支持。
- 只能编辑已存在的单元格；空单元格只读。
- 网格最多显示 400 行 × 50 列（16,000 个单元格）。
- 合并区域只有左上角单元格可编辑。
- 共享/数组公式和保护工作表在两种模式下都只读。
- 无限制模式下富文本会压平成纯文本。
- 公式显示是小范围求值器，不是完整 Excel 计算引擎；没有缓存且求值器不支持的函数会显示公式文本。
- 数据台追加要求列名和顺序完全一致；不一致会明确报错。列名不同时可在数据台的工作集管理里做列映射。
- 数据台刷新选区需要 0.5.0 写入的 A1 范围/表头元数据；旧版本发送的选区可重新发送一次。
- 另存为只写副本，编辑器仍停留在原工作簿。

### 隐私

插件只读写本机文件，不发起网络请求，也不上传工作簿数据。可选的数据台交接使用本机认证路由。

### 测试

```sh
python -m pytest tests -p no:cacheprovider
node --test tests/host/*.test.mjs
node scripts/verify-package.mjs
```

Python 测试使用 openpyxl/XlsxWriter 生成工作簿，验证保存只改变目标单元格和目标 worksheet 部件。

### 许可证

MIT
