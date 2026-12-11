# dsh-excel-limited-editor

A restricted `.xlsx` cell editor for the DeepSeek Harness right Sidebar. It
changes **existing text and number cells only**: worksheets, formulas, styles,
merged ranges, charts, pivot tables and every other package part stay as they
were. Saves are version-guarded and atomic, and the saved workbook can be handed
to [dsh-data-console](https://github.com/yasaxiwind/dsh-data-console) with one
click for profiling, SQL, charts and export.

This is not an Excel replacement. It is the spreadsheet counterpart of
`dsh-docx-limited-editor`: a small, safe editor for fixing values in a workbook
someone else produced.

## What it does

- Opens `.xlsx` in the right Sidebar and renders a sheet grid with tabs, column
  headers, row numbers, merges, fills, bold/italic, colours and alignment.
- Edits existing text and number cells; shows the before/after diff after save.
- Keeps the workbook structure intact:
  - no rows/columns/sheets added or removed;
  - formulas, rich text, dates, booleans, errors and merged non-anchor cells are
    read-only;
  - styles, column widths, hidden rows/columns, merges, charts and other parts
    are preserved.
- Saves with a content-hash version guard, a same-directory temporary file and
  an atomic replace; a file held open by Excel/WPS reports `file-locked`.
- Keeps unsaved edits per document while the panel switches files, and saves
  with **Ctrl+S**.
- **Save As** writes the current edits to a new `.xlsx` and leaves the original
  unchanged. On Windows it opens the native Explorer dialog; when that is
  unavailable it falls back to an inline path field. The editor keeps the
  original file open and reports the copy path.
- Shows a formula warning banner when the workbook contains formulas: Data
  Console reads cached results, so recalculate and save in Excel after changing
  an input cell.
- Formula cells show Excel's cached value when the file has one. If a formula
  has no cached value, the sidebar computes a display value for common
  arithmetic, same-sheet/cross-sheet references, `SUM`, `AVERAGE`, `MIN`,
  `MAX`, `ROUND`, `IF`, `COUNTA` and `DATE`; selecting the cell shows its
  formula in the formula bar. Unsupported formulas display their formula text
  as a safe fallback.
- **Restricted / Unlimited mode**: the editor starts in Restricted mode, where
  formulas, dates, booleans, errors and rich text are read-only. The
  **无限制 / Unlimited** button unlocks those cells for editing (formula text
  such as `=B3*C3*2`, ISO dates, TRUE/FALSE, Excel errors, plain text for rich
  text). It still does not add/remove rows, columns or sheets, change styles, or
  change merged ranges; shared/array formulas and protected worksheets stay
  read-only. A formula edit removes the stale cached value and sets
  `fullCalcOnLoad` so Excel recalculates the next time it opens the workbook.
- **Send a selection**: drag a continuous range (or click a row/column header)
  and click **发送选区到数据台**. The send panel can use the first row as column
  names, includes unsaved edits, and sends computed formula values. The
  selection becomes a Data Console dataset, or is appended to a worktable when
  the Data Console setting `multiSelectionMode` is `append`. Sending only
  copies: the workbook is never modified.
- **Open in Data Console**: after saving, the workbook is opened through
  `dsh-data-console`'s authenticated `/api/data-console/open` route, and a
  `dsh-data-console:open` window event opens the panel and selects the dataset.
- If the workbook contains formulas, the handoff warns that Data Console reads
  the cached formula results from the last save; recalculate in Excel first when
  a formula depends on the edited values.

## What it does not do

- No structural editing: rows, columns, sheets, merges and styles are not
  changed, in either mode.
- No formula/array/shared-formula editing in Restricted mode; Unlimited mode
  allows ordinary formula cells only (shared/array formulas stay read-only).
- No `.xls`, `.xlsm`, encrypted or macro workbooks (use Excel/WPS or
  `office-xlsx` for those).
- No charts, pivot tables, conditional formatting or data validation editing.
- No network calls and no uploads; the Python sidecar reads and writes the file
  locally.

## Requirements

- DSH `>= 0.2.2-rc.5` with the Web GUI.
- Python 3.9+ on `PATH` or `DSH_EXCEL_EDITOR_PYTHON`. The sidecar uses only the
  Python standard library (`zipfile`, `xml.etree`, `json`); no `openpyxl` or
  `pandas` is required at runtime.
- Optional: `dsh-data-console` for the analysis handoff.

## Install

From the published package (when released):

```sh
dsh plugin --profile <profile> add dsh-excel-limited-editor
```

From this folder (development):

```sh
dsh plugin --profile <profile> add ./dsh-excel-limited-editor
```

Restart or reload the plugin bundle after changing the Host half. A client-only
change needs a window refresh.

## Use

1. Open an `.xlsx` from the conversation's file tree; choose **XLSX 受限编辑**
   in the preview dropdown if another preview is active.
2. Click a cell to select it, double-click or press **Enter** to edit; **Esc**
   cancels, **Enter** commits. The formula bar edits the selected cell.
3. Click **保存** or press **Ctrl+S**. The diff panel lists the saved cells.
4. If the workbook has formulas/dates/booleans/errors/rich text, click
   **无限制 / Unlimited** to unlock those cells; switch back to **受限 /
   Restricted** for the default safe mode.
5. Drag a continuous range (for example `B2:D101`) or click a row/column
   header, then click **发送选区到数据台**. Choose first-row headers and
   separate/append mode in the panel. Sending copies values and leaves the
   workbook unchanged.
6. Click **在数据台打开** to hand the saved file to Data Console. If
   `dsh-data-console` is not installed, the panel says so instead of failing
   silently.

## Limits

- Only cells that already exist in the worksheet can be edited; empty cells are
  read-only. Fill them in Excel first.
- The grid shows up to 400 rows × 50 columns (16,000 cells); larger sheets are
  truncated with a notice.
- Formula cells show the cached value or `=formula`; in Restricted mode they are
  read-only, in Unlimited mode the formula text can be edited.
- Date cells are read-only in Restricted mode; Unlimited mode accepts
  `YYYY-MM-DD` (or with a time) and preserves the date style.
- Rich text becomes plain text in Unlimited mode (the rich formatting of that
  cell is flattened).
- Shared/array formulas and protected worksheets are read-only in both modes.
- Merged ranges: only the top-left cell is editable.
- Formula cached values in Data Console can be stale after editing their input
  cells; the handoff warns about this and Unlimited formula edits mark the
  workbook for recalculation.
- Formula display is a small evaluator, not an Excel calculation engine:
  `SUMIF`, `VLOOKUP`, `INDEX/MATCH`, `LEFT`, `FIND`, `IFERROR` and other
  functions without cached values fall back to showing the formula text.
- First version sends one continuous rectangular range; Ctrl multi-range
  selections are a later version.
- Data Console append requires identical column names/order; mismatches are
  reported rather than silently merged.
- Save As writes a copy; it does not switch the editor to the new file.

## Tests

```sh
python -m pytest tests -p no:cacheprovider
node --test tests/host/*.test.mjs
node scripts/verify-package.mjs
```

The Python tests build workbooks with openpyxl/XlsxWriter and verify that a
save changes only the target cells and the target worksheet part.

## 中文简介

在 DSH 右侧边栏安全地修改 `.xlsx` 单元格的值：

- 只改已存在的文本/数字单元格；工作表、公式、样式、合并、图表、透视表等结构一律不动；
- 默认「受限」：公式、日期、布尔、错误值、富文本、合并区域非左上角一律只读；
- 点击「无限制」可编辑普通公式、日期、布尔、错误值和富文本；仍不能增删行列/工作表、改样式或改合并区域，共享/数组公式和保护表仍只读；
- 支持连续区域拖选、行/列头选择，并把选区发送到数据台；可把首行作为列名、带上未保存修改；
- 数据台设置页可把多个选区设为独立数据集（默认）或自动纵向追加到工作集；发送只复制，不改原工作簿；
- 保存带内容哈希版本守卫、原子写回和修改前后 diff；
- 另存为可把当前修改写到新副本，原文件保持不变；Windows 上使用原生保存对话框，不可用时回退到路径输入；
- 工作簿含公式时显示重算提示：数据台读取缓存值，修改输入后请先在 Excel 中重算；
- 保存后一键交给 `dsh-data-console` 做画像、SQL、图表和导出；
- 不是 Excel 替代品：不能增删行列/工作表，不能改公式或样式。

适用场景：别人发来的报表改几个值、清洗后的表交给数据台分析，而不是重做一张表。

## License

MIT
