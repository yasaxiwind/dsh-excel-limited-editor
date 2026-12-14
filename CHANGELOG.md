# Changelog

All notable changes to this project are recorded here. Versions follow semver.

## 0.5.0 — 2026-12-12

### Added

- **Non-contiguous selections**: hold Ctrl (or Cmd) while dragging, or while
  clicking a row/column header, to add another block. Each block is shown as a
  chip that can be activated or removed; clearing the selection removes all
  blocks. Shift still extends only the active block.
- Each block has its own **first row as column names** switch in the send
  panel. In `separate` mode every block becomes its own Data Console dataset;
  in `append` mode the blocks are concatenated in selection order after their
  column names are validated.
- Selection blocks carry the exact A1 range and the header flag in their source
  metadata. Data Console can use this to refresh a selection or worktable from
  the original workbook without re-sending it.
- Sending several blocks dispatches all resulting dataset ids to Data Console;
  the first dataset is selected and the rest appear in the dataset list.
- Data Console worktable mapping, source removal/reordering and joins are
  documented in the companion project; this editor only produces the blocks.

### Compatibility

- **DSH 0.3.0-rc.2**: the Host no longer calls the removed
  `ctx.connection.requestRejection`; the API prefix is registered as an
  authenticated WebServer route (`auth: 'required'`). The declared floor is
  now `^0.3.0-rc.2`.
- A single block still works with the previous single-range payload shape in
  Data Console; the editor now sends the block form so multi-range sends use the
  same code path.
- The workbook is never modified by a send.

## 0.1.0 — 2026-12-11

### Added

- Restricted `.xlsx` cell editor in the DSH right Sidebar: sheet tabs, a cell
  grid, formula bar, keyboard navigation, per-document unsaved edits, `Ctrl+S`
  and a saved-change diff.
- Surgical OOXML writing: only the affected worksheet XML is rewritten; shared
  strings, styles, merges, formulas, charts and every other package part are
  copied unchanged.
- Version-guarded, atomic saves with `file-locked` / `write-denied` / `conflict`
  reporting.
- **Restricted / Unlimited mode**: the editor starts in Restricted mode (text
  and number cells only). The Unlimited button unlocks ordinary formula cells,
  dates, booleans, errors and rich text; rows/columns/sheets, styles and merges
  still cannot change, and shared/array formulas plus protected sheets stay
  read-only. Formula edits clear the stale cached value and set
  `fullCalcOnLoad`.
- Formula cells now show a calculated display value when the workbook has no
  cached result: common arithmetic, same-sheet/cross-sheet references, SUM,
  AVERAGE, MIN, MAX, ROUND, IF, COUNTA and DATE; selecting the cell shows the
  formula in the formula bar. Unsupported functions fall back to formula text.
- **Continuous range selection** (drag, Shift-click, row/column headers) and a
  **Send selection to Data Console** panel. The panel can use the first row as
  column names, includes unsaved edits and computed formula values, and copies
  the selection into Data Console as a dataset or worktable. The workbook is
  never modified by a send.
- **Save As** writes the current edits to a copy, using the Windows native
  dialog when available and an inline path field otherwise; the original stays
  unchanged.
- A formula warning banner explains that Data Console reads cached formula
  results and that an input edit needs a recalculation in Excel first.
- Protected worksheets are read-only and their saves are refused.
- Compatibility coverage for XlsxWriter/openpyxl workbooks with shared strings,
  merged headers, freeze panes, autofilters, data validation, conditional
  formatting, tables, comments, hyperlinks, charts, images, hidden rows/columns
  and large (truncated) sheets.
- Read-only guards for formulas, rich text, dates, booleans, errors, merged
  non-anchor cells and empty cells, each with a stated reason.
- **Open in Data Console** handoff through `dsh-data-console`'s authenticated
  open route and a `dsh-data-console:open` event; a formula-cache warning is
  shown when the workbook has formulas.
