# Changelog

All notable changes to this project are recorded here. Versions follow semver.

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
- Read-only guards for formulas, rich text, dates, booleans, errors, merged
  non-anchor cells and empty cells, each with a stated reason.
- **Open in Data Console** handoff through `dsh-data-console`'s authenticated
  open route and a `dsh-data-console:open` event; a formula-cache warning is
  shown when the workbook has formulas.
