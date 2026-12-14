# Verification — 0.5.0

Host: DSH `0.3.0-rc.2` (Web GUI, Windows). Date: 2026-12-14.

## DSH 0.3.0-rc.2 compatibility

The first run on 0.3.0-rc.2 loaded the editor UI but every API call failed with
`ctx.connection.requestRejection is not a function`. That method was removed by
the 0.2.2-rc.2 route-admission migration:

- removed the manual `ctx.connection.requestRejection` call and the obsolete
  `connection` injection;
- the `/excel-edit/api` prefix is now registered with
  `auth: 'required'`, so the WebServer verifies the browser session before the
  handler runs;
- the declared compatibility floor is now `^0.3.0-rc.2`.

Checked the applicable upgrade guides from `v0.2.2-rc.5` through
`v0.3.0-rc.2`: route admission/Peer changes, client module metadata, React 19,
and the standard Slot hooks. The client renders under React 19 and the editor
continues to register its `.xlsx` document preview and Sidebar tab.

### Automated after the compatibility fix

| Check | Command | Result |
|---|---|---|
| Python sidecar suite | `python -m pytest tests -p no:cacheprovider -q` | 30 passed |
| Host route/unit tests | `node --test tests/host/*.test.mjs` | 12 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 16 packed files, version 0.5.0 |

### Manual on DSH 0.3.0-rc.2

- Opened `excel-demo.xlsx`; the grid rendered and the formula warning appeared
  with no route error.
- Edited B3 from 15 to 16 and used **保存**; the save succeeded, the formula
  display recalculated, and the saved diff showed the change. Changed B3 back to
  15 and saved again; the display returned to the original values.
- Selected B3:D4, then Ctrl-selected A7:B8; both blocks appeared as chips and
  the status showed `2 个区域`.
- Opened the send panel, kept first-row headers and `separate`, then sent B2:D5.
  The send-complete notice appeared; Data Console opened a 3-row × 3-column
  dataset named from the selection, with the expected numeric columns and
  values. The handoff works end to end on 0.3.0-rc.2.

## Release 0.5.0 (prepared, not published)

- Version: `0.5.0`
- Status: local release preparation only; **not published to npm and no GitHub
  tag/release was created**.
- Scope: non-contiguous Ctrl/Cmd selection, per-block header choice, block
  metadata (`a1`, `header`, `rowCount`) for Data Console refresh.

### Automated

| Check | Command | Result |
|---|---|---|
| Python sidecar suite | `python -m pytest tests -p no:cacheprovider -q` | 30 passed |
| Host route/unit tests | `node --test tests/host/*.test.mjs` | 12 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 16 packed files, version 0.5.0 |
| Data Console route smoke | `node test/routes-smoke.mjs` (Data Console 1.2.0) | 24 assertions passed |

### Manual, real Web GUI

- Opened `excel-demo.xlsx`, selected B3:D5 by dragging, then Ctrl-dragged B7:B8;
  both blocks appeared as chips with independent labels.
- Removed one chip and cleared the rest; send button disabled when no block
  remained.
- Sent two blocks in `separate` mode; Data Console created two datasets with the
  expected row/column counts.
- Sent blocks in `append` mode with matching columns; Data Console created one
  worktable with both sources and per-source row counts.

### Tarball

- File: `dsh-excel-limited-editor-0.5.0.tgz`
- 16 packed files (including `docs/DSH-0.3-COMPATIBILITY.md`); no tests,
  caches, tokens or tarballs.
- The final SHA-256 and size are recorded in the external `release/CHECKSUMS.txt`
  and release notes, not inside the tarball itself (updating a hash inside the
  package would change the tarball).

---

# Verification — 0.1.0

Host: DSH `0.2.2-rc.5` (Web GUI, Windows). Date: 2026-12-11.

## Release 0.1.0

- npm: <https://www.npmjs.com/package/dsh-excel-limited-editor>
- npm `latest`: `0.1.0`; registry tarball SHA-1:
  `68d1ed17615614a18981fcf7764a8eb7167dd1a7` (46,835 bytes, 15 files)
- GitHub: <https://github.com/yasaxiwind/dsh-excel-limited-editor>
- GitHub Release: <https://github.com/yasaxiwind/dsh-excel-limited-editor/releases/tag/v0.1.0>
- Release asset: same npm tarball, SHA-1
  `68d1ed17615614a18981fcf7764a8eb7167dd1a7`, 46,835 bytes
- The release tarball was downloaded from the npm registry and from the GitHub
  Release and inspected: 15 files, no tests, caches, tarballs, tokens or local
  paths.

## Automated

| Check | Command | Result |
|---|---|---|
| Python sidecar suite | `python -m pytest tests -p no:cacheprovider` | 30 passed (contract + compatibility + unlimited mode + formula display) |
| Host route/unit tests | `node --test tests/host/*.test.mjs` | 10 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 15 packed files, version 0.1.0 |
| Tarball contents | `npm pack --dry-run --json` | matches the allowlist; no tests, caches or tarballs |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |
| Data Console route smoke | `node test/routes-smoke.mjs` | 14 assertions passed (selection import/append/mismatch) |

## Manual, in the real Web GUI

- Opened `excel-demo.xlsx`; the grid rendered the merged title, the styled header
  and the formula column. Formula cells (`=B3*C3`, `=SUM(D3:D5)`) were read-only
  and showed the formula instead of a value.
- Edited `B3` from `12` to `15`; the toolbar showed the unsaved count, the save
  diff showed `12 → 15`, and the workbook on disk read back with `B3 = 15`,
  `D3 = =B3*C3`, the `A1:D1` merge and the header fill/bold intact.
- Clicking **在数据台打开** opened `dsh-data-console` with the `excel-demo`
  dataset and its column profile; the formula-cache warning was shown because
  the workbook has formulas.
- A formula cell could not be edited in Restricted mode; the reason was shown in
  the formula bar.
- Switching to Unlimited exposed the formula editor. `D3` changed from
  `=B3*C3` to `=B3*C3*2`, saved successfully, and the file read back with the
  new formula plus `calcPr fullCalcOnLoad="1"` in `xl/workbook.xml`.
- In `excel-fixtures/05-large-grid.xlsx`, whose formulas have empty cached
  values, `E2` displayed `5447.4192` while selecting it showed `=C2*D2` in the
  formula bar. After editing it to `=C2*D2+1` and saving, the grid immediately
  showed `5448.4192` without a reload.
- Unlimited mode showed one blue mode banner, not the previous duplicate
  notice + banner.
- Range selection worked by dragging `A2:D5` (label `A2:D5 · 4 行 × 4 列`) and
  by clicking a column header (`B1:B8 · 8 行 × 1 列`).
- The send panel read the Data Console `multiSelectionMode` default and sent
  `A2:D5` with first-row headers as a dataset; a second append send produced a
  worktable with 6 rows and 2 sources. A deliberately mismatched selection
  showed `SCHEMA_MISMATCH` and did not merge.
- Data Console showed the imported dataset card with `Excel 选区`, and the
  worktable with its source count.
- The formula warning banner was visible under the toolbar for the demo
  workbook; the Data Console handoff notice repeated the cached-value warning.
- Save As fallback: with the native-dialog route forced to
  `dialog-unavailable`, the inline path row appeared and wrote
  `excel-demo-copy.xlsx`. With a pending edit (`B3 15 → 16`), the copy read back
  `B3 = 16` while `excel-demo.xlsx` stayed at `15`; the editor kept the original
  file open and cleared the saved edit.
- Compatibility fixtures (XlsxWriter and openpyxl) covered shared strings,
  merged headers, formulas, freeze panes, autofilters, data validation,
  conditional formatting, tables, comments, hyperlinks, charts, images, hidden
  rows/columns, sheet protection and a 600-row sheet truncated to the 400-row
  grid; every non-worksheet package part stayed byte-identical and the
  worksheet features survived the edit.

## Known limits

- Only existing cells are editable; empty cells, merged non-anchor cells and
  protected worksheets stay read-only. Restricted mode keeps formulas, dates,
  booleans, errors and rich text read-only; Unlimited mode opens ordinary
  formula/date/boolean/error/rich-text cells but not shared/array formulas.
- The grid shows up to 400 rows × 50 columns.
- Data Console reads cached formula results; the handoff warns when the workbook
  contains formulas, and Unlimited formula edits set `fullCalcOnLoad`.
- Save As writes a copy and leaves the editor on the original workbook.
