# Verification — 0.1.0

Host: DSH `0.2.2-rc.5` (Web GUI, Windows). Date: 2026-12-11.

## Automated

| Check | Command | Result |
|---|---|---|
| Python sidecar suite | `python -m pytest tests -p no:cacheprovider` | 15 passed |
| Host route/unit tests | `node --test tests/host/*.test.mjs` | 10 passed |
| Package verification | `node scripts/verify-package.mjs` | ok — 15 packed files, version 0.1.0 |
| Tarball contents | `npm pack --dry-run --json` | matches the allowlist; no tests, caches or tarballs |
| Secret/local-path scan | `scripts/verify-package.mjs` patterns | no matches |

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
- A formula cell could not be edited; the reason was shown in the formula bar.

## Known limits

- Only existing text/number cells are editable; empty cells, formulas, rich
  text, dates, booleans, errors and merged non-anchor cells are read-only.
- The grid shows up to 400 rows × 50 columns.
- Data Console reads cached formula results; the handoff warns when the workbook
  contains formulas.
