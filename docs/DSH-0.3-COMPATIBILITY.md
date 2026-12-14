# DSH 0.3.0-rc.2 compatibility

Date: 2026-12-14  
Plugin: `dsh-excel-limited-editor` 0.5.0  
Running DSH: `0.3.0-rc.2` (Desktop/Web GUI, Windows)

## Result

The plugin now loads and works on DSH 0.3.0-rc.2.

The first launch on 0.3.0-rc.2 rendered the XLSX editor, but every Host API
request failed with:

```text
ctx.connection.requestRejection is not a function
```

## Cause

DSH 0.2.2-rc.2 moved route admission into WebServer. Connection no longer
exposes `requestRejection`, `admitConnection`, or the old BrowserAuth helpers;
WebServer routes now default to `auth: 'required'`.

The plugin was still calling `ctx.connection.requestRejection(req)` manually.

## Fix

- Removed the manual `requestRejection` check.
- Removed `connection` from the plugin's Host `inject` list.
- Registered `/excel-edit/api` with `auth: 'required'`, so the WebServer checks
  the browser session before the handler runs.
- Raised `engines.dsh` from `>=0.2.2-rc.5` to `^0.3.0-rc.2`.

No client-side API removal from React 19 or the Slot standard props applies:
the editor uses `React.createElement`/hooks, has no removed React APIs, and its
document preview and Sidebar tab registered normally.

## Upgrade guides checked

From `v0.2.2-rc.5` to `v0.3.0-rc.2`:

- `v0.2.2-rc.2/connection-page-peer` — route admission and removed Connection
  helpers (applied).
- `v0.2.2-rc.2/client-module-metadata` — the existing hand-written client
  bundle still loads; no metadata-dependent code is used.
- `v0.2.3-alpha.2/react-19-client-runtime` — no removed React API in the
  client.
- `v0.2.3-alpha.2/theme-standard-prop` and
  `responsive-standard-props` — the editor reads none of the affected hooks.
- `v0.2.3-alpha.2/client-packages-dynamic-plugins` — no changed package import
  in this client.

## Verification on 0.3.0-rc.2

- Editor opens `excel-demo.xlsx`, renders the grid and formula warning, and
  shows no route error.
- Read/save round trip succeeded (B3 15 → 16 → 15); saved diff and formula
  display refreshed.
- B3:D4 plus Ctrl-selected A7:B8 appeared as two chips.
- Send panel opened with per-block header switches and the current mode.
- Sent a real B2:D5 selection end to end. Data Console created a 3-row ×
  3-column dataset with the expected values; the send-complete notice appeared
  and the dataset opened in the Data Console panel.
- Automated: 30 Python tests, 12 Host tests, package verification passed.

## Remaining risk

The companion `dsh-data-console` 1.2.0 also worked for this handoff on
0.3.0-rc.2. A full Data Console feature audit was outside this pass.
