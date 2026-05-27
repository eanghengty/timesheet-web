# AGENT.md

## Overview

This project is a Vue 3 + Vite + Tailwind timesheet dashboard for:

- importing a multi-sheet Excel workbook
- reviewing and editing PMO-approved overtime
- persisting imported data and edits to IndexedDB
- exporting the workbook back to `.xlsx`

## Commands

```powershell
npm.cmd install
npm.cmd run dev
npm.cmd run build
```

Dev server port: `5800`

## Important Files

- `src/App.vue`
  Contains the dashboard UI, workbook parsing, pay-period filtering, restore flow, approval editing, export flow, and client-side persistence logic.
- `src/lib/dashboard-db.js`
  Small IndexedDB wrapper built with `idb`.
- `src/style.css`
  Tailwind import and base global styles, including the global `Tahoma` font stack.
- `vite.config.js`
  Vite plugins and dev server port config.
- `public/sample.xlsx`
  Sample workbook linked from the UI.

## Data Model

The app keeps these main pieces of state:

- `allData`
  Parsed employee rows keyed by worksheet name.
- `rawRows`
  Original worksheet rows preserved for export.
- `workbookFile`
  Original imported workbook saved as a `Blob` in IndexedDB so the Excel file can be restored after refresh.
- `mods`
  Approval overrides keyed by `sheet_rowIndex`.
- `fileMeta`
  Imported filename, size, and import timestamp.
- `currentSheet`
  Active employee tab.
- `currentPeriod`
  Active Sat-Fri period filter.
- `isHydrating`
  Temporary loading flag used during startup so the import prompt does not flash before restore finishes.
- `persistenceError`
  UI-visible error message shown when IndexedDB save or restore fails.

## Workbook Assumptions

- Each worksheet represents one employee.
- Data parsing starts at row index `2`.
- Expected columns:
  - `0` first name
  - `1` last name
  - `2` type
  - `3` date
  - `4` in
  - `5` out
  - `6` shift hours
  - `7` regular hours
  - `8` OT 1.5 submitted
  - `9` OT 2.0 submitted
  - `10` OT 1.5 approved
  - `11` OT 2.0 approved
  - `12-18` extra metadata

## Persistence

IndexedDB details:

- database: `timesheet-dashboard`
- store: `dashboard-state`
- key: `current`

The `Clear saved data` button removes the saved workbook and approval state from IndexedDB.

The app stores the original imported Excel file in IndexedDB as a `Blob` and re-parses it on restore. This is the primary persistence path and is intended to keep the imported workbook available after refresh or reopening the app.

Only plain serializable data should be written to IndexedDB. `persistState()` now clones state into plain objects before saving so Vue reactive wrappers are not passed directly into storage.

Restore order:

1. App starts in `isHydrating` mode.
2. Saved state is loaded from IndexedDB.
3. If `workbookFile` exists, it is read back as an `ArrayBuffer`.
4. The workbook is parsed again with `xlsx`.
5. Saved `mods`, `currentSheet`, and `currentPeriod` are restored.
6. The UI exits `isHydrating` and shows either the dashboard or the import screen.

Backward compatibility:

- Older saved state with `workbookBuffer` is still supported.
- On restore, old buffer-based state is converted to the new `Blob`-based format and saved again.

## Editing Guide

If you need to change import mapping, update `parseSheetRows()` in `src/App.vue`.

If you need to change the Sat-Fri grouping, update `periodSat()` and `periodFri()` in `src/App.vue`.

If you need to persist more UI state, update both `persistState()` and `hydrateFromSavedState()` in `src/App.vue`.

If you need to change exported approval columns, update `approvedHeaders` and `exportWorkbook()` in `src/App.vue`.

If you need to troubleshoot reload issues, check these functions first:

- `persistState()`
- `hydrateFromSavedState()`
- `applyWorkbookData()`
- `cloneForStorage()`
- `getErrorMessage()`

## UI Notes

- The dashboard is light mode only.
- The app uses `Tahoma` across the overall UI.
- The loaded dashboard now uses the full available page width.
- The import panel remains narrower for readability before a workbook is loaded.
- Wide tables rely on horizontal scroll instead of squeezing columns.
- During restore, a dedicated loading panel is shown instead of the import prompt.
- If IndexedDB persistence fails, the page shows a visible local save error banner.

## Known Constraints

- `xlsx` makes the client bundle fairly large, so Vite may warn during production build.
- All persistence is browser-local only; there is no backend sync.
- If a broken or empty state was saved before the persistence fixes, the user may need to import the workbook once again so a healthy saved state is written.
