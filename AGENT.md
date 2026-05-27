# AGENT.md

## Overview

This project is a Vue 3 + Vite + Tailwind timesheet dashboard for:

- managing an approved employee sheet-name list
- importing and merging multi-sheet Excel workbooks
- blocking typo sheet names and duplicate dates per employee
- reviewing and editing PMO-approved overtime
- deleting saved rows from IndexedDB with multi-select actions
- persisting imported data, edits, and approved names to IndexedDB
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
  Contains the dashboard UI, approved-name management, workbook parsing, merge-import validation, pay-period filtering, restore flow, approval editing, row deletion, export flow, and client-side persistence logic.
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
  Legacy `Blob` restore path for older saved states. New saves mainly persist `rawRows` and `allData`.
- `managedEmployees`
  Approved employee sheet names used to validate imports.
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
- `importReport`
  UI-visible import validation and merge result message.
- `rowDeleteReport`
  UI-visible message for multi-row deletions from saved workbook data.
- `selectedRowKeys`
  Current multi-select state for the detailed row table.

## Workbook Assumptions

- Each worksheet represents one employee.
- A worksheet is only imported when its sheet name matches an entry in `managedEmployees`.
- Near-match sheet names are blocked to reduce typo duplicates.
- Data parsing starts at row index `2`.
- Some workbooks include a pay-period label in column `0`, so the employee data still starts from the same date and hours columns used by `parseSheetRows()`.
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

Date handling:

- Excel date serials are preferred over browser `Date` parsing so imported rows keep the intended local calendar day.
- The detailed table view is sorted newest to oldest, but raw worksheet order is preserved in `rawRows` for export and row-index stability.
- Duplicate detection is per employee and per calendar date.

## Persistence

IndexedDB details:

- database: `timesheet-dashboard`
- store: `dashboard-state`
- key: `current`

The `Clear saved data` button removes the saved workbook and approval state from IndexedDB.
The `Clear workbook data` button clears imported workbook rows and PMO edits, but keeps the approved employee sheet-name list.

The app now primarily persists `rawRows`, `allData`, `mods`, approved names, and UI state. The older `workbookFile` `Blob` restore path is still supported for backward compatibility.

Only plain serializable data should be written to IndexedDB. `persistState()` now clones state into plain objects before saving so Vue reactive wrappers are not passed directly into storage.

Restore order:

1. App starts in `isHydrating` mode.
2. Saved state is loaded from IndexedDB.
3. If `rawRows` exists, the dashboard rebuilds parsed rows from saved state.
4. Otherwise, if legacy `workbookFile` exists, it is read back and parsed again.
5. Saved `managedEmployees`, `mods`, `currentSheet`, and `currentPeriod` are restored.
6. The UI exits `isHydrating` and shows either the dashboard or the import screen.

Backward compatibility:

- Older saved state with `workbookBuffer` is still supported.
- On restore, old buffer-based state is converted to the new `Blob`-based format and saved again.

## Editing Guide

If you need to change import mapping, update `parseSheetRows()` in `src/App.vue`.

If you need to change sheet-name validation, update these functions in `src/App.vue`:

- `normalizeManagedName()`
- `findManagedNameConflict()`
- `mergeWorkbookData()`

If you need to change the Sat-Fri grouping, update `periodSat()` and `periodFri()` in `src/App.vue`.

If you need to change date parsing behavior, update `normalizeDate()` in `src/App.vue`.

If you need to persist more UI state, update both `persistState()` and `hydrateFromSavedState()` in `src/App.vue`.

If you need to change exported approval columns, update `approvedHeaders` and `exportWorkbook()` in `src/App.vue`.

If you need to change row deletion behavior, update `deleteSelectedRows()` in `src/App.vue`.

If you need to troubleshoot reload issues, check these functions first:

- `persistState()`
- `hydrateFromSavedState()`
- `applyWorkbookData()`
- `mergeWorkbookData()`
- `applyDashboardState()`
- `cloneForStorage()`
- `getErrorMessage()`

## UI Notes

- The dashboard is light mode only.
- The app uses `Tahoma` across the overall UI.
- The loaded dashboard now uses the full available page width.
- Approved employee names are managed in-page before importing workbooks.
- Team summary totals respect the selected pay period.
- The import panel remains narrower for readability before a workbook is loaded.
- Wide tables rely on horizontal scroll instead of squeezing columns.
- The detailed row table supports multi-select deletion from saved workbook data.
- During restore, a dedicated loading panel is shown instead of the import prompt.
- If IndexedDB persistence fails, the page shows a visible local save error banner.

## Known Constraints

- `xlsx` makes the client bundle fairly large, so Vite may warn during production build.
- All persistence is browser-local only; there is no backend sync.
- If a broken or empty state was saved before the persistence fixes, the user may need to import the workbook once again so a healthy saved state is written.
- If dates look wrong from older saved imports, clear workbook data and re-import so rows are rebuilt with the current raw Excel date parsing logic.
