# Multi-Year Support

**Date**: February 15, 2026
**Files Modified**: `server.js`, `serverHelpers.js`, `public/ui.js`, `public/report-status.html`

## Problem

Previously, the system assumed all uploaded reports belonged to a single tax year. The target year was hardcoded, and reports containing entries from multiple years would generate a warning but still produce a single combined Excel file. Users could not select which year(s) to include.

## Solution

Implemented a two-phase workflow: **parse → select years → generate Excel**.

### Workflow

1. **Upload** — User uploads PDF files as before.
2. **Parse** — All parsers (Fidelity, Morgan Stanley, Morgan Stanley New, Degiro) run in parallel.
3. **Year Detection** — After parsing, the system scans all extracted entries and identifies which tax years are present.
4. **Year Selection** — The UI presents the found years to the user. The user selects which year(s) to include in the report.
5. **Excel Generation** — The server filters entries to the selected years, looks up per-year exchange rates from `config.json`, and generates the Excel report.

### API Changes

#### New endpoint: `POST /status/:token/select-years`

Accepts a JSON body with the selected years and triggers Excel generation:

```json
{ "selectedYears": ["2024", "2025"] }
```

**Response** includes:
- Updated report status
- Exchange rate warnings (for years with unknown/missing rates)
- Whether EUR entries exist (for Degiro)

#### New endpoint: `GET /api/config`

Returns the exchange rates from `config.json` to the frontend:

```json
{ "exchangeRates": { "2025": { "usdCzk": 21.84, "eurCzk": 24.66 }, ... } }
```

### Status Flow Change

The Excel generation status now follows this flow:

```
waiting → awaiting-year-selection → generating-excel → done
```

Previously it was:
```
waiting → generating-excel → done
```

### Per-Year Exchange Rates

Instead of a single global exchange rate, the system now supports per-year rates via `config.json`. When generating the Excel, rates for each selected year are resolved:

- If a year has valid rates → used directly
- If a year has `"unknown"` rates → treated as `0`, user warned
- If a year is missing from config → treated as `0`, user warned

### Server Helpers

Year-related logic was extracted to `serverHelpers.js`:

- `getFoundYears(excelRaw)` — Returns sorted array of unique years found across all entries
- `filterByYears(excelRaw, selectedYears)` — Filters stocks, dividends, and ESPP entries to selected years only
- `getESPPCount(excelRaw, selectedYears)` — Counts ESPP entries for the selected years
- `generateAndStoreExcel(report, filtered, generateExcel)` — Stores the filtered data as `output.excelSelected` and the workbook as `output.excel`, only after generation succeeds, and clears any prior `output.excelError`. `output.excelRaw` (the pristine prepared data) is never overwritten, so a retry can widen the year selection. **It does not record failures itself** — if `generateExcel` throws, this function leaves `output.excel`/`excelSelected`/`excelError` untouched and simply rethrows, so the caller decides how to record the failure (see `recordExcelGenerationFailure` below).
- `recordExcelGenerationFailure(report, error)` — The single owner of what a failed generation attempt means for `status.excel` and `output.excelError`, called from the catch blocks around both the initial data-preparation step and the select-years route. It records a user-facing message on `output.excelError` (falling back to a generic `'Unexpected error generating Excel'` for a null error, a thrown string, or an object without a usable non-empty string `.message` — shared with `sendExcelGenerationError` via a common message helper). Crucially, it never touches `output.excel`/`excelRaw`/`excelSelected`: if a previously generated workbook is still usable (`output.excel.write` is a function), a failed retry must not take away a report the user could already download, so `status.excel` stays `'done'` and the existing selection is left exactly as it was. Only when there is no usable previous workbook does `status.excel` become `'failed'`.
- `buildJsonOutput(output)` — Shapes `output` for the JSON download. `excelRaw` exposes `excelSelected` once a generation succeeded, and the pristine `excelRaw` while awaiting year selection. The workbook and `excelError` are never serialized.
- `resolveXlsxResponse(report)` — Decides the xlsx download: `404` when the report is gone, `409 {error:'Report not generated yet'}` when no writable workbook exists, otherwise the workbook to stream.

`status.foundYears` is always recomputed from the pristine `output.excelRaw` (via `getFoundYears`), never from the narrower `filtered` selection just generated — this way a later retry can still widen the year selection to years present in the original upload, even after a prior generation attempt.

### Report Cleanup

Report expiration was extended from **10 minutes** to **15 minutes** to accommodate the additional year-selection step.
