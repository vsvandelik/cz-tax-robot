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
- Exchange rate warnings (only for currencies the selected years actually convert)
- `hasEurEntries` — whether the selected data contains EUR-denominated entries (crypto). Degiro amounts are already CZK and never set this flag.

#### New endpoint: `GET /api/config`

Returns the exchange rates from `config.json` to the frontend:

```json
{ "exchangeRates": { "2025": { "usdCzk": 21.84, "eurCzk": 24.66, "gfrInstruction": "Pokyn GFŘ-D-75" }, ... } }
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

Instead of a single global exchange rate, the system now supports per-year rates via `config.json`. When generating the Excel, rates for each selected year are resolved (`buildExchangeRatesForYears`):

- If a year has valid rates → used directly
- If a year has `"unknown"` rates → treated as `0`, user warned
- If a year is missing from config → treated as `0`, user warned

Each year's entry may also carry `gfrInstruction`, the official GFŘ instruction that published that year's § 38 annual unified rate (e.g. `"Pokyn GFŘ-D-75"` for 2025). It is passed to the generator together with the rates and cited per tax year on the instructions sheet. GFŘ issues a new instruction for every tax year, so a year without a recorded instruction is never given another year's number: the workbook tells the taxpayer to verify the unified rate before filing. A year whose rate is unavailable is flagged as not filable as-is instead.

### Per-Year Currency Requirements

Whether a year needs the USD rate, the EUR rate, both or neither is decided by the *data* of that year, not by which parsers ran:

| Data in the selected year | USD-CZK | EUR-CZK |
|---|---|---|
| Fidelity / Morgan Stanley stocks, dividends, ESPP | required | — |
| Degiro dividends (statements are already in CZK) | — | — |
| Crypto capital gains (`dateSold`) / rewards income (`date`) — EUR-denominated | — | required |
| COI only | — | — |

`getCurrencyRequirementsForYears(filtered, selectedYears)` computes `{ [year]: { needsUsd, needsEur } }` from the filtered selection and `server.js` passes it to `buildExchangeRatesForYears`, which attaches `needsUsd`/`needsEur` to each year's rate object. Consequences:

- **Warnings** are raised only for a currency the year actually converts: a crypto-only year with a configured EUR rate and no USD rate produces no warning, and a Degiro/COI-only year produces none at all. A year missing from config still warns when a conversion is required.
- **Rate rows** are created in the workbook only for the currencies a year uses, so a crypto-only year gets an EUR-CZK row (and its crypto formulas reference it instead of multiplying by `0`), while a stocks-only year gets no EUR row.
- **Per-year citation** on the instructions sheet: no required currency → a localized "no foreign-currency conversion is required" line (nothing is cited); a required rate missing/zero → an explicit do-not-file warning; all required rates usable → the year's `gfrInstruction`, or a verify-before-filing line if none is recorded.
- **`hasEurEntries`** in the select-years response is true when any selected year needs EUR (i.e. crypto data is present) and drives the neutral UI label *"(includes EUR-denominated entries)"*.

Callers that pass no requirements keep the previous conservative behaviour (both currencies treated as required).

### Server Helpers

Year-related logic was extracted to `serverHelpers.js`:

- `getFoundYears(excelRaw)` — Returns sorted array of unique years found across all entries
- `filterByYears(excelRaw, selectedYears)` — Filters stocks, dividends, and ESPP entries to selected years only
- `getESPPCount(excelRaw, selectedYears)` — Counts ESPP entries for the selected years
- `generateAndStoreExcel(report, filtered, generateExcel)` — Stores the filtered data as `output.excelSelected` and the workbook as `output.excel`, only after generation succeeds, and clears any prior `output.excelError`. `output.excelRaw` (the pristine prepared data) is never overwritten, so a retry can widen the year selection. **It owns the success path only** — it does not catch anything, so a `generateExcel` throw propagates out of it with `output.excel`/`excelSelected`/`excelError` still holding their previous values, and the caller decides how to record the failure (see `recordExcelGenerationFailure` below).
- `recordExcelGenerationFailure(report, error)` — The single owner of what a failed generation attempt means for `status.excel` and `output.excelError`, called from the catch blocks around both the initial data-preparation step and the select-years route. It records a message on `output.excelError` (falling back to a generic `'Unexpected error generating Excel'` for a null error, a thrown string, or an object without a usable non-empty string `.message` — shared with `sendExcelGenerationError` via a common message helper). `output.excelError` is **internal diagnostics only**: it is never serialized by `buildJsonOutput` and never returned by any route, so what the user actually sees is the HTTP error body written by `sendExcelGenerationError` from the same message. Crucially, it never touches `output.excel`/`excelRaw`/`excelSelected`: if a previously generated workbook is still usable (`output.excel.write` is a function), a failed retry must not take away a report the user could already download, so `status.excel` stays `'done'` and the existing selection is left exactly as it was. Only when there is no usable previous workbook does `status.excel` become `'failed'`.
- `getCurrencyRequirementsForYears(filtered, selectedYears)` — Returns `{ [year]: { needsUsd, needsEur } }`: which currencies each selected year actually converts. USD is required by non-Degiro stocks/dividends/ESPP of that year (Degiro statements are already in CZK), EUR by that year's crypto capital-gain (`dateSold`) or income (`date`) transactions. Missing arrays, `null` entries and unreadable dates are tolerated — one unusable row must never abort the scan.
- `buildExchangeRatesForYears(exchangeRatesConfig, selectedYears, requirementsByYear)` — Builds the `{ usdCzk, eurCzk, needsUsd, needsEur, gfrInstruction? }` object the generator consumes for each selected year, plus the user-facing warnings. Warnings are raised only for a currency the year actually needs, so a crypto-only year is not declared unusable over a missing USD rate and a Degiro/COI-only year is not warned about at all; a year missing from config still warns when a conversion is required. The GFŘ instruction travels with the rates of the same year; a year without usable rates, or with a blank instruction, carries no `gfrInstruction`, so the workbook never cites an instruction it cannot back up. Omitting `requirementsByYear` (or a year within it) keeps the previous conservative behaviour: both currencies are treated as required.
- `buildJsonOutput(output)` — Shapes `output` for the JSON download. `excelRaw` exposes `excelSelected` once a generation succeeded, and the pristine `excelRaw` while awaiting year selection. The workbook and `excelError` are never serialized.
- `resolveXlsxResponse(report)` — Decides the xlsx download: `404` when the report is gone, `409 {error:'Report not generated yet'}` when no writable workbook exists, otherwise the workbook to stream.

`status.foundYears` is always recomputed from the pristine `output.excelRaw` (via `getFoundYears`), never from the narrower `filtered` selection just generated — this way a later retry can still widen the year selection to years present in the original upload, even after a prior generation attempt.

### Report Cleanup

Report expiration was extended from **10 minutes** to **15 minutes** to accommodate the additional year-selection step.
