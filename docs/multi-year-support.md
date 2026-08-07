# Multi-Year Support

**Date**: February 15, 2026
**Files Modified**: `server.js`, `serverHelpers.js`, `excelGenerator.js`, `public/ui.js`, `public/report-status.html`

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

**Errors** (all decided by `resolveSelectYearsRequest` before anything is generated):
- `404` — the report no longer exists
- `400` — the prepared data is not ready yet, the selection is missing/empty, or a selected year is not present in the uploaded data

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

Callers that pass no requirements keep the previous conservative behaviour (both currencies treated as required). An entry denominated in a foreign currency whose date carries no readable year is also handled conservatively: it marks that currency for **every** selected year, because there is no honest way to say which year owns it and silently dropping it would let a year be declared "converts nothing" and have the workbook claim its amounts are already in CZK. Degiro entries never do this (their amounts are already CZK), and an ESPP entry marked `invalidEsppData` never does either — its date is a statement-period fallback, not a purchase, and it is rejected by `validateEsppGains` inside `generate()` anyway.

### Per-Year Crypto Conversion

Crypto is the only EUR-denominated source, and a Czech return is filed per tax year with one § 38 annual unified rate per year. **Crypto values are therefore grouped and converted per tax year — never as one cross-year total multiplied by a single year's rate.**

- **Main data worksheets (EN/CZ)** — the *Cryptocurrencies rewards* section renders one `12-31-<year>` row per year of `incomeTransactions[].date`, each holding that year's EUR total and a CZK formula that multiplies it by that year's own EUR-CZK rate cell. The *Net capital gain from sale of crypto* section does the same, grouping short-term (`< 3` years held) transactions by the year of `dateSold` and rendering a row only for the years whose net gain is positive. A single-year report therefore looks exactly as it did before: one row per section.
- **`Crypto Gains` worksheet** — detailed transaction rows are unchanged, but two helper columns were added: `Tax Year Sold` on the capital-gains table and `Tax Year` on the income table. `Total Proceeds (CZK)`, `Total Acquisition Cost (CZK)` and `Total Income (CZK)` are sums of per-year `SUMIFS` components, each multiplied by that year's own rate cell; `Net Capital Gain (CZK)` is `ROUND(<per-year proceeds> - <per-year cost>, 2)`, so it too can only ever be produced from per-year conversions.
- **A loss never crosses a tax year** — § 10 has no carry-over between returns and no partial tax base may go negative, so the *Capital Gains Summary* covers only the tax years that ended in a net short-term gain. Years that ended in a loss are named in an `Excluded — no net gain to tax in …` note above the summary and contribute to none of its rows, in EUR or in CZK. `Row 40` and the whole `Attachment 2` block (rows 207/208/209) follow the same rule: they appear when *any* tax year has a net gain, and they report only those years. This keeps the instruction rows and the per-year rows on the main data sheet in agreement — previously one year's loss silently reduced another year's gain.
- **No cross-year fallback** — a rate is looked up for the exact tax year, or for the legacy `_default` single-rate block written when no years are configured at all. A year with no usable rate row contributes a flagged `*0` component (and a warning-filled `0` cell on the main sheet) instead of borrowing a neighbouring year's rate. The same rule now applies to USD conversions of stocks/dividends/ESPP.
- **Aggregate aid, not one return** — a workbook covering more than one tax year carries an explicit note on both instruction sheets: the combined totals are an aggregate aid only, and each year must be filed from its own rows and its own exchange rate.

### Selected-Year Validation

The select-years route rejects a selection containing a year the upload has no data for, **before** anything is generated. Such a year would otherwise be given an exchange-rate row, be judged to convert nothing, and make the workbook state "no foreign-currency conversion is required for this tax year — all amounts are already in CZK" about a year that has no amounts at all.

### Server Helpers

Year-related logic was extracted to `serverHelpers.js`:

- `getFoundYears(excelRaw)` — Returns sorted array of unique years found across all entries
- `filterByYears(excelRaw, selectedYears)` — Filters stocks, dividends, and ESPP entries to selected years only
- `getESPPCount(excelRaw, selectedYears)` — Counts ESPP entries for the selected years
- `generateAndStoreExcel(report, filtered, generateExcel)` — Stores the filtered data as `output.excelSelected` and the workbook as `output.excel`, only after generation succeeds, and clears any prior `output.excelError`. `output.excelRaw` (the pristine prepared data) is never overwritten, so a retry can widen the year selection. **It owns the success path only** — it does not catch anything, so a `generateExcel` throw propagates out of it with `output.excel`/`excelSelected`/`excelError` still holding their previous values, and the caller decides how to record the failure (see `recordExcelGenerationFailure` below).
- `recordExcelGenerationFailure(report, error)` — The single owner of what a failed generation attempt means for `status.excel` and `output.excelError`, called from the catch blocks around both the initial data-preparation step and the select-years route. It records a message on `output.excelError` (falling back to a generic `'Unexpected error generating Excel'` for a null error, a thrown string, or an object without a usable non-empty string `.message` — shared with `sendExcelGenerationError` via a common message helper). `output.excelError` is **internal diagnostics only**: it is never serialized by `buildJsonOutput` and never returned by any route, so what the user actually sees is the HTTP error body written by `sendExcelGenerationError` from the same message. Crucially, it never touches `output.excel`/`excelRaw`/`excelSelected`: if a previously generated workbook is still usable (`output.excel.write` is a function), a failed retry must not take away a report the user could already download, so `status.excel` stays `'done'` and the existing selection is left exactly as it was. Only when there is no usable previous workbook does `status.excel` become `'failed'`.
- `getCurrencyRequirementsForYears(filtered, selectedYears)` — Returns `{ [year]: { needsUsd, needsEur } }`: which currencies each selected year actually converts. USD is required by non-Degiro stocks/dividends/ESPP of that year (Degiro statements are already in CZK), EUR by that year's crypto capital-gain (`dateSold`) or income (`date`) transactions. Missing arrays and `null` entries are tolerated — one unusable row must never abort the scan. A foreign-currency entry whose date carries no readable year conservatively marks that currency for *every* selected year rather than being dropped; a Degiro entry and an ESPP entry marked `invalidEsppData` never mark anything.
- `getUnavailableSelectedYears(selectedYears, foundYears)` — Pure guard: the selected years that are absent from the pristine `foundYears`, compared as strings, deduplicated, in the order selected. Tolerates non-array arguments.
- `resolveSelectYearsRequest(report, selectedYears)` — Every pre-generation check of the select-years route as a pure decision, so it is testable without an HTTP server: `404` when the report is gone, `400 'Report data not ready yet'` before `excelRaw` exists, `400 'selectedYears must be a non-empty array'` for a missing/empty selection, and `400` naming the unavailable years (plus the available ones) when a selected year is not in the pristine data. The year check is always answered from `output.excelRaw`, never from a narrower previous selection, so a retry can widen the selection again. An `ok` decision also carries `selectedYears`: the requested years normalised to deduplicated strings. The route must use *those*, because every helper downstream compares a year against the string `getYearFromDate` returns — a JSON body carrying numbers would otherwise be accepted and then filter every entry away, leaving the workbook to claim the year needed no conversion at all.
- `isCzkDenominatedSource(source)` — The single source of truth for "this entry's amounts are already in CZK" (currently Degiro). Shared with `excelGenerator.js` so the workbook and the requirement scan can never disagree about which entries need an exchange rate.
- `getYearFromDate(dateStr)` — The only place a year is derived from a date-like value; anything that is not a string yields `null` instead of throwing. Also imported by `excelGenerator.js`, which holds no year-parsing logic of its own.
- `buildExchangeRatesForYears(exchangeRatesConfig, selectedYears, requirementsByYear)` — Builds the `{ usdCzk, eurCzk, needsUsd, needsEur, gfrInstruction? }` object the generator consumes for each selected year, plus the user-facing warnings. Warnings are raised only for a currency the year actually needs, so a crypto-only year is not declared unusable over a missing USD rate and a Degiro/COI-only year is not warned about at all; a year missing from config still warns when a conversion is required. The GFŘ instruction travels with the rates of the same year; a year without usable rates, or with a blank instruction, carries no `gfrInstruction`, so the workbook never cites an instruction it cannot back up. Omitting `requirementsByYear` (or a year within it) keeps the previous conservative behaviour: both currencies are treated as required.
- `buildJsonOutput(output)` — Shapes `output` for the JSON download. `excelRaw` exposes `excelSelected` once a generation succeeded, and the pristine `excelRaw` while awaiting year selection. The workbook and `excelError` are never serialized.
- `resolveXlsxResponse(report)` — Decides the xlsx download: `404` when the report is gone, `409 {error:'Report not generated yet'}` when no writable workbook exists, otherwise the workbook to stream.

`status.foundYears` is always recomputed from the pristine `output.excelRaw` (via `getFoundYears`), never from the narrower `filtered` selection just generated — this way a later retry can still widen the year selection to years present in the original upload, even after a prior generation attempt.

### Report Cleanup

Report expiration was extended from **10 minutes** to **15 minutes** to accommodate the additional year-selection step.
