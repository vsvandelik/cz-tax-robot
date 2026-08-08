# Config Extraction & Test Framework

**Date**: February 15, 2026
**Files Added**: `config.json`, `serverHelpers.js`, `__tests__/*.test.js`
**Files Modified**: `server.js`, `excelGenerator.js`, `package.json`

## Config Extraction

### Problem

Several values were hardcoded throughout the codebase:
- Exchange rates (USD/CZK, EUR/CZK) were inline constants in `server.js`
- ESPP discount percentage was hardcoded in `server.js` (later removed — see the note above; the ESPP benefit now comes from the Fidelity statement's `Gain from Purchase`)
- Target year was hardcoded in `excelGenerator.js`

This made yearly updates error-prone, requiring edits to multiple source files.

### Solution

Extracted all configurable data into a single `config.json` file:

```json
{
    "exchangeRates": {
        "2025": { "usdCzk": 21.84, "eurCzk": 24.66, "gfrInstruction": "Pokyn GFŘ-D-75" },
        "2024": { "usdCzk": 23.28, "eurCzk": 25.16, "gfrInstruction": "Pokyn GFŘ-D-66" },
        "2023": { "usdCzk": "unknown", "eurCzk": "unknown" },
        "2022": { "usdCzk": "unknown", "eurCzk": "unknown" }
    }
}
```

- **`exchangeRates`** — Per-year annual unified exchange rates (*jednotný kurz*, §38). Use `"unknown"` for years where the official rate is not yet published; the system treats unknown rates as `0` and warns the user — but only when the selected data for that year actually converts the affected currency (see *Per-year currency requirements* below).
- **`gfrInstruction`** — The official GFŘ instruction that published that year's unified rates. It travels with the rates of the same year and is cited per tax year on the workbook's instructions sheet. A year with usable rates but no recorded instruction is never given another year's number: the workbook tells the taxpayer to verify the unified rate before filing. Years without usable rates carry no instruction.

> **Note:** An `esppDiscount` field previously lived in this config to reconstruct the ESPP benefit from a nominal 10% discount. It has been **removed**. The ESPP employment benefit is now taken directly from the Fidelity quarterly statement's `Gain from Purchase` value and validated by `esppGainValidator.js` (see below). `config.test.js` asserts that `config.esppDiscount` is `undefined`.

### Updating for a New Year

To add support for a new tax year, add an entry to the `exchangeRates` object in `config.json`, including the GFŘ instruction that published those rates:
```json
"2026": { "usdCzk": 22.50, "eurCzk": 25.00, "gfrInstruction": "Pokyn GFŘ-D-XX" }
```

The official rates are published by the Czech Financial Administration. Instructions for the configured years are:
- 2024: Pokyn GFŘ-D-66 — https://financnisprava.gov.cz/assets/cs/prilohy/d-sprava-dani-a-poplatku/Pokyn_GFR-D-66.pdf
- 2025: Pokyn GFŘ-D-75 — https://financnisprava.gov.cz/assets/cs/prilohy/d-sprava-dani-a-poplatku/Pokyn_GFR_D-75_podpis.pdf

GFŘ issues a new instruction for each tax year, so adding a year requires citing the official instruction for that year rather than reusing a fixed-number PDF. `config.test.js` enforces this: every year configured with non-zero rates must carry a non-empty `gfrInstruction`.

---

## Per-Year Currency Requirements

Not every tax year converts every currency, and the workbook may only demand — and only be judged against — the rates the selected data actually uses:

| Data in the selected year | USD-CZK needed | EUR-CZK needed |
|---|---|---|
| Fidelity / Morgan Stanley stocks, dividends, ESPP | yes | no |
| Degiro dividends (assumed CZK; verify the statement) | no | no |
| Crypto capital gains / rewards income (Koinly FIFO, EUR) | no | yes |
| COI only | no | no |

`getCurrencyRequirementsForYears(filtered, selectedYears)` in `serverHelpers.js` derives this per year from the filtered data (it tolerates missing arrays, `null` entries and unreadable dates). The result is passed to `buildExchangeRatesForYears(...)`, which attaches `needsUsd`/`needsEur` to each year's rate object and raises a warning only for a currency that year really converts. The generator then creates only the rate rows a year uses, and the instructions sheet decides per year:

- neither currency required → a localized line saying no conversion was applied and source currency must be verified (no instruction is cited);
- a required rate is zero/missing → an explicit do-not-file warning;
- all required rates usable → the year's `gfrInstruction`, or a verify-before-filing line when none is recorded.

This is what keeps a crypto-only year (EUR configured, USD not) from being converted by `0` while a clean GFŘ citation is printed above it.

---

## Server Helpers Extraction

Helper functions were extracted from `server.js` into a dedicated `serverHelpers.js` module for testability:

| Function | Purpose |
|---|---|
| `getFoundYears(excelRaw)` | Scans all entries (stocks, dividends, ESPP) and returns sorted array of unique years found |
| `getESPPCount(excelRaw, selectedYears)` | Counts ESPP entries matching the selected years |
| `filterByYears(excelRaw, selectedYears)` | Filters all entry arrays to only include entries from selected years |
| `getCurrencyRequirementsForYears(filtered, selectedYears)` | Returns `{ [year]: { needsUsd, needsEur } }` — which currencies each selected year actually converts |

---

## ESPP Gain Validation

`esppGainValidator.js` is a standalone module that enforces the strict source-data rule for Microsoft Fidelity ESPP purchases. It replaces the removed `esppDiscount` configuration.

| Export | Purpose |
|---|---|
| `validateEsppGains(esppStocks)` | Requires every selected ESPP entry to carry an explicitly parsed, finite, non-negative `gainFromPurchase` (an explicit numeric `0` is allowed; missing/`NaN`/negative/non-numeric values are rejected). Throws an error with a stable code on invalid data. |
| `INVALID_ESPP_GAIN` | Stable error `code` set on validation failures. `serverHelpers.js`'s `sendExcelGenerationError` (called from `server.js`) maps this code to HTTP 400 and returns the actionable message; unexpected generation errors remain HTTP 500. |

The error message identifies the affected purchase by date (when available) and instructs the user to upload the quarterly Fidelity statement containing the `Employee Stock Purchase Summary`. There is no configured-percentage fallback and no silent zero fallback, because an estimated value could understate employment income.

---

## Test Framework

### Setup

Added Jest (`^30.2.0`) as a dev dependency with the `test` npm script:

```json
"devDependencies": {
    "jest": "^30.2.0"
},
"scripts": {
    "test": "jest"
}
```

Run tests with:
```bash
yarn test
# or
npm test
```

### Test Suites

| Test File | What It Tests |
|---|---|
| `config.test.js` | Validates `config.json` structure (exchange rates format, required fields) and asserts that the removed `esppDiscount` field is absent |
| `degiroTranslator.test.js` | Degiro report translation to common format |
| `esppGainValidator.test.js` | ESPP `Gain from Purchase` validation, including explicit-zero acceptance, rejection of missing/invalid gains, and the stable `INVALID_ESPP_GAIN` error code |
| `excelGenerator.test.js` | Excel workbook generation from translated data |
| `fidelityTranslator.test.js` | Fidelity report translation (stocks, dividends, ESPP) |
| `getExchangeRateForDay.test.js` | Daily exchange rate lookup utility |
| `morganStanleyNewTranslator.test.js` | New Morgan Stanley translator |
| `morganStanleyTranslator.test.js` | Original Morgan Stanley translator |
| `promises.test.js` | Promise utility functions |
| `serverHelpers.test.js` | Year filtering, ESPP counting, year detection helpers |

### Date Sorting Fix

As part of this change, date sorting across the codebase was fixed. Previously, dates in `MM-DD-YYYY` format were sorted lexicographically (`.localeCompare()`), which produced incorrect ordering across year boundaries. The new `compareDates` function sorts chronologically by parsing the date components:

```javascript
const compareDates = (a, b) => {
    const [am, ad, ay] = a.date.split('-').map(Number);
    const [bm, bd, by] = b.date.split('-').map(Number);
    return (ay - by) || (am - bm) || (ad - bd);
};
```
