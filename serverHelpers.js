const { INVALID_ESPP_GAIN } = require('./esppGainValidator');

const DEFAULT_EXCEL_GENERATION_ERROR_MESSAGE = 'Unexpected error generating Excel';

// Single source of truth for turning a thrown/rejected value into a user-facing message. Used by
// both recordExcelGenerationFailure and sendExcelGenerationError so a retry failure and a direct
// generation failure always agree on the fallback text for a null error, a thrown string, or an
// object without a usable non-empty string .message.
function getExcelGenerationErrorMessage(error) {
    return error && typeof error.message === 'string' && error.message.trim() !== ''
        ? error.message
        : DEFAULT_EXCEL_GENERATION_ERROR_MESSAGE;
}

// The only place a year is derived from a date-like value. Entries can reach these helpers
// without a usable date (a parser fallback identifier, a partially built raw object, an upstream
// gap), so anything that is not a string yields null instead of throwing: one unreadable row must
// never abort year detection or filtering for the whole upload.
function getYearFromDate(dateStr) {
    if (typeof dateStr !== 'string') {
        return null;
    }
    const match = dateStr.match(/(\d{4})/);
    return match ? match[1] : null;
}

// An ESPP entry the parser/translator marked as malformed carries no readable purchase: its date
// is a fallback identifier (usually the statement period), so it must not drive the year choices
// offered to the user nor be counted as a purchase. It is still retained by filterByYears so
// validateEsppGains can reject it inside generate() with an actionable error.
const isMarkedInvalidEspp = entry => !!(entry && entry.invalidEsppData);

function getESPPCount(excelRaw, selectedYears) {
    return excelRaw.esppStocks.reduce((acc, esppEntry) => {
        if (isMarkedInvalidEspp(esppEntry)) {
            return acc;
        }
        const year = getYearFromDate(esppEntry.date);
        return acc + (selectedYears.includes(year) ? 1 : 0);
    }, 0);
}

function getFoundYears(excelRaw) {
    const years = new Set();
    const addYearFrom = value => {
        const year = getYearFromDate(value);
        if (year) {
            years.add(year);
        }
    };

    [excelRaw.stocks, excelRaw.dividends].forEach(entries => {
        entries.forEach(entry => addYearFrom(entry.date));
    });
    const markedEsppEntries = excelRaw.esppStocks.filter(isMarkedInvalidEspp);
    excelRaw.esppStocks
        .filter(entry => !isMarkedInvalidEspp(entry))
        .forEach(entry => addYearFrom(entry.date));
    if (excelRaw.coi && excelRaw.coi.year) {
        years.add(excelRaw.coi.year);
    }
    if (excelRaw.crypto && excelRaw.crypto.transactions) {
        excelRaw.crypto.transactions.forEach(t => addYearFrom(t.dateSold));
    }
    if (excelRaw.crypto && excelRaw.crypto.incomeTransactions) {
        excelRaw.crypto.incomeTransactions.forEach(t => addYearFrom(t.date));
    }

    // Last resort only: a marked placeholder's fallback date is not a purchase year, so it must
    // not appear alongside real years. But if it is the only thing in the upload, offering no
    // year at all would make the malformed data unreachable — the user could never start a
    // generation and see the actionable INVALID_ESPP_GAIN error.
    if (years.size === 0) {
        markedEsppEntries.forEach(entry => addYearFrom(entry.date));
    }

    return Array.from(years).sort();
}

function filterByYears(excelRaw, selectedYears) {
    const filterEntries = entries =>
        entries.filter(entry => {
            const year = getYearFromDate(entry.date);
            return selectedYears.includes(year);
        });

    // ESPP entries the parser marked as malformed must survive year filtering: their fallback
    // date carries the statement period, which can name a different year than the purchase (or no
    // year at all). Dropping them here would turn an actionable INVALID_ESPP_GAIN error into a
    // silently understated workbook. Valid entries keep filtering by year as usual.
    const filterEsppEntries = entries =>
        entries.filter(entry => {
            if (isMarkedInvalidEspp(entry)) {
                return true;
            }
            return selectedYears.includes(getYearFromDate(entry.date));
        });

    return {
        ...excelRaw,
        stocks: filterEntries(excelRaw.stocks),
        dividends: filterEntries(excelRaw.dividends),
        esppStocks: filterEsppEntries(excelRaw.esppStocks),
        coi: excelRaw.coi && selectedYears.includes(excelRaw.coi.year) ? excelRaw.coi : null,
        crypto: excelRaw.crypto ? {
            transactions: excelRaw.crypto.transactions.filter(t =>
                selectedYears.includes(getYearFromDate(t.dateSold))),
            incomeTransactions: excelRaw.crypto.incomeTransactions
                ? excelRaw.crypto.incomeTransactions.filter(t =>
                    selectedYears.includes(getYearFromDate(t.date)))
                : [],
        } : null,
    };
}

// Assigns report.output.excelSelected/excel only after the generator succeeds, and never touches
// the pristine report.output.excelRaw prepared once per upload: keeping the complete raw data
// intact is what lets a later attempt widen the year selection. If generateExcel throws (e.g. an
// invalid ESPP gain), the previously generated workbook and selection are left exactly as they
// were; this function only rethrows so the caller decides how to record the failure (see
// recordExcelGenerationFailure) — it never writes excelError itself.
function generateAndStoreExcel(report, filtered, generateExcel) {
    const excel = generateExcel(filtered);

    report.output.excelSelected = filtered;
    report.output.excel = excel;
    report.output.excelError = null;

    return excel;
}

// Single owner of what a failed generation attempt means for status.excel and excelError, used by
// both the select-years route catch and the prepare-data catch. A rejection without a usable
// string .message (e.g. a thrown string, or a bare object) falls back to a generic message rather
// than leaking "undefined" to the user. Crucially, this never touches excel/excelRaw/excelSelected
// itself: if a previously generated workbook is still usable (output.excel.write is a function), a
// failed retry must not take away a report the user could already download, so status.excel stays
// 'done' and the existing selection is left exactly as it was. Only when there is no usable
// previous workbook does the failure become fatal.
function recordExcelGenerationFailure(report, error) {
    const message = getExcelGenerationErrorMessage(error);
    report.output.excelError = message;

    const previousExcel = report.output.excel;
    const hasUsablePreviousWorkbook = !!(previousExcel && typeof previousExcel.write === 'function');
    report.status.excel = hasUsablePreviousWorkbook ? 'done' : 'failed';
}

// Which currency a tax year actually converts is decided by the data, not by which parsers ran.
// Degiro statements are already denominated in CZK and the generator copies them through without
// touching a rate, so they can never make USD relevant; crypto (Koinly FIFO) is the only
// EUR-denominated source. Deriving this per year is what keeps the workbook from demanding a rate
// it never uses — and from certifying a year whose only real currency has no usable rate.
// Everything here tolerates missing arrays, null entries and unreadable dates: one unusable row
// must never abort the requirement scan for the whole selection.
const CZK_DENOMINATED_SOURCE = 'Degiro';

function getCurrencyRequirementsForYears(filtered, selectedYears) {
    const years = Array.isArray(selectedYears) ? selectedYears : [];
    const data = filtered || {};
    const requirements = {};
    years.forEach(year => {
        requirements[year] = { needsUsd: false, needsEur: false };
    });

    const mark = (entry, dateField, currency) => {
        if (!entry) {
            return;
        }
        const year = getYearFromDate(entry[dateField]);
        if (year && requirements[year]) {
            requirements[year][currency] = true;
        }
    };

    const asArray = value => (Array.isArray(value) ? value : []);

    [data.stocks, data.dividends, data.esppStocks].forEach(entries => {
        asArray(entries).forEach(entry => {
            if (!entry || entry.source === CZK_DENOMINATED_SOURCE) {
                return;
            }
            mark(entry, 'date', 'needsUsd');
        });
    });

    const crypto = data.crypto || {};
    asArray(crypto.transactions).forEach(tx => mark(tx, 'dateSold', 'needsEur'));
    asArray(crypto.incomeTransactions).forEach(tx => mark(tx, 'date', 'needsEur'));

    return requirements;
}

// Builds the per-year exchange-rate objects the excel generator consumes, plus the user-facing
// warnings for years that cannot be converted. Rates and the GFŘ instruction that published them
// belong to the same tax year, so the instruction travels with the rates instead of being looked
// up from a separate map that can drift: the workbook cites it per year. A year without usable
// rates converts to 0 and carries no instruction — there is nothing to cite, and the workbook
// warns instead. A blank instruction is treated as absent so the workbook never cites an empty
// pokyn.
//
// `requirementsByYear` (from getCurrencyRequirementsForYears) says which currencies a year really
// converts; it travels with the rates so the generator can create only the rate rows a year uses.
// Warnings are raised only for a currency the year actually needs, so a crypto-only year is not
// declared unusable over a missing USD rate, and a Degiro/COI-only year is not warned about at
// all. A caller that supplies no requirements (or omits a selected year from them) keeps the
// previous conservative behaviour: both currencies are treated as required.
function buildExchangeRatesForYears(exchangeRatesConfig, selectedYears, requirementsByYear) {
    const rateConfig = exchangeRatesConfig || {};
    const requirements = requirementsByYear || {};
    const exchangeRatesForYears = {};
    const warnings = [];

    selectedYears.forEach(year => {
        const requirement = requirements[year];
        const needsUsd = requirement ? !!requirement.needsUsd : true;
        const needsEur = requirement ? !!requirement.needsEur : true;
        const needsConversion = needsUsd || needsEur;

        const rates = rateConfig[year];
        if (!rates) {
            exchangeRatesForYears[year] = { usdCzk: 0, eurCzk: 0, needsUsd, needsEur };
            if (needsConversion) {
                warnings.push(`No exchange rate configured for year ${year}. CZK values will be 0.`);
            }
            return;
        }

        const usdUnknown = rates.usdCzk === 'unknown';
        const eurUnknown = rates.eurCzk === 'unknown';
        const usd = usdUnknown ? 0 : rates.usdCzk;
        const eur = eurUnknown ? 0 : rates.eurCzk;
        const yearRates = { usdCzk: usd, eurCzk: eur, needsUsd, needsEur };

        const instruction = typeof rates.gfrInstruction === 'string' ? rates.gfrInstruction.trim() : '';
        if (instruction !== '') {
            yearRates.gfrInstruction = instruction;
        }

        exchangeRatesForYears[year] = yearRates;

        if ((needsUsd && usdUnknown) || (needsEur && eurUnknown)) {
            warnings.push(`Exchange rate for year ${year} is unknown. CZK values for that year will be 0. Verify the official annual unified exchange rate for that year before filing.`);
        }
    });

    return { exchangeRatesForYears, warnings };
}

// Shapes report.output for the JSON download. The workbook and the failure diagnostics are
// internal state, so they are never serialized. `excelRaw` keeps its historical meaning for
// consumers of the download: the data the workbook was built from once a year selection
// succeeded, and the pristine prepared data while the user is still choosing years.
function buildJsonOutput(output) {
    return {
        fidelity: output.fidelity,
        morganStanley: output.morganStanley,
        morganStanleyNew: output.morganStanleyNew,
        degiro: output.degiro,
        coi: output.coi,
        crypto: output.crypto,
        excelRaw: output.excelSelected !== undefined && output.excelSelected !== null
            ? output.excelSelected
            : output.excelRaw,
    };
}

// Decides what the xlsx download should answer. A report starts life with `excel: {}` and a
// failed generation leaves the previous value in place, so the presence of the field says
// nothing: only a workbook that can actually be written is downloadable. Anything else is a
// conflict (nothing generated yet) rather than a crash mid-response.
function resolveXlsxResponse(report) {
    if (!report) {
        return { type: 'not-found', status: 404, error: 'Report not found' };
    }

    const excel = report.output && report.output.excel;
    if (!excel || typeof excel.write !== 'function') {
        return { type: 'not-ready', status: 409, error: 'Report not generated yet' };
    }

    return { type: 'ready', status: 200, workbook: excel };
}

function sendExcelGenerationError(res, error) {
    const status = error && error.code === INVALID_ESPP_GAIN ? 400 : 500;
    const message = getExcelGenerationErrorMessage(error);
    return res.status(status).json({ error: message });
}

module.exports = {
    getFoundYears,
    getESPPCount,
    getYearFromDate,
    filterByYears,
    sendExcelGenerationError,
    generateAndStoreExcel,
    recordExcelGenerationFailure,
    buildJsonOutput,
    buildExchangeRatesForYears,
    getCurrencyRequirementsForYears,
    resolveXlsxResponse,
};
