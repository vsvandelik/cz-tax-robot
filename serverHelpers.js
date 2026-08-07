const { INVALID_ESPP_GAIN } = require('./esppGainValidator');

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
// were and the failure is recorded separately as excelError, so a failed retry never costs the
// user a workbook they already had.
function generateAndStoreExcel(report, filtered, generateExcel) {
    let excel;

    try {
        excel = generateExcel(filtered);
    } catch (e) {
        report.output.excelError = e.message;
        throw e;
    }

    report.output.excelSelected = filtered;
    report.output.excel = excel;
    report.output.excelError = null;

    return excel;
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
    const message = error
        ? error.message
        : 'Unexpected error generating Excel';
    return res.status(status).json({ error: message });
}

module.exports = {
    getFoundYears,
    getESPPCount,
    getYearFromDate,
    filterByYears,
    sendExcelGenerationError,
    generateAndStoreExcel,
    buildJsonOutput,
    resolveXlsxResponse,
};
