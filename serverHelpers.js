const { INVALID_ESPP_GAIN } = require('./esppGainValidator');

function getYearFromDate(dateStr) {
    const match = dateStr.match(/(\d{4})/);
    return match ? match[1] : null;
}

function getESPPCount(excelRaw, selectedYears) {
    return excelRaw.esppStocks.reduce((acc, esppEntry) => {
        const year = getYearFromDate(esppEntry.date);
        return acc + (selectedYears.includes(year) ? 1 : 0);
    }, 0);
}

function getFoundYears(excelRaw) {
    const years = new Set();
    [excelRaw.stocks, excelRaw.dividends, excelRaw.esppStocks].forEach(entries => {
        entries.forEach(entry => {
            const match = entry.date.match(/(\d{4})/);
            if (match) {
                years.add(match[1]);
            }
        });
    });
    if (excelRaw.coi && excelRaw.coi.year) {
        years.add(excelRaw.coi.year);
    }
    if (excelRaw.crypto && excelRaw.crypto.transactions) {
        excelRaw.crypto.transactions.forEach(t => {
            const match = t.dateSold.match(/(\d{4})/);
            if (match) years.add(match[1]);
        });
    }
    if (excelRaw.crypto && excelRaw.crypto.incomeTransactions) {
        excelRaw.crypto.incomeTransactions.forEach(t => {
            const match = t.date.match(/(\d{4})/);
            if (match) years.add(match[1]);
        });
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
            if (entry && entry.invalidEsppData) {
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
            transactions: excelRaw.crypto.transactions.filter(t => {
                const match = t.dateSold.match(/(\d{4})/);
                return match && selectedYears.includes(match[1]);
            }),
            incomeTransactions: excelRaw.crypto.incomeTransactions
                ? excelRaw.crypto.incomeTransactions.filter(t => {
                    const match = t.date.match(/(\d{4})/);
                    return match && selectedYears.includes(match[1]);
                })
                : [],
        } : null,
    };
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
    filterByYears,
    sendExcelGenerationError,
};
