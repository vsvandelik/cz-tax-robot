const normalizeDate = dateAsString => {
    if (!dateAsString) {
        return;
    }

    const padded = n => n.toString().padStart(2, '0');

    try {
        if (dateAsString.includes(' - ')) {
            return dateAsString
        } else if (dateAsString.length === 9) {
            const [ month, date, year ] = dateAsString.split('/');
            return `${padded(month)}-${padded(date)}-${year}`;
        } else {
            const d = new Date(dateAsString);
            // Non-date identifiers (e.g. the parser's "Unknown ESPP purchase (...)" fallback for a
            // purchase with no usable date) must pass through unchanged. Emitting "NaN-NaN-NaN"
            // would destroy the year information downstream year detection depends on.
            if (Number.isNaN(d.getTime())) {
                return dateAsString;
            }
            return `${padded(d.getMonth()+1)}-${padded(d.getDate())}-${d.getFullYear()}`
        }
    } catch (_) {
        return dateAsString;
    }
}

const translateFidelityReports = entries => {
    const containsYearlyReport = entries.some(e => e.periodIsWholeYear);

    if (containsYearlyReport && entries.length === 1) {
        const [ yearlyReport ] = entries;
        // A strict numeric zero means no ESPP activity occurred. Anything else — a positive
        // amount, or an unavailable/non-numeric value from a missing "Securities Bought" line —
        // must still surface an ESPP entry (with an unavailable gain) so validation can reject it
        // instead of the purchase being silently dropped.
        const esppStocks = yearlyReport.espp.bought === 0
            ? []
            : [{
                date: yearlyReport.period,
                amount: 1,
                pricePerUnit: yearlyReport.espp.bought,
                price: yearlyReport.espp.bought,
                gainFromPurchase: undefined,
                source: 'Fidelity',
                // An unavailable amount is malformed ESPP data, so it carries the same marker as
                // the parser's malformed quarterly entries: year filtering keeps it alive until
                // validation rejects it, and it is not offered as a readable purchase/year.
                ...(typeof yearlyReport.espp.bought === 'number' ? {} : { invalidEsppData: true }),
            }];

        return {
            stocks: [{
                date: yearlyReport.period,
                amount: 1,
                pricePerUnit: yearlyReport.stocks.received,
                price: yearlyReport.stocks.received,
                source: 'Fidelity',
            }],
            dividends: [{
                date: yearlyReport.period,
                amount: yearlyReport.dividends.received,
                tax: yearlyReport.dividends.taxesPaid,
                source: 'Fidelity',
            }],
            esppStocks,
        };
    }

    entries = entries.filter(e => !e.periodIsWholeYear);
    const stocks = entries
        .reduce((acc, e) => [
            ...acc, 
            ...(e.stocks.list || []).map(i => ({
                date: normalizeDate(i.date),
                amount: i.quantity,
                pricePerUnit: i.price,
                price: i.amount,
                source: 'Fidelity',
            }))], []);

    const dividends = entries
        .filter(e => e.dividends.received || e.dividends.taxesPaid)
        .map(e => ({
            date: normalizeDate(e.dividends.date),
            amount: e.dividends.received,                            
            tax: e.dividends.taxesPaid,
            source: 'Fidelity',
        }))

    const esppStocks = entries
        .reduce((acc, e) => [
            ...acc,
            ...(e.espp.list || []).map(i => ({
                date: normalizeDate(i.date),
                amount: i.quantity,
                pricePerUnit: i.price,
                price: i.amount,
                gainFromPurchase: i.gainFromPurchase,
                source: 'Fidelity',
                // Carry the parser's malformed-data marker forward: year filtering must keep such
                // an entry so validation can reject it instead of it silently disappearing when
                // its fallback date names another year (or no year at all).
                ...(i.invalidEsppData ? { invalidEsppData: true } : {}),
            }))
        ], []);

    return { stocks, dividends, esppStocks };
};

module.exports = {
    translateFidelityReports
}