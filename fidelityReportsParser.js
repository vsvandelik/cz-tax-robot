/**
 * @typedef Lot
 * @property {string} date The string representation of the date when the Lot was bought/received
 * @property {number} quantity The amount of shares in the Lot
 * @property {number} price The price per share
 * @property {number} amount The total price/value of the Lot
 */

/**
 * @typedef ReportSummary
 * @property {string} period The string representation of the period of the current ReportSummary
 * @property {{ received: number; list: Array<Lot> }} stocks Information about the stocks received 
 * @property {{ received: number; taxesPaid: number }} dividends Information about the stocks received
 * @property {{ bought: number; list: Array<Lot> }} espp Information about the stocks bought 
 */

const path = require('path');
const fs = require('fs');

const { getLinesFromPdfAsync } = require('./utils');

/**
 * Extract the meaningful tax information (stock vests, dividends and ESPP purchases) from the raw,
 * line-by-line text of a single Fidelity PDF report.
 *
 * Handles both the annual "YEAR-END INVESTMENT REPORT" layout and the quarterly brokerage
 * statement layout. Monetary fields that are genuinely absent are kept as `undefined` (never
 * collapsed to 0) so downstream translation/validation can distinguish "unavailable" from an
 * explicit zero and reject incomplete ESPP data instead of silently emitting it.
 *
 * @param {string[]} fidelityReportLines The report's text content split into individual lines.
 * @return {ReportSummary & { periodIsWholeYear?: boolean }} The extracted report summary.
 */
const extractMeaningfulInformation = fidelityReportLines => {
    // Strip currency symbols and every thousands separator, and interpret Fidelity's
    // parenthesized negatives ("(1,234.56)" === -1234.56). Returns NaN for anything non-numeric
    // so lossy callers (nextFloat) can fall back to 0 while strict callers detect the failure.
    const tofloat = value => {
        if (value === undefined || value === null) {
            return NaN;
        }

        let text = String(value).trim().replace(/\$/g, '').replace(/,/g, '');

        let negative = false;
        if (/^\(.*\)$/.test(text)) {
            negative = true;
            text = text.slice(1, -1);
        }

        const parsed = parseFloat(text);
        return negative ? -parsed : parsed;
    };

    // Negate a numeric amount (Fidelity records cash outflows as negatives that we surface as
    // positive income). Non-numeric inputs — e.g. `undefined` from a strict read of a missing
    // field — pass through unchanged so "unavailable" stays distinct from zero. An explicit 0 is
    // returned as +0 (never -0) so strict equality checks (bought === 0) and equality assertions
    // behave intuitively.
    const negate = number => typeof number === 'number' ? (number === 0 ? 0 : -number) : number;

    // Shared stub for a field/section that cannot be located. Kept as a single object so a
    // missing lookup can be returned immediately without ever wrapping reads to the document head.
    const missingLocation = {
        exists: () => false,
        next: () => undefined,
        nextString: () => '',
        nextFloat: () => 0,
        // Strict read path: distinguishes a genuinely missing field from a parsed zero.
        nextFloatStrict: () => undefined
    };

    const getLocation = (field, section, delta = 0) => {
        let offset;
        if (section !== undefined) {
            const sectionIndex = fidelityReportLines.indexOf(section);
            // A named section that isn't present must resolve to the missing stub immediately.
            // Falling back to the document head (offset 0) or a negative slice index would let
            // reads wrap around and fabricate matches from unrelated lines.
            if (sectionIndex < 0) {
                return missingLocation;
            }
            offset = sectionIndex;
        } else {
            offset = delta || 0;
        }

        const subArray = fidelityReportLines.slice(offset);
        const subArrayIndex = subArray.indexOf(field);

        if (subArrayIndex < 0) {
            return missingLocation;
        }

        return {
            exists: () => true,
            next: () => getLocation(field, undefined, subArrayIndex + offset + 1),
            nextString: n => fidelityReportLines[offset + subArrayIndex + n],
            nextFloat: (n = 1) => tofloat(fidelityReportLines[offset + subArrayIndex + n]) || 0,
            // Strict read path: returns undefined for a missing or non-numeric value instead of
            // silently collapsing it to 0. Callers that must not confuse "unavailable" with
            // "explicitly zero" (e.g. ESPP gain/bought amounts) should use this instead of nextFloat.
            nextFloatStrict: (n = 1) => {
                const raw = fidelityReportLines[offset + subArrayIndex + n];
                if (raw === undefined) {
                    return undefined;
                }
                const parsed = tofloat(raw);
                return Number.isNaN(parsed) ? undefined : parsed;
            },
        };
    }
        
    if (fidelityReportLines[0].indexOf('YEAR-END INVESTMENT REPORT') >= 0) {
        const dividendsAndStockIncome = getLocation('Total Investment Activity').nextFloat();
        const dividendsIncome = getLocation('Dividends').nextFloat();

        // this is a yearly report
        return {
            periodIsWholeYear: true,
            period: fidelityReportLines[1],
            stocks: {
                received: tofloat((dividendsAndStockIncome - dividendsIncome).toFixed(2))
            },
            dividends: {
                received: dividendsIncome,
                taxesPaid: negate(getLocation('Taxes Withheld').nextFloat())
            },
            espp: {
                // Strict parsing: a missing/non-numeric "Securities Bought" value must stay
                // undefined so it is not confused with a genuine zero (no ESPP purchases).
                bought: negate(getLocation('Securities Bought').nextFloatStrict())
            }
        }
    }

    // Fidelity removed the Core Account Cash Flow table from statements beginning in October 2023
    const oldForm = getLocation('Core Account and Credit Balance Cash Flow').exists()
            
    const totalSecuritiesBought = getLocation('Total Securities Bought');
    // Strict parse with a fallback offset (statement layouts vary): keep the value undefined when
    // neither offset yields a number, so an unavailable amount stays distinct from a genuine zero.
    const esppIncome = negate(totalSecuritiesBought.nextFloatStrict(2) ?? totalSecuritiesBought.nextFloatStrict(3));
    const specialStockVests = getLocation('Securities Transferred In').nextFloat(1);
    // Use a safe zero purely for the internal stock-vest subtraction; reportSummary.espp.bought
    // below keeps `esppIncome` (possibly undefined) so it stays distinguishable from 0.
    const esppIncomeForVests = esppIncome === undefined ? 0 : esppIncome;
    const regularStockVests = getLocation('Other Activity In', 'Core Account and Credit Balance Cash Flow').nextFloat() - esppIncomeForVests;

    const reportYear = fidelityReportLines[1].substr(-4);
    const reportSummary = {
        period: fidelityReportLines[1],
        stocks: {
            received: specialStockVests + regularStockVests
        },
        dividends: {
            date: fidelityReportLines[1].split(' - ')[1],
            // Read gross dividend from "Dividends" section (value 2 positions before label)
            // This is the taxable amount before withholding, which gets reinvested
            received: getLocation('Dividends').nextFloat(-2),
            taxesPaid: negate(getLocation('Total Federal Taxes Withheld').nextFloat())
        },
        espp: {
            bought: esppIncome
        }
    }

    // Detect the summary by its own section/entry, not solely by a truthy cash-flow total, so a
    // present "Employee Stock Purchase Summary" is never silently skipped because "Total
    // Securities Bought" failed to parse. Parse EVERY "Employee Purchase" occurrence (mirroring
    // the stock-vest loop below) so multiple purchases in one statement are not dropped.
    let esppPurchase = getLocation('Employee Purchase', 'Employee Stock Purchase Summary');

    while (esppPurchase.exists()) {
        const { nextString, nextFloatStrict } = esppPurchase;

        const rawDate = nextString(1);
        const date = typeof rawDate === 'string' ? rawDate.trim() : undefined;
        // Strict reads for all required purchase fields: a missing/non-numeric value yields
        // undefined instead of a lossy 0 or a thrown TypeError.
        const price = nextFloatStrict(2);
        const quantity = nextFloatStrict(4);
        // Strict parsing: a missing/non-numeric gain must stay undefined, never collapse to 0.
        let gainFromPurchase = nextFloatStrict(5);

        const hasRequiredFields = !!date
            && typeof price === 'number'
            && typeof quantity === 'number';

        // If any required field is missing/non-numeric, keep the entry but force the gain to
        // undefined so validateEsppGains rejects it before workbook output — never throw or emit
        // NaN, and never silently drop the purchase.
        if (!hasRequiredFields) {
            gainFromPurchase = undefined;
        }

        reportSummary.espp.list = reportSummary.espp.list || [];
        reportSummary.espp.list.push({
            date,
            amount: hasRequiredFields ? quantity * price : undefined,
            quantity,
            price,
            gainFromPurchase
        });

        esppPurchase = esppPurchase.next();
    }
    
    if (specialStockVests || regularStockVests || (!oldForm && getLocation('MICROSOFT CORP SHARES DEPOSITED').exists())) {
        let location = getLocation('MICROSOFT CORP SHARES DEPOSITED');

        // Detect format version by checking for "VALUE OF TRANSACTION" text
        // Note: uses find() because the text is part of a longer line, not a standalone field
        const hasValueOfTransactionLabel = !!fidelityReportLines.find(line =>
            line.includes('VALUE OF TRANSACTION'));

        // New format (2025+): offsets shifted by -1 due to removed "VALUE OF TRANSACTION" line
        const quantityOffset = hasValueOfTransactionLabel ? 4 : 3;
        const priceOffset = hasValueOfTransactionLabel ? 5 : 4;
        const amountOffset = hasValueOfTransactionLabel ? null : 5;

        while (location.exists()) {
            const { nextString, nextFloat } = location;

            const quantity = nextFloat(quantityOffset);
            const price = nextFloat(priceOffset);
            const amount = amountOffset
                ? nextFloat(amountOffset)
                : tofloat((quantity * price).toFixed(2));

            reportSummary.stocks.list = reportSummary.stocks.list || [];
            reportSummary.stocks.list.push({
                date: nextString(-1).trim() + `/${reportYear}`,
                quantity,
                price,
                amount,
            });

            if (!oldForm) {
                reportSummary.stocks.received += amount;
            }

            location = location.next();
        }
    }

    return reportSummary;
}

const isFidelity = reportLines => {
    const fidelity = reportLines.find(e => 
        ~e.toLowerCase().indexOf('fidelity.com') ||
        ~e.toLowerCase().indexOf('fidelity stock plan services llc')
    );
    return !!fidelity;
}

/**
 * @param {string} absolutePathToReportsDirectory path to a directory containing Fidelity reports
 * @return {Promise<ReportSummary[]>}
 */
function parseFromDisk(absolutePathToReportsDirectory) {
    const getLinesFromEachReport = fs.readdirSync(absolutePathToReportsDirectory)
        .filter(fileName => fileName.toLowerCase().endsWith('.pdf'))
        .map(fileName => path.join(absolutePathToReportsDirectory, fileName))
        .map(filePath => getLinesFromPdfAsync(filePath));
      
    return Promise.all(getLinesFromEachReport)
        .then(reports => reports.filter(isFidelity))
        .then(reports => reports.map(extractMeaningfulInformation));
}

/**
 * @param {Buffer[]} buffers A list of memory buffers representing the pdf reports
 * @return {Promise<ReportSummary[]>}
 */
function parseFromMemory(buffers) {
    const getLinesFromEachReport = buffers.map(buffer => getLinesFromPdfAsync(buffer));
    
    return Promise.all(getLinesFromEachReport)
        .then(reports => reports.filter(isFidelity))
        .then(reports => reports.map(extractMeaningfulInformation));
}

module.exports = {
    parseFromDisk,
    parseFromMemory,
    extractMeaningfulInformation
}