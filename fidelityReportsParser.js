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
 * statement layout. Monetary fields whose label is present but whose value is missing/non-numeric
 * are kept as `undefined` (never collapsed to 0) so downstream translation/validation can
 * distinguish "unavailable" from an explicit zero and reject incomplete ESPP data instead of
 * silently emitting it. A label that is absent altogether from a year-end report documents an
 * account without that activity and is reported as a genuine 0.
 *
 * Quarterly "Employee Purchase" blocks are read as contiguous fixed-size blocks starting at the
 * "Employee Stock Purchase Summary" section, so unrelated occurrences of the same label elsewhere
 * in the statement are never absorbed. A block without a usable date is still emitted, under a
 * stable `Unknown ESPP purchase (<period>)` identifier and with an undefined gain, so it reaches
 * validation instead of being dropped or crashing date handling.
 *
 * @param {string[]} fidelityReportLines The report's text content split into individual lines.
 * @return {ReportSummary & { periodIsWholeYear?: boolean }} The extracted report summary.
 */
const extractMeaningfulInformation = fidelityReportLines => {
    // Matches a complete numeric literal only: optional sign, then digits with an optional
    // fractional part or a leading-dot decimal. Anchoring both ends is what makes parsing strict —
    // parseFloat alone would happily accept trailing junk such as "12abc" or "1,234.56 USD".
    const NUMERIC_LITERAL = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/;

    // Strip currency symbols and every thousands separator, and interpret Fidelity's
    // parenthesized negatives ("(1,234.56)" === -1234.56). Returns NaN for anything that is not a
    // complete numeric literal, so lossy callers (nextFloat) can fall back to 0 while strict
    // callers detect the failure.
    const tofloat = value => {
        if (value === undefined || value === null) {
            return NaN;
        }

        let text = String(value).trim().replace(/\$/g, '').replace(/,/g, '');

        let negative = false;
        if (/^\(.*\)$/.test(text)) {
            negative = true;
            text = text.slice(1, -1).trim();
        }

        if (!NUMERIC_LITERAL.test(text)) {
            return NaN;
        }

        const parsed = parseFloat(text);
        return negative ? -parsed : parsed;
    };

    // Round to two decimals through the same string round-trip used by the stock-vest path so
    // derived amounts never leak IEEE-754 noise (11.18 * 12.35 === 138.07299999999998).
    const roundToCents = number => tofloat(number.toFixed(2));

    // Absolute-index strict read: returns undefined for an out-of-bounds or non-numeric line
    // instead of collapsing it to 0.
    const readFloatStrictAt = index => {
        const raw = fidelityReportLines[index];
        if (raw === undefined) {
            return undefined;
        }
        const parsed = tofloat(raw);
        return Number.isNaN(parsed) ? undefined : parsed;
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
            nextFloatStrict: (n = 1) => readFloatStrictAt(offset + subArrayIndex + n),
        };
    }
        
    if (fidelityReportLines[0].indexOf('YEAR-END INVESTMENT REPORT') >= 0) {
        const dividendsAndStockIncome = getLocation('Total Investment Activity').nextFloat();
        const dividendsIncome = getLocation('Dividends').nextFloat();
        const securitiesBought = getLocation('Securities Bought');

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
                // A year-end report that never mentions "Securities Bought" documents an account
                // without ESPP activity, so a hard 0 is correct. When the label IS present but its
                // value is missing/non-numeric, strict parsing keeps it undefined so it is not
                // confused with a genuine zero and strict validation can reject it.
                bought: securitiesBought.exists()
                    ? negate(securitiesBought.nextFloatStrict())
                    : 0
            }
        }
    }

    // Fidelity removed the Core Account Cash Flow table from statements beginning in October 2023
    const oldForm = getLocation('Core Account and Credit Balance Cash Flow').exists()
            
    const totalSecuritiesBought = getLocation('Total Securities Bought');
    // Statement layouts vary: the amount normally sits at offset 2, but some layouts place a zero
    // placeholder there and the real amount at offset 3. Preserve that fall-through while keeping
    // "unavailable" distinct from "explicitly zero":
    //   - offset 2 non-zero               -> use offset 2
    //   - offset 2 zero/NA, offset 3 ok   -> use offset 3
    //   - offset 2 zero, offset 3 NA      -> keep zero
    //   - offset 2 NA, offset 3 NA        -> keep undefined
    const boughtAtOffset2 = totalSecuritiesBought.nextFloatStrict(2);
    const boughtAtOffset3 = totalSecuritiesBought.nextFloatStrict(3);
    const rawEsppIncome = boughtAtOffset2 === undefined || boughtAtOffset2 === 0
        ? (boughtAtOffset3 !== undefined ? boughtAtOffset3 : boughtAtOffset2)
        : boughtAtOffset2;
    const esppIncome = negate(rawEsppIncome);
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
    // Securities Bought" failed to parse. Every purchase is laid out as a fixed-size block, so
    // scanning walks contiguous blocks from the first one instead of searching the whole document:
    // an unbounded search would happily absorb an unrelated "Employee Purchase" line printed in a
    // later section (e.g. the transaction detail table).
    const ESPP_BLOCK_LENGTH = 6;
    const ESPP_PURCHASE_LABEL = 'Employee Purchase';
    // The first purchase row follows the section heading directly, at most behind the summary's
    // column-header row. Bounding the search to that header window stops a summary section that
    // lists no purchase rows from reaching forward and fabricating a lot out of an unrelated
    // "Employee Purchase" line printed further down the statement.
    const ESPP_HEADER_WINDOW = 12;
    const esppSummaryIndex = fidelityReportLines.indexOf('Employee Stock Purchase Summary');
    const firstPurchaseOffset = esppSummaryIndex < 0
        ? -1
        : fidelityReportLines
            .slice(esppSummaryIndex, esppSummaryIndex + ESPP_HEADER_WINDOW)
            .indexOf(ESPP_PURCHASE_LABEL);
    let purchaseIndex = firstPurchaseOffset < 0 ? -1 : esppSummaryIndex + firstPurchaseOffset;

    while (purchaseIndex >= 0) {
        const rawDate = fidelityReportLines[purchaseIndex + 1];
        const date = typeof rawDate === 'string' ? rawDate.trim() : undefined;
        // Strict reads for all required purchase fields: a missing/non-numeric value yields
        // undefined instead of a lossy 0 or a thrown TypeError.
        const price = readFloatStrictAt(purchaseIndex + 2);
        const quantity = readFloatStrictAt(purchaseIndex + 4);
        // Strict parsing: a missing/non-numeric gain must stay undefined, never collapse to 0.
        let gainFromPurchase = readFloatStrictAt(purchaseIndex + 5);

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
            // A purchase without a usable date still has to reach validation, so it gets a stable
            // period-bearing identifier. Downstream year detection (getFoundYears/filterByYears)
            // and the error message both rely on this being a non-empty string.
            date: date || `Unknown ESPP purchase (${fidelityReportLines[1]})`,
            amount: hasRequiredFields ? roundToCents(quantity * price) : undefined,
            quantity,
            price,
            gainFromPurchase
        });

        // Continue only while the next expected block position is another purchase block.
        const nextPurchaseIndex = purchaseIndex + ESPP_BLOCK_LENGTH;
        purchaseIndex = fidelityReportLines[nextPurchaseIndex] === ESPP_PURCHASE_LABEL
            ? nextPurchaseIndex
            : -1;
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