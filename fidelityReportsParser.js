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
 * Quarterly "Employee Purchase" rows are located structurally: every "Employee Stock Purchase
 * Summary" heading opens a segment that ends at the next summary heading or at the nearest
 * following statement section heading known to this parser, whichever comes first, and every
 * "Employee Purchase" label inside a segment is treated as a purchase candidate. Structural
 * labels are matched after normalisation (trimmed, repeated internal whitespace collapsed,
 * case-insensitive, en/em dashes folded to `-`) so cosmetic PDF-extraction drift cannot hide a
 * heading; numeric and date values are never normalised. Harmless interleaved lines (page
 * footers, subtotals) therefore never truncate the scan, a table continued on a later page under
 * a repeated heading is still parsed, no row is parsed twice, and an occurrence of the same label
 * in a later known section is never absorbed. Each candidate's block shape is validated (a real
 * calendar M/D/YYYY date, strictly positive price and quantity, and a finite non-negative gain)
 * before it counts as a lot; a malformed candidate is kept as a rejectable entry marked
 * `invalidEsppData: true` — with a stable `Unknown ESPP purchase (<period>)` identifier when its
 * date is unusable and an undefined gain — so it reaches validation instead of being dropped or
 * fabricated into a valid lot. The empty-summary safety net is document-scoped: one such marked
 * placeholder is emitted only when no segment in the whole document produced any candidate, so a
 * continuation/totals-only repeat of the heading cannot hard-fail an otherwise valid statement.
 * Finally, the parsed lots are checked for overstatement in two independent ways: two lots
 * agreeing on date, price, quantity and gain are a duplicated read rather than two purchases,
 * and a lot sum above a positive, directly-read quarterly `espp.bought` (beyond a per-lot cents
 * tolerance) exceeds what was actually spent. Either way one extra marked rejectable entry is
 * appended so absorbed duplicates cannot silently overstate income; a lot sum *below* `bought`
 * is normal, because that total also covers non-ESPP purchases, and reconciliation is skipped
 * altogether when `bought` could only be read from the unlabelled offset-3 fallback cell
 * (`espp.boughtFromFallback`), so an uncertain read never hard-fails a readable summary. A
 * statement without any summary heading keeps the no-ESPP behaviour even when "Total Securities
 * Bought" is non-zero, because that total also covers non-ESPP purchases and is not by itself
 * evidence of an employee stock purchase.
 *
 * @internal Exported for unit testing and for the parser's own `parseFrom*` entry points; not
 * part of the public API surface.
 * @param {string[]} fidelityReportLines The report's text content split into individual lines.
 * @return {ReportSummary & { periodIsWholeYear?: boolean }} The extracted report summary.
 */
const extractMeaningfulInformation = fidelityReportLines => {
    // Matches a complete numeric literal only: optional sign, then digits with an optional
    // fractional part or a leading-dot decimal. Anchoring both ends is what makes parsing strict —
    // parseFloat alone would happily accept trailing junk such as "12abc" or "1,234.56 USD".
    const NUMERIC_LITERAL = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/;

    // Statements footnote individual figures with typographic markers ("1,234.56*", "12.35†").
    // The marker annotates the number rather than making the line unreadable, so it is stripped
    // before parsing. Only these markers are tolerated: trailing words, letters and currency
    // codes stay rejected by the strict reader, because those indicate a genuinely misread line.
    const FOOTNOTE_MARKERS = /[*\u2020\u2021\u00a7\u00b9\u00b2\u00b3\u2070-\u207f]+$/;

    // Strip currency symbols and every thousands separator, and interpret Fidelity's
    // parenthesized negatives ("(1,234.56)" === -1234.56). Returns undefined only for a missing
    // input; how the remaining text is interpreted is left to the strict/lenient readers.
    const stripNumericDecoration = value => {
        if (value === undefined || value === null) {
            return undefined;
        }

        let text = String(value).trim().replace(/\$/g, '').replace(/,/g, '');
        // Strip the footnote marker before the parenthesis check so "(1,234.56)*" is still
        // recognised as a parenthesized negative.
        text = text.replace(FOOTNOTE_MARKERS, '').trim();

        let negative = false;
        if (/^\(.*\)$/.test(text)) {
            negative = true;
            text = text.slice(1, -1).trim();
        }

        return { text, negative };
    };

    // Strict read: NaN unless the whole value is a numeric literal, so callers can tell
    // "unavailable/garbage" apart from an explicit zero. Used for every ESPP field.
    const tofloatStrict = value => {
        const decorated = stripNumericDecoration(value);
        if (!decorated || !NUMERIC_LITERAL.test(decorated.text)) {
            return NaN;
        }

        const parsed = parseFloat(decorated.text);
        return decorated.negative ? -parsed : parsed;
    };

    // Lenient read: the historical parseFloat prefix behaviour, kept for the legacy (non-ESPP)
    // fields whose statement values may carry trailing annotations such as "1,000.00*" or a
    // trailing currency code. It still strips every thousands separator and honours parenthesized
    // negatives, which the original single-comma replace did not.
    const tofloatLenient = value => {
        const decorated = stripNumericDecoration(value);
        if (!decorated) {
            return NaN;
        }

        const parsed = parseFloat(decorated.text);
        if (Number.isNaN(parsed)) {
            return NaN;
        }

        return decorated.negative ? -parsed : parsed;
    };

    // Round to two decimals through the same string round-trip used by the stock-vest path so
    // derived amounts never leak IEEE-754 noise (11.18 * 12.35 === 138.07299999999998).
    const roundToCents = number => tofloatStrict(number.toFixed(2));

    // Absolute-index strict read: returns undefined for an out-of-bounds or non-numeric line
    // instead of collapsing it to 0.
    const readFloatStrictAt = index => {
        const raw = fidelityReportLines[index];
        if (raw === undefined) {
            return undefined;
        }
        const parsed = tofloatStrict(raw);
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
            // Lenient legacy read: prefix-parses and collapses anything unreadable to 0. Kept for
            // the non-ESPP fields that have always been read this way.
            nextFloat: (n = 1) => tofloatLenient(fidelityReportLines[offset + subArrayIndex + n]) || 0,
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
                received: roundToCents(dividendsAndStockIncome - dividendsIncome)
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
    // "unavailable" distinct from "explicitly zero" — and while remembering that the offset-3
    // read is a guess about an unlabelled cell:
    //   - offset 2 non-zero                        -> use offset 2
    //   - offset 2 zero/NA, offset 3 negative      -> use offset 3, marked as a fallback read
    //   - offset 2 zero/NA, offset 3 not negative  -> keep offset 2 (zero or undefined)
    // Only a negative offset-3 value is adopted: "Total Securities Bought" is a cash outflow, so
    // a positive number in that cell belongs to some other column (a share count, a market
    // value). Adopting it would flip into a negative `espp.bought` and, through the subtraction
    // below, inflate stock vest income by the same amount.
    const boughtAtOffset2 = totalSecuritiesBought.nextFloatStrict(2);
    const boughtAtOffset3 = totalSecuritiesBought.nextFloatStrict(3);
    const offset3IsCashOutflow = typeof boughtAtOffset3 === 'number'
        && Number.isFinite(boughtAtOffset3)
        && boughtAtOffset3 < 0;
    const boughtFromFallback = (boughtAtOffset2 === undefined || boughtAtOffset2 === 0)
        && offset3IsCashOutflow;
    const rawEsppIncome = boughtFromFallback ? boughtAtOffset3 : boughtAtOffset2;
    const esppIncome = negate(rawEsppIncome);
    const specialStockVests = getLocation('Securities Transferred In').nextFloat(1);
    // Use a safe zero purely for the internal stock-vest subtraction; reportSummary.espp.bought
    // below keeps `esppIncome` (possibly undefined) so it stays distinguishable from 0.
    const esppIncomeForVests = esppIncome === undefined ? 0 : esppIncome;
    const regularStockVests = getLocation('Other Activity In', 'Core Account and Credit Balance Cash Flow').nextFloat() - esppIncomeForVests;

    const reportYear = fidelityReportLines[1].substr(-4);
    // A statement period is printed as "<start> - <end>" with any of the ASCII hyphen and the
    // Unicode dash characters PDFs substitute for it. The separator is only recognised when it is
    // surrounded by whitespace, so a date that contains a hyphen itself ("2025-03-31") is never
    // split apart. When no separator is recognised the whole period string is kept: it is the
    // only date information the dividend entry has, and dropping it to `undefined` would leave
    // the dividend undated downstream.
    const PERIOD_SEPARATOR = /\s[-\u2010-\u2015\u2212]\s/;
    const getPeriodEndDate = period => {
        if (typeof period !== 'string') {
            return period;
        }
        const parts = period.split(PERIOD_SEPARATOR);
        return (parts.length > 1 ? parts[parts.length - 1] : period).trim();
    };

    const reportSummary = {
        period: fidelityReportLines[1],
        stocks: {
            received: specialStockVests + regularStockVests
        },
        dividends: {
            date: getPeriodEndDate(fidelityReportLines[1]),
            // Read gross dividend from "Dividends" section (value 2 positions before label)
            // This is the taxable amount before withholding, which gets reinvested
            received: getLocation('Dividends').nextFloat(-2),
            taxesPaid: negate(getLocation('Total Federal Taxes Withheld').nextFloat())
        },
        espp: {
            bought: esppIncome,
            // Provenance of `bought`: true when it could only be read from the unlabelled
            // offset-3 cell. Consumers that would penalise the user for a mismatch (the
            // reconciliation below) must not treat such a guess as ground truth.
            boughtFromFallback,
        }
    }

    // The Employee Stock Purchase Summary is delimited structurally rather than by heuristics.
    // The heading can appear several times in one statement (Fidelity repeats it when the table
    // continues on the next page), so every occurrence opens its own segment: it starts right
    // after that heading and ends at whichever comes first — the next summary heading or the
    // nearest following statement section heading this parser knows about. Segments are therefore
    // disjoint and ordered, so no purchase is parsed twice and none from a later page is lost.
    // Every "Employee Purchase" label inside a segment is a purchase candidate, so harmless
    // interleaved lines (page footers, subtotals, continuation markers) between rows cannot
    // truncate the scan, while an unrelated occurrence of the same label printed in a later known
    // section stays out of reach. The boundary list holds only section labels evidenced by real
    // statements (matched through `normalizeLabel`, so spacing/case/dash drift still matches);
    // extend it when another section is confirmed to print between the summary and a later
    // "Employee Purchase".
    const ESPP_SUMMARY_HEADING = 'Employee Stock Purchase Summary';
    const ESPP_PURCHASE_LABEL = 'Employee Purchase';
    const STATEMENT_SECTION_HEADINGS = [
        'Total Investment Activity',
        'Core Account and Credit Balance Cash Flow',
        'Account Activity - Securities Bought and Sold',
    ];

    // Structural labels are compared through this normalisation so cosmetic PDF-extraction drift
    // (trailing/leading spaces, doubled internal spaces or non-breaking spaces, capitalisation,
    // en/em dashes instead of a hyphen) cannot hide a heading and silently change the boundaries
    // of an ESPP segment. It is deliberately applied only to labels — never to the date/price/
    // quantity/gain values, which stay untouched for strict numeric and date parsing.
    const normalizeLabel = value => (typeof value === 'string' ? value : '')
        .replace(/[\u2010-\u2015\u2212]/g, '-')
        .trim()
        .replace(/\s+/g, ' ')
        .toLowerCase();

    const normalizedLines = fidelityReportLines.map(normalizeLabel);
    const NORMALIZED_SUMMARY_HEADING = normalizeLabel(ESPP_SUMMARY_HEADING);
    const NORMALIZED_PURCHASE_LABEL = normalizeLabel(ESPP_PURCHASE_LABEL);
    const NORMALIZED_SECTION_HEADINGS = STATEMENT_SECTION_HEADINGS.map(normalizeLabel);

    // Fidelity prints purchase dates as MM/DD/YYYY, occasionally without zero padding on the
    // month/day. A value in any other shape is not a purchase date, so the surrounding block is
    // not a real lot and must not be turned into one.
    const PURCHASE_DATE = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/;

    // The shape alone is not enough: "02/30/2025" and "13/01/2025" match the pattern but are not
    // real calendar dates, so the block they head is misread text rather than a purchase row.
    const isRealPurchaseDate = date => {
        const match = PURCHASE_DATE.exec(date);
        if (!match) {
            return false;
        }

        const month = Number(match[1]);
        const day = Number(match[2]);
        const year = Number(match[3]);
        if (month < 1 || month > 12 || day < 1) {
            return false;
        }

        // Day 0 of the following month is the last day of this month, so this covers both the
        // 30/31-day split and February in leap years.
        const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate();
        return day <= daysInMonth;
    };
    // Stable identifier for an entry whose own date is unusable. Downstream year detection
    // (getFoundYears/filterByYears) and the validation error message both rely on this being a
    // non-empty, period-bearing string.
    const unknownPurchaseDate = `Unknown ESPP purchase (${fidelityReportLines[1]})`;

    // An entry that carries no usable numbers. `invalidEsppData` marks it as parser-detected
    // malformed ESPP data so year filtering keeps it alive until validateEsppGains can reject it
    // with an actionable error — its fallback date may point at a different year than the one the
    // user selected, or at no year at all.
    const rejectableEsppEntry = (date = unknownPurchaseDate) => ({
        date,
        amount: undefined,
        quantity: undefined,
        price: undefined,
        gainFromPurchase: undefined,
        invalidEsppData: true,
    });

    const esppSummaryIndexes = [];
    normalizedLines.forEach((line, index) => {
        if (line === NORMALIZED_SUMMARY_HEADING) {
            esppSummaryIndexes.push(index);
        }
    });

    // Validate the block shape before trusting a candidate: a malformed one is preserved as a
    // rejectable, explicitly marked entry (undefined gain, undefined amount) instead of being
    // dropped, and is never promoted into a valid lot built out of unrelated text. Reads are
    // clamped to the candidate's own segment so a truncated row at a segment edge can never pull
    // values out of the following section.
    const readPurchaseBlockAt = (index, segmentEnd) => {
        const readInSegment = offset => (index + offset < segmentEnd
            ? fidelityReportLines[index + offset]
            : undefined);
        const readFloatInSegment = offset => {
            const raw = readInSegment(offset);
            if (raw === undefined) {
                return undefined;
            }
            const parsed = tofloatStrict(raw);
            return Number.isNaN(parsed) ? undefined : parsed;
        };

        const rawDate = readInSegment(1);
        const date = typeof rawDate === 'string' ? rawDate.trim() : '';
        const hasValidDate = isRealPurchaseDate(date);
        const price = readFloatInSegment(2);
        const quantity = readFloatInSegment(4);
        const gainFromPurchase = readFloatInSegment(5);

        // A real lot has a real calendar purchase date, a strictly positive price and quantity,
        // and a finite, non-negative gain. Anything else (a zero/negative price or quantity, a
        // negative or unreadable gain) is misread text or implausible data, never a purchase that
        // may be reported as employment income. An explicit zero gain stays valid.
        const isValidLot = hasValidDate
            && typeof price === 'number' && price > 0
            && typeof quantity === 'number' && quantity > 0
            && typeof gainFromPurchase === 'number'
            && Number.isFinite(gainFromPurchase)
            && gainFromPurchase >= 0;

        if (!isValidLot) {
            // A missing/non-numeric required field must never collapse to 0 or fabricate a lot;
            // the entry stays rejectable and marked, keeping a usable date when it had one.
            return rejectableEsppEntry(hasValidDate ? date : unknownPurchaseDate);
        }

        return {
            date,
            amount: roundToCents(quantity * price),
            quantity,
            price,
            // A missing/non-numeric gain must stay undefined, never collapse to 0.
            gainFromPurchase,
        };
    };

    // Each summary segment contributes its own entries. The empty-summary safety net is
    // document-scoped rather than per-segment: Fidelity repeats the heading for continuation and
    // totals-only pages, so a repeat that lists no candidate documents nothing new and must not
    // hard-fail a statement whose other segments parsed fine. Only when NO segment in the whole
    // document yields a candidate is one rejectable placeholder emitted, so the pipeline fails
    // with an actionable INVALID_ESPP_GAIN instead of silently generating an understated
    // workbook. A statement with no summary heading keeps the no-ESPP behaviour, even when
    // "Total Securities Bought" is non-zero — that total also covers non-ESPP purchases and is
    // not by itself evidence of an employee stock purchase.
    const esppEntries = esppSummaryIndexes.reduce((entries, summaryIndex, position) => {
        const rangeStart = summaryIndex + 1;
        const nextSummaryIndex = esppSummaryIndexes[position + 1];
        const rangeEnd = NORMALIZED_SECTION_HEADINGS.reduce((end, heading) => {
            const headingIndex = normalizedLines.indexOf(heading, rangeStart);
            return headingIndex >= 0 && headingIndex < end ? headingIndex : end;
        }, nextSummaryIndex === undefined ? fidelityReportLines.length : nextSummaryIndex);

        for (let index = rangeStart; index < rangeEnd; index++) {
            if (normalizedLines[index] === NORMALIZED_PURCHASE_LABEL) {
                entries.push(readPurchaseBlockAt(index, rangeEnd));
            }
        }

        return entries;
    }, []);

    if (esppSummaryIndexes.length && !esppEntries.length) {
        esppEntries.push(rejectableEsppEntry());
    }

    // Two independent overstatement checks, each guarding against an absorbed duplicate detail
    // row silently doubling taxable gain. At most one placeholder is appended, because the
    // remedy is the same either way: validation asks for a correct statement.
    //
    // (1) Duplicate lots. Two parsed lots agreeing on date, price, quantity AND gain are not two
    //     purchases — Fidelity would print a single row — so one of them was read twice. This
    //     check needs no cash-flow total, so it also protects statements whose "Total Securities
    //     Bought" is unavailable or has enough headroom to hide the duplication.
    // (2) One-sided plausibility reconciliation against the statement's own cash-flow total. If
    //     the parsed lots add up to more than was actually spent on securities, a row was misread
    //     or read twice. The reverse direction is NOT an error: that total also covers non-ESPP
    //     purchases, so a lot sum below it is entirely normal. The tolerance scales with the
    //     number of lots because each lot amount is independently rounded to cents. The check is
    //     skipped when `bought` came from the unlabelled offset-3 cell: hard-failing a perfectly
    //     readable summary on an uncertain read would block a statement the user cannot fix.
    const CENTS_TOLERANCE_PER_LOT = 0.01;
    const validLots = esppEntries.filter(entry =>
        !entry.invalidEsppData && typeof entry.amount === 'number' && Number.isFinite(entry.amount));

    const lotIdentity = entry => JSON.stringify([
        entry.date,
        entry.price,
        entry.quantity,
        entry.gainFromPurchase,
    ]);
    const seenLotIdentities = new Set();
    const hasDuplicateLots = validLots.some(entry => {
        const identity = lotIdentity(entry);
        if (seenLotIdentities.has(identity)) {
            return true;
        }
        seenLotIdentities.add(identity);
        return false;
    });

    const boughtForReconciliation = reportSummary.espp.bought;
    const canReconcile = !boughtFromFallback
        && typeof boughtForReconciliation === 'number'
        && Number.isFinite(boughtForReconciliation)
        && boughtForReconciliation > 0;
    const lotSum = validLots.reduce((sum, entry) => sum + entry.amount, 0);
    const tolerance = CENTS_TOLERANCE_PER_LOT * Math.max(1, validLots.length);
    const overstatesBought = canReconcile && lotSum - boughtForReconciliation > tolerance;

    if (esppEntries.length && (hasDuplicateLots || overstatesBought)) {
        esppEntries.push(rejectableEsppEntry());
    }

    if (esppEntries.length) {
        reportSummary.espp.list = esppEntries;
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
                : roundToCents(quantity * price);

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