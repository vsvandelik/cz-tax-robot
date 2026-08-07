const { extractMeaningfulInformation } = require('../fidelityReportsParser');

// Builds a single "Employee Purchase" block matching the real field offsets used by the parser:
//   'Employee Purchase', <date>, <price>, <unused>, <quantity>, <gain>
const buildPurchaseBlock = ({
    date = '01/12/2025',
    price = '$12.3500',
    quantity = '11.180',
    gainValue = '$15.23',
} = {}) => [
    'Employee Purchase',
    date,
    price,
    'PLAN INFO',
    quantity,
    gainValue,
];

// Builds a minimal, internally coherent quarterly-statement line array. The "Other Activity In"
// cash-flow value matches the "Total Securities Bought" amount so the derived stock total stays
// non-negative, mirroring a real statement where ESPP purchases net out of Other Activity In.
const buildQuarterlyLines = ({ boughtValue = '-500.00', gainValue = '$15.23', purchaseBlocks } = {}) => [
    'Quarterly Brokerage Statement',
    'January 1, 2025 - March 31, 2025',
    'Core Account and Credit Balance Cash Flow',
    'Other Activity In',
    '500.00',
    'Total Securities Bought',
    'unused',
    boughtValue,
    'Employee Stock Purchase Summary',
    ...(purchaseBlocks || [buildPurchaseBlock({ gainValue })]).flat(),
];

const buildAnnualLines = ({ boughtValue = '-3000.00', taxesValue = '30.00' } = {}) => [
    'YEAR-END INVESTMENT REPORT',
    'January 1, 2025 - December 31, 2025',
    'Total Investment Activity',
    '1000.00',
    'Dividends',
    '200.00',
    'Taxes Withheld',
    taxesValue,
    'Securities Bought',
    boughtValue,
];

// Builds a quarterly statement in which the ESPP summary is the last section, so the summary
// range extends to the end of the document unless a known section heading is appended.
const buildBoundedSummaryLines = (...linesAfterSummaryHeading) => [
    'Quarterly Brokerage Statement',
    'January 1, 2025 - March 31, 2025',
    'Total Securities Bought',
    'unused',
    '-500.00',
    'Employee Stock Purchase Summary',
    ...linesAfterSummaryHeading,
];

const UNKNOWN_PURCHASE_DATE = 'Unknown ESPP purchase (January 1, 2025 - March 31, 2025)';

// A placeholder is an entry that carries no usable numbers at all, so validateEsppGains rejects
// it downstream instead of the workbook silently understating ESPP income. It is explicitly
// marked so year filtering keeps it alive until validation runs.
const expectRejectablePlaceholder = entry => {
    expect(entry).toMatchObject({ date: UNKNOWN_PURCHASE_DATE, invalidEsppData: true });
    expect(entry.quantity).toBeUndefined();
    expect(entry.price).toBeUndefined();
    expect(entry.amount).toBeUndefined();
    expect(entry.gainFromPurchase).toBeUndefined();
};

// Builds a quarterly statement whose "Total Securities Bought" block exposes explicit values at
// offsets 2 and 3, so the documented offset-fallback semantics can be exercised directly.
const buildOffsetFallbackLines = ({ offset2, offset3, otherActivityIn = '800.00' }) => [
    'Quarterly Brokerage Statement',
    'January 1, 2025 - March 31, 2025',
    'Core Account and Credit Balance Cash Flow',
    'Other Activity In',
    otherActivityIn,
    'Total Securities Bought',
    'unused',
    ...(offset2 === undefined ? [] : [offset2]),
    ...(offset3 === undefined ? [] : [offset3]),
];

describe('fidelityReportsParser - extractMeaningfulInformation', () => {
    describe('quarterly Employee Stock Purchase Summary - gainFromPurchase', () => {
        it('extracts the exact numeric gain, quantity and price from the expected offsets', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines());

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({
                date: '01/12/2025',
                price: 12.35,
                quantity: 11.18,
                gainFromPurchase: 15.23,
            });
        });

        it('returns undefined (not 0) when the gain value is missing', () => {
            const lines = buildQuarterlyLines();
            // Drop the trailing gain line entirely so the offset is out of bounds.
            const linesWithoutGain = lines.slice(0, lines.length - 1);

            const result = extractMeaningfulInformation(linesWithoutGain);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        it('returns undefined (not 0) when the gain value is non-numeric', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue: 'N/A' }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        it('returns numeric 0 for a valid explicit "0" gain string', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue: '0.00' }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBe(0);
        });

        it('rounds the derived purchase amount to two decimals like the stock-vest path', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines());

            // 11.18 * 12.35 === 138.07299999999998 in IEEE-754; the stored amount must be 138.07.
            expect(result.espp.list[0].amount).toBe(138.07);
        });

        it('still parses the ESPP summary when "Total Securities Bought" fails to parse', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue: 'N/A' }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBe(15.23);
            // Quarterly "bought" must stay undefined (distinguishable from a genuine 0) when the
            // cash-flow amount is unavailable, even though the summary itself parsed fine.
            expect(result.espp.bought).toBeUndefined();
        });
    });

    describe('quarterly Employee Purchase - required field hardening', () => {
        it('parses two Employee Purchase blocks instead of silently dropping the second', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [
                    buildPurchaseBlock({ date: '01/12/2025', price: '$12.3500', quantity: '11.180', gainValue: '$15.23' }),
                    buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
                ],
            }));

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list[0]).toMatchObject({
                date: '01/12/2025',
                price: 12.35,
                quantity: 11.18,
                gainFromPurchase: 15.23,
            });
            expect(result.espp.list[1]).toMatchObject({
                date: '02/12/2025',
                price: 13,
                quantity: 10,
                gainFromPurchase: 20,
            });
        });

        it('preserves a rejectable entry (gain undefined, no throw) when summary fields are truncated', () => {
            const lines = buildQuarterlyLines({
                // Block truncated after the price: quantity and gain lines are absent.
                purchaseBlocks: [['Employee Purchase', '01/12/2025', '$12.3500']],
            });

            let result;
            expect(() => { result = extractMeaningfulInformation(lines); }).not.toThrow();

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe('01/12/2025');
            expect(result.espp.list[0].quantity).toBeUndefined();
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            // amount must be undefined, never NaN.
            expect(result.espp.list[0].amount).toBeUndefined();
            expect(Number.isNaN(result.espp.list[0].amount)).toBe(false);
        });

        it.each([
            ['a non-numeric quantity', { quantity: 'N/A', price: '$12.3500' }],
            ['a non-numeric price', { quantity: '11.180', price: 'N/A' }],
        ])('produces a rejectable entry (not a throw/NaN) for %s', (_description, overrides) => {
            const lines = buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ ...overrides, gainValue: '$15.23' })],
            });

            let result;
            expect(() => { result = extractMeaningfulInformation(lines); }).not.toThrow();

            expect(result.espp.list).toHaveLength(1);
            // A malformed required field forces the gain to undefined so validation rejects it.
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            expect(result.espp.list[0].amount).toBeUndefined();
            expect(Number.isNaN(result.espp.list[0].amount)).toBe(false);
        });

        it('marks a malformed candidate so year filtering cannot drop it before validation', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ quantity: 'N/A' })],
            }));

            expect(result.espp.list[0].invalidEsppData).toBe(true);
        });

        it('does not mark a valid purchase as invalid ESPP data', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines());

            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
        });
    });

    describe('quarterly Employee Purchase - undated entries', () => {
        it.each([
            ['an empty date line', ''],
            ['a whitespace-only date line', '   '],
        ])('assigns a stable period-bearing fallback date for %s', (_description, date) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ date })],
            }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date)
                .toBe('Unknown ESPP purchase (January 1, 2025 - March 31, 2025)');
            // The gain must stay undefined so strict validation rejects the entry downstream.
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            expect(result.espp.list[0].amount).toBeUndefined();
        });

        it('assigns the fallback date when the date line is missing entirely', () => {
            const lines = buildQuarterlyLines({ purchaseBlocks: [['Employee Purchase']] });

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(typeof result.espp.list[0].date).toBe('string');
            expect(result.espp.list[0].date).toContain('2025');
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });
    });

    describe('quarterly Employee Purchase - structural summary range', () => {
        it('parses the first purchase row behind far more filler lines than a fixed window allows', () => {
            const filler = Array.from({ length: 15 }, (_, i) => `Summary detail line ${i + 1}`);
            const lines = buildBoundedSummaryLines(...filler, ...buildPurchaseBlock());

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({
                date: '01/12/2025',
                price: 12.35,
                quantity: 11.18,
                gainFromPurchase: 15.23,
            });
        });

        it.each([
            ['Total Investment Activity'],
            ['Core Account and Credit Balance Cash Flow'],
            ['Account Activity - Securities Bought and Sold'],
        ])('excludes an "Employee Purchase" printed after the next known section heading (%s)', heading => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                heading,
                'Other Activity In',
                '500.00',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe('01/12/2025');
        });

        it('parses non-contiguous purchase blocks separated by interleaved footer lines', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock({ date: '01/12/2025', price: '$12.3500', quantity: '11.180', gainValue: '$15.23' }),
                'Page 4 of 9',
                'Envelope 0000000 1 AB 0.000',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
                'continued on next page',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[1]).toMatchObject({
                date: '02/12/2025',
                price: 13,
                quantity: 10,
                gainFromPurchase: 20,
            });
        });

        it('keeps a real purchase valid and makes an unrelated in-range candidate rejectable', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                // An "Employee Purchase" mention that is not a purchase row: the following lines
                // are prose, not a date/price/quantity/gain block.
                'Employee Purchase',
                'See the Employee Purchase notice enclosed with this statement',
                'for details about your plan.',
                'Questions? Call your plan administrator.',
                'Reference number',
                'ABC123456',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[1].date).toBe(UNKNOWN_PURCHASE_DATE);
            expect(result.espp.list[1].gainFromPurchase).toBeUndefined();
            expect(result.espp.list[1].amount).toBeUndefined();
        });

        it.each([
            ['an ISO date', '2025-01-12'],
            ['a long-form date', 'January 12, 2025'],
            ['a two-digit year', '01/12/25'],
            ['a five-digit year', '01/12/20255'],
            ['a date with trailing text', '01/12/2025 SETTLED'],
        ])('rejects %s as a purchase date and falls back to the period identifier', (_description, date) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ date })],
            }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe(UNKNOWN_PURCHASE_DATE);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            expect(result.espp.list[0].amount).toBeUndefined();
        });

        it('accepts an unpadded single-digit month and day', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ date: '1/2/2025' })],
            }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({ date: '1/2/2025', gainFromPurchase: 15.23 });
        });

        it('still finds the first purchase behind the summary column headers', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Core Account and Credit Balance Cash Flow',
                'Other Activity In',
                '500.00',
                'Total Securities Bought',
                'unused',
                '-500.00',
                'Employee Stock Purchase Summary',
                'Transaction Type',
                'Purchase Date',
                'Purchase Price',
                'Plan Info',
                'Shares Purchased',
                'Gain from Purchase',
                ...buildPurchaseBlock(),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
        });
    });

    describe('quarterly Employee Purchase - "Account Activity - Securities Bought and Sold" boundary', () => {
        it('does not parse an unrelated "Employee Purchase" appearing after another section', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Core Account and Credit Balance Cash Flow',
                'Other Activity In',
                '500.00',
                'Total Securities Bought',
                'unused',
                '-500.00',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock(),
                // A different section starts here, so scanning must stop.
                'Account Activity - Securities Bought and Sold',
                'Settlement Date',
                'Employee Purchase',
                '02/12/2025',
                '$13.0000',
                'PLAN INFO',
                '10.000',
                '$20.00',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe('01/12/2025');
        });

        it('does not fabricate a lot from a distant "Employee Purchase" when the summary has no rows', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Core Account and Credit Balance Cash Flow',
                'Other Activity In',
                '500.00',
                'Total Securities Bought',
                'unused',
                '-500.00',
                // The summary section is present but lists no purchase rows.
                'Employee Stock Purchase Summary',
                'Total Market Value',
                '1,234.00',
                'Account Activity - Securities Bought and Sold',
                'Settlement Date',
                'Symbol',
                'Description',
                'Quantity',
                'Price',
                'Amount',
                'Transaction Type',
                'Reference',
                'Employee Purchase',
                '02/12/2025',
                '$13.0000',
                'PLAN INFO',
                '10.000',
                '$20.00',
            ];

            const result = extractMeaningfulInformation(lines);

            // The detail-table row is out of reach, so the empty summary yields nothing but a
            // rejectable placeholder — never a fabricated, silently valid lot.
            expect(result.espp.list).toHaveLength(1);
            expectRejectablePlaceholder(result.espp.list[0]);
            expect(result.espp.list[0].invalidEsppData).toBe(true);
        });
    });

    describe('quarterly Employee Purchase - repeated summary headings (multi-page)', () => {
        it('parses purchases from every repeated summary heading', () => {
            const lines = buildBoundedSummaryLines(
                'Purchase Date',
                ...buildPurchaseBlock(),
                'Page 3 of 9',
                'Employee Stock Purchase Summary',
                'Purchase Date',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[1]).toMatchObject({
                date: '02/12/2025',
                price: 13,
                quantity: 10,
                gainFromPurchase: 20,
            });
        });

        it('does not parse a later-page purchase twice when the heading repeats', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
                'Total Investment Activity',
                '1000.00',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list.map(e => e.date)).toStrictEqual(['01/12/2025', '02/12/2025']);
        });

        it('bounds a repeated heading segment at the next known section heading', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
                'Account Activity - Securities Bought and Sold',
                'Employee Purchase',
                '03/12/2025',
                '$14.0000',
                'PLAN INFO',
                '9.000',
                '$25.00',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list.map(e => e.date)).toStrictEqual(['01/12/2025', '02/12/2025']);
        });

        it('does not hard-fail on a totals-only repeated segment that follows a valid purchase', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Employee Stock Purchase Summary',
                'Total Market Value',
                '1,234.00',
                'Total Investment Activity',
                '1000.00',
            );

            const result = extractMeaningfulInformation(lines);

            // The empty-summary safety net is document-scoped: a continuation/totals-only repeat
            // of the heading after a readable purchase documents nothing new, so it must not
            // fabricate a rejectable placeholder that blocks an otherwise valid statement.
            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
        });

        it('emits exactly one placeholder when no repeated segment yields any candidate', () => {
            const lines = buildBoundedSummaryLines(
                'Total Market Value',
                '1,234.00',
                'Employee Stock Purchase Summary',
                'Total Market Value',
                '2,345.00',
                'Total Investment Activity',
                '1000.00',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expectRejectablePlaceholder(result.espp.list[0]);
        });

        it('keeps a malformed candidate rejectable even when another segment parsed fine', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock({ date: '02/12/2025', quantity: 'N/A' }),
                'Total Investment Activity',
                '1000.00',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
            expect(result.espp.list[1]).toMatchObject({ date: '02/12/2025', invalidEsppData: true });
            expect(result.espp.list[1].gainFromPurchase).toBeUndefined();
        });
    });

    describe('quarterly ESPP labels - whitespace/case/dash normalization', () => {
        it('parses a summary whose heading carries trailing space and case drift', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-500.00',
                '  employee stock   Purchase Summary ',
                ' Employee   purchase  ',
                '01/12/2025',
                '$12.3500',
                'PLAN INFO',
                '11.180',
                '$15.23',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({
                date: '01/12/2025',
                price: 12.35,
                quantity: 11.18,
                gainFromPurchase: 15.23,
            });
        });

        it('stops detail absorption at an em-dash/extra-space "Account Activity" boundary', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Account Activity —  Securities Bought and Sold ',
                'Settlement Date',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe('01/12/2025');
        });

        it('stops at an en-dash boundary heading too', () => {
            const lines = buildBoundedSummaryLines(
                ...buildPurchaseBlock(),
                'Account Activity – Securities Bought and Sold',
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].date).toBe('01/12/2025');
        });

        it('does not normalize away numeric or date content', () => {
            const lines = buildBoundedSummaryLines(
                'Employee Purchase',
                ' 01/12/2025 ',
                ' $12.3500 ',
                'PLAN INFO',
                ' 11.180 ',
                ' $15.23 ',
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list[0]).toMatchObject({
                date: '01/12/2025',
                price: 12.35,
                quantity: 11.18,
                gainFromPurchase: 15.23,
            });
        });
    });

    describe('quarterly ESPP - plausibility reconciliation against "Total Securities Bought"', () => {
        it('marks the statement rejectable when absorbed duplicates overstate the bought amount', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-138.07',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock(),
                // A detail table introduced by a heading this parser does not know about, so the
                // same purchase is absorbed a second time and the total silently doubles.
                'Securities Bought and Sold Detail',
                ...buildPurchaseBlock(),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(3);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[1]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expectRejectablePlaceholder(result.espp.list[2]);
        });

        it('accepts a lot sum equal to the bought amount', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-138.07',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock(),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
        });

        it('does not reject when bought exceeds the lot sum (other securities purchased)', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-5000.00',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock(),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list.some(e => e.invalidEsppData)).toBe(false);
        });

        it('tolerates a cents-level overshoot proportional to the number of lots', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                // Two cents below the summed lot amounts (3 x 10.00), i.e. per-lot rounding noise.
                '-29.98',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock({ date: '01/12/2025', price: '1.00', quantity: '10.000' }),
                ...buildPurchaseBlock({ date: '02/12/2025', price: '1.00', quantity: '10.000' }),
                ...buildPurchaseBlock({ date: '03/12/2025', price: '1.00', quantity: '10.000' }),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(3);
            expect(result.espp.list.some(e => e.invalidEsppData)).toBe(false);
        });

        it('does not reconcile when the bought amount is unavailable', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue: 'N/A' }));

            expect(result.espp.bought).toBeUndefined();
            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
        });
    });

    describe('quarterly Employee Purchase - lot shape validation', () => {
        it.each([
            ['a zero month', '00/12/2025'],
            ['a month above 12', '13/12/2025'],
            ['a zero day', '01/00/2025'],
            ['a day above the month length', '02/30/2025'],
            ['a 31st in a 30-day month', '04/31/2025'],
            ['a non-leap February 29th', '02/29/2025'],
        ])('rejects %s as a purchase date', (_description, date) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ date })],
            }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0]).toMatchObject({
                date: UNKNOWN_PURCHASE_DATE,
                invalidEsppData: true,
            });
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        it('accepts a valid leap-year February 29th', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock({ date: '02/29/2024' })],
            }));

            expect(result.espp.list[0]).toMatchObject({ date: '02/29/2024', gainFromPurchase: 15.23 });
        });

        it.each([
            ['a zero price', { price: '0.00' }],
            ['a negative price', { price: '-12.3500' }],
            ['a zero quantity', { quantity: '0' }],
            ['a negative quantity', { quantity: '-11.180' }],
            ['a negative gain', { gainValue: '-15.23' }],
            ['a parenthesized negative gain', { gainValue: '($15.23)' }],
        ])('produces a marked rejectable entry for %s', (_description, overrides) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                purchaseBlocks: [buildPurchaseBlock(overrides)],
            }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].invalidEsppData).toBe(true);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            expect(result.espp.list[0].amount).toBeUndefined();
            // A usable date is preserved so the validation error stays actionable.
            expect(result.espp.list[0].date).toBe('01/12/2025');
        });

        it('keeps an explicit zero gain valid', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue: '0.00' }));

            expect(result.espp.list[0].gainFromPurchase).toBe(0);
            expect(result.espp.list[0].invalidEsppData).toBeUndefined();
        });
    });

    describe('ESPP safety net - never silently omit documented activity', () => {
        it('emits a rejectable placeholder when the summary heading lists no purchase rows', () => {
            const lines = buildBoundedSummaryLines(
                'Total Market Value',
                '1,234.00',
                'Total Investment Activity',
                '1000.00',
                // A distant, unrelated purchase row outside the summary range must not be used.
                ...buildPurchaseBlock({ date: '02/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
            );

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expectRejectablePlaceholder(result.espp.list[0]);
        });

        it('does not block report generation when bought is non-zero but no summary section exists', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-500.00',
            ];

            const result = extractMeaningfulInformation(lines);

            // "Total Securities Bought" also covers non-ESPP purchases, so on its own it is not
            // evidence of ESPP activity: the safety net is gated on the ESPP summary heading.
            expect(result.espp.bought).toBe(500);
            expect(result.espp.list).toBeUndefined();
        });

        it('does not wrap to the document head when the section is missing and the field is the final line', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-500.00',
                // "Employee Purchase" present as the LAST line but no "Employee Stock Purchase
                // Summary" section: it must never be read as a lot, and with no summary heading
                // nothing is fabricated either.
                'Employee Purchase',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toBeUndefined();
        });

        it('emits a rejectable placeholder when an empty summary heading exists and bought is zero', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '0.00',
                'Employee Stock Purchase Summary',
                'Total Market Value',
                '1,234.00',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toHaveLength(1);
            expectRejectablePlaceholder(result.espp.list[0]);
        });

        it('keeps no ESPP list when bought is explicitly zero and no summary section exists', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '0.00',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.bought).toBe(0);
            expect(result.espp.list).toBeUndefined();
        });

        it('keeps no ESPP list when bought is unavailable and no summary section exists', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                'N/A',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.bought).toBeUndefined();
            expect(result.espp.list).toBeUndefined();
        });
    });

    describe('quarterly "Total Securities Bought" - offset fallback semantics', () => {
        it('falls through a zero placeholder at offset 2 to a valid offset-3 amount', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '0.00',
                offset3: '-500.00',
            }));

            expect(result.espp.bought).toBe(500);
            // Stock-vest subtraction must use the fallen-through amount: 800 - 500 === 300.
            expect(result.stocks.received).toBe(300);
        });

        it('marks a fallen-through amount as coming from the uncertain offset-3 read', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '0.00',
                offset3: '-500.00',
            }));

            expect(result.espp.boughtFromFallback).toBe(true);
        });

        it('does not mark a direct offset-2 read as a fallback', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '-500.00',
                offset3: '-999.00',
            }));

            expect(result.espp.boughtFromFallback).toBe(false);
        });

        it.each([
            ['a zero placeholder', '0.00', 0],
            ['an unreadable value', 'N/A', undefined],
        ])('ignores a positive offset-3 value when offset 2 is %s', (_description, offset2, expectedBought) => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2,
                // A positive number at offset 3 is not a cash outflow, so it is some unrelated
                // column (a share count, a market value) and must never become a bought amount.
                offset3: '999.00',
            }));

            expect(result.espp.bought).toBe(expectedBought);
            expect(result.espp.boughtFromFallback).toBe(false);
            // ...and it must not inflate stock vest income by being subtracted as a negative.
            expect(result.stocks.received).toBe(800);
        });

        it('adopts a parenthesized negative offset-3 amount as a cash outflow', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '0.00',
                offset3: '(500.00)',
            }));

            expect(result.espp.bought).toBe(500);
            expect(result.espp.boughtFromFallback).toBe(true);
            expect(result.stocks.received).toBe(300);
        });

        it('keeps an explicit zero when offset 2 is zero and offset 3 is unavailable', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '0.00',
                offset3: 'Employee Stock Purchase Summary',
            }));

            expect(result.espp.bought).toBe(0);
            expect(result.stocks.received).toBe(800);
        });

        it('keeps undefined when neither offset 2 nor offset 3 yields a number', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: 'N/A',
                offset3: 'N/A',
            }));

            expect(result.espp.bought).toBeUndefined();
            // The internal subtraction falls back to a safe zero, leaving vests untouched.
            expect(result.stocks.received).toBe(800);
        });

        it('uses a non-zero offset-2 amount without consulting offset 3', () => {
            const result = extractMeaningfulInformation(buildOffsetFallbackLines({
                offset2: '-500.00',
                offset3: '-999.00',
            }));

            expect(result.espp.bought).toBe(500);
            expect(result.stocks.received).toBe(300);
        });

        it('does not hard-fail a valid parsed summary on an uncertain fallback read', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '0.00',
                // Only reachable through the offset-3 fallback, and far too small to cover the
                // parsed lot: an uncertain read must not turn a readable purchase into an error.
                '-1.00',
                'Employee Stock Purchase Summary',
                ...buildPurchaseBlock(),
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.bought).toBe(1);
            expect(result.espp.boughtFromFallback).toBe(true);
            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list.some(e => e.invalidEsppData)).toBe(false);
        });
    });

    describe('quarterly ESPP - duplicate lot detection independent of bought totals', () => {
        const buildDuplicateLotLines = boughtValue => buildQuarterlyLines({
            boughtValue,
            purchaseBlocks: [buildPurchaseBlock(), buildPurchaseBlock()],
        });

        it('appends a rejectable placeholder for identical lots even when bought has headroom', () => {
            // 2 x 138.07 === 276.14 is comfortably below 500, so reconciliation alone would let
            // an absorbed duplicate detail row silently double the taxable gain.
            const result = extractMeaningfulInformation(buildDuplicateLotLines('-500.00'));

            expect(result.espp.bought).toBe(500);
            expect(result.espp.list).toHaveLength(3);
            expect(result.espp.list[0]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expect(result.espp.list[1]).toMatchObject({ date: '01/12/2025', gainFromPurchase: 15.23 });
            expectRejectablePlaceholder(result.espp.list[2]);
        });

        it('appends a rejectable placeholder for identical lots when bought is unavailable', () => {
            const result = extractMeaningfulInformation(buildDuplicateLotLines('N/A'));

            expect(result.espp.bought).toBeUndefined();
            expect(result.espp.list).toHaveLength(3);
            expectRejectablePlaceholder(result.espp.list[2]);
        });

        it('appends only one placeholder when duplicates also overstate the bought amount', () => {
            const result = extractMeaningfulInformation(buildDuplicateLotLines('-138.07'));

            expect(result.espp.list).toHaveLength(3);
            expectRejectablePlaceholder(result.espp.list[2]);
        });

        it('preserves legitimate distinct purchases made on the same date', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                boughtValue: '-5000.00',
                purchaseBlocks: [
                    buildPurchaseBlock({ date: '01/12/2025', price: '$12.3500', quantity: '11.180', gainValue: '$15.23' }),
                    // Same date, different price/quantity/gain: a genuinely distinct lot.
                    buildPurchaseBlock({ date: '01/12/2025', price: '$13.0000', quantity: '10.000', gainValue: '$20.00' }),
                ],
            }));

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list.some(e => e.invalidEsppData)).toBe(false);
        });

        it.each([
            ['a differing quantity', { quantity: '11.190' }],
            ['a differing gain', { gainValue: '$15.24' }],
            ['a differing price', { price: '$12.3600' }],
        ])('preserves same-date lots differing by %s', (_description, overrides) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                boughtValue: '-5000.00',
                purchaseBlocks: [
                    buildPurchaseBlock(),
                    buildPurchaseBlock(overrides),
                ],
            }));

            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list.some(e => e.invalidEsppData)).toBe(false);
        });

        it('does not treat two rejectable placeholders as duplicate lots', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({
                boughtValue: '-5000.00',
                purchaseBlocks: [
                    buildPurchaseBlock({ quantity: 'N/A' }),
                    buildPurchaseBlock({ quantity: 'N/A' }),
                ],
            }));

            // Both entries are already marked rejectable; no extra placeholder is needed.
            expect(result.espp.list).toHaveLength(2);
            expect(result.espp.list.every(e => e.invalidEsppData)).toBe(true);
        });
    });

    describe('quarterly dividends - statement period end date', () => {
        const buildPeriodLines = period => [
            'Quarterly Brokerage Statement',
            period,
            'Core Account and Credit Balance Cash Flow',
            'Other Activity In',
            '0.00',
            'Total Securities Bought',
            'unused',
            '0.00',
        ];

        it.each([
            ['an ASCII hyphen', 'January 1, 2025 - March 31, 2025'],
            ['an en dash', 'January 1, 2025 \u2013 March 31, 2025'],
            ['an em dash', 'January 1, 2025 \u2014 March 31, 2025'],
            ['a non-breaking hyphen', 'January 1, 2025 \u2011 March 31, 2025'],
            ['a minus sign', 'January 1, 2025 \u2212 March 31, 2025'],
        ])('reads the period end date across %s', (_description, period) => {
            const result = extractMeaningfulInformation(buildPeriodLines(period));

            expect(result.dividends.date).toBe('March 31, 2025');
        });

        it.each([
            ['no separator at all', 'Quarterly Statement 2025'],
            ['a hyphen without surrounding spaces', '2025-03-31'],
        ])('retains the whole period string for %s', (_description, period) => {
            const result = extractMeaningfulInformation(buildPeriodLines(period));

            // Returning undefined would drop the dividend's only date information.
            expect(result.dividends.date).toBe(period);
        });
    });

    describe('annual "Securities Bought" - strict parsing', () => {
        it('returns the negated numeric amount when present', () => {
            const result = extractMeaningfulInformation(buildAnnualLines());

            expect(result.espp.bought).toBe(3000);
        });

        it('returns numeric 0 for an explicit "0" value', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ boughtValue: '0.00' }));

            expect(result.espp.bought).toBe(0);
        });

        it('returns numeric 0 when the "Securities Bought" label is absent entirely', () => {
            const lines = buildAnnualLines();
            const linesWithoutBought = lines.slice(0, lines.indexOf('Securities Bought'));

            const result = extractMeaningfulInformation(linesWithoutBought);

            // No label at all in a year-end report means no ESPP activity, not unavailable data.
            expect(result.espp.bought).toBe(0);
        });

        it('returns undefined (not 0) when "Securities Bought" is non-numeric', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ boughtValue: 'N/A' }));

            expect(result.espp.bought).toBeUndefined();
        });

        it('returns undefined when the "Securities Bought" label is present but its value is out of bounds', () => {
            const lines = buildAnnualLines();
            // Keep the label as the final line, dropping the value that would follow it.
            const truncated = lines.slice(0, lines.indexOf('Securities Bought') + 1);

            const result = extractMeaningfulInformation(truncated);

            expect(result.espp.bought).toBeUndefined();
        });

        it('removes every thousands separator when parsing multi-comma amounts', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ boughtValue: '-1,234,567.89' }));

            expect(result.espp.bought).toBe(1234567.89);
        });

        it('parses Fidelity parenthesized negatives as negative amounts', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ boughtValue: '(1,234.56)' }));

            // Parenthesized "(1,234.56)" is -1234.56; negate() flips it back to a positive bought.
            expect(result.espp.bought).toBe(1234.56);
        });
    });

    describe('strict numeric parsing', () => {
        it.each([
            ['trailing junk', '12abc'],
            ['leading junk', 'abc12'],
            ['a trailing currency code', '1,234.56 USD'],
            ['an embedded space', '12 34'],
            ['a bare hyphen', '-'],
            ['an unbalanced parenthesis', '(12.34'],
            ['an empty string', ''],
        ])('rejects %s as an unavailable gain', (_description, gainValue) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        it.each([
            ['a dollar sign and commas', '$1,234.56', 1234.56],
            ['multiple thousands separators', '$1,234,567.89', 1234567.89],
            ['an explicit leading plus', '+15.23', 15.23],
            ['a leading-dot decimal', '.50', 0.5],
            ['an integer', '42', 42],
            ['surrounding whitespace', '  15.23  ', 15.23],
        ])('accepts %s', (_description, gainValue, expected) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

            expect(result.espp.list[0].gainFromPurchase).toBe(expected);
        });

        // Fidelity footnotes individual figures with typographic markers. The marker annotates
        // the number, it does not make it unreadable, so rejecting the whole purchase (and asking
        // the user for a "correct" statement they cannot produce) would be wrong. Trailing words
        // and letters stay rejected, because those signal a genuinely misread line.
        describe('trailing typographic footnote markers', () => {
            it.each([
                ['an asterisk', '$15.23*', 15.23],
                ['a dagger', '$15.23\u2020', 15.23],
                ['a double dagger', '$15.23\u2021', 15.23],
                ['a section sign', '$15.23\u00a7', 15.23],
                ['a superscript one', '$15.23\u00b9', 15.23],
                ['a superscript two', '$15.23\u00b2', 15.23],
                ['a superscript three', '$15.23\u00b3', 15.23],
                ['a superscript four', '$15.23\u2074', 15.23],
                ['a doubled marker', '$15.23**', 15.23],
                ['a marker before trailing space', '$15.23* ', 15.23],
            ])('reads a gain carrying %s', (_description, gainValue, expected) => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

                expect(result.espp.list).toHaveLength(1);
                expect(result.espp.list[0].gainFromPurchase).toBe(expected);
            });

            it('reads a price carrying a footnote marker', () => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({
                    purchaseBlocks: [buildPurchaseBlock({ price: '$12.3500*' })],
                }));

                expect(result.espp.list[0]).toMatchObject({ price: 12.35, gainFromPurchase: 15.23 });
                expect(result.espp.list[0].invalidEsppData).toBeUndefined();
            });

            it('reads a quantity carrying a footnote marker', () => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({
                    purchaseBlocks: [buildPurchaseBlock({ quantity: '11.180\u2020' })],
                }));

                expect(result.espp.list[0]).toMatchObject({ quantity: 11.18, gainFromPurchase: 15.23 });
                expect(result.espp.list[0].invalidEsppData).toBeUndefined();
            });

            it('reads a "Total Securities Bought" amount carrying a footnote marker', () => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue: '-500.00*' }));

                expect(result.espp.bought).toBe(500);
            });

            it('strips the marker before interpreting a parenthesized negative', () => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue: '(500.00)*' }));

                expect(result.espp.bought).toBe(500);
            });

            it.each([
                ['a bare marker', '*'],
                ['a marker on trailing junk', '12abc*'],
                ['a marker before a currency code', '15.23* USD'],
                ['a leading marker', '*15.23'],
            ])('still rejects %s', (_description, gainValue) => {
                const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

                expect(result.espp.list).toHaveLength(1);
                expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
            });
        });

        // Negative numbers still parse strictly (proved through the "Total Securities Bought"
        // read below), but a negative "Gain from Purchase" is not a valid lot shape, so the
        // entry becomes rejectable instead of carrying a negative benefit into the workbook.
        it.each([
            ['an explicit leading minus', '-15.23'],
            ['a parenthesized negative', '($1,234.56)'],
        ])('parses %s but rejects it as an implausible gain', (_description, gainValue) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].invalidEsppData).toBe(true);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        it.each([
            ['an explicit leading minus', '-1234.56', 1234.56],
            ['a parenthesized negative', '($1,234.56)', 1234.56],
        ])('reads %s strictly on the "Total Securities Bought" path', (_description, boughtValue, expected) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue }));

            expect(result.espp.bought).toBe(expected);
        });
    });

    describe('quarterly stock deposits - derived amount', () => {
        it('derives a rounded amount for the newer layout that omits the per-row amount', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '0.00',
                'TOTAL VALUE OF TRANSACTION',
                '01/15',
                'MICROSOFT CORP SHARES DEPOSITED',
                'REFERENCE',
                'PLAN',
                'DEPOSIT',
                '11.180',
                '12.3500',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.stocks.list).toHaveLength(1);
            expect(result.stocks.list[0]).toMatchObject({
                date: '01/15/2025',
                quantity: 11.18,
                price: 12.35,
                // 11.18 * 12.35 === 138.07299999999998 in IEEE-754.
                amount: 138.07,
            });
            expect(result.stocks.received).toBe(138.07);
        });
    });

    describe('lenient legacy parsing vs strict ESPP parsing', () => {        it.each([
            ['a trailing footnote marker', '1,000.00*', -1000],
            ['a trailing currency code', '1,000.00 USD', -1000],
            ['a parenthesized negative', '(1,000.00)', 1000],
            ['multiple thousands separators', '1,234,567.89', -1234567.89],
        ])('prefix-parses %s for a legacy non-ESPP field', (_description, taxesValue, expected) => {
            const result = extractMeaningfulInformation(buildAnnualLines({ taxesValue }));

            expect(result.dividends.taxesPaid).toBe(expected);
        });

        it('falls back to 0 for a legacy field with no leading numeric prefix', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ taxesValue: 'N/A' }));

            expect(result.dividends.taxesPaid).toBe(0);
        });

        it.each([
            ['a trailing currency code', '1,000.00 USD'],
        ])('rejects %s on the strict ESPP read path', (_description, gainValue) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBeUndefined();
        });

        // A trailing footnote marker is the one annotation the strict path also tolerates: it
        // annotates the figure instead of indicating a misread line, so both paths agree on the
        // number rather than the strict path discarding a perfectly readable purchase.
        it('reads a trailing footnote marker on both the legacy and the strict path', () => {
            const legacy = extractMeaningfulInformation(buildAnnualLines({ taxesValue: '1,000.00*' }));
            expect(legacy.dividends.taxesPaid).toBe(-1000);

            const strict = extractMeaningfulInformation(buildQuarterlyLines({ gainValue: '1,000.00*' }));
            expect(strict.espp.list[0].gainFromPurchase).toBe(1000);
        });

    });
});
