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

const buildAnnualLines = ({ boughtValue = '-3000.00' } = {}) => [
    'YEAR-END INVESTMENT REPORT',
    'January 1, 2025 - December 31, 2025',
    'Total Investment Activity',
    '1000.00',
    'Dividends',
    '200.00',
    'Taxes Withheld',
    '30.00',
    'Securities Bought',
    boughtValue,
];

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

    describe('quarterly Employee Purchase - contiguous block bounding', () => {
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

            expect(result.espp.list).toBeUndefined();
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
    });

    describe('no fabricated ESPP lot without an Employee Stock Purchase Summary', () => {
        it('does not fabricate a lot when "Total Securities Bought" exists but the summary is absent', () => {
            const lines = [
                'Quarterly Brokerage Statement',
                'January 1, 2025 - March 31, 2025',
                'Total Securities Bought',
                'unused',
                '-500.00',
            ];

            const result = extractMeaningfulInformation(lines);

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
                // Summary" section: a missing section must resolve to the missing stub, never
                // slice(-1) back to the document tail/head.
                'Employee Purchase',
            ];

            const result = extractMeaningfulInformation(lines);

            expect(result.espp.list).toBeUndefined();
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
            ['an explicit leading minus', '-15.23', -15.23],
            ['a parenthesized negative', '($1,234.56)', -1234.56],
            ['a leading-dot decimal', '.50', 0.5],
            ['an integer', '42', 42],
            ['surrounding whitespace', '  15.23  ', 15.23],
        ])('accepts %s', (_description, gainValue, expected) => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ gainValue }));

            expect(result.espp.list[0].gainFromPurchase).toBe(expected);
        });
    });
});
