const { extractMeaningfulInformation } = require('../fidelityReportsParser');

// Builds a minimal, representative quarterly-statement line array containing a
// "Total Securities Bought" cash-flow entry and an "Employee Stock Purchase Summary"
// entry, matching the real field offsets used by the parser:
//   ... 'Employee Purchase', <date>, <price>, <unused>, <quantity>, <gain> ...
const buildQuarterlyLines = ({ boughtValue = '-500.00', gainValue = '$15.23' } = {}) => [
    'Quarterly Brokerage Statement',
    'January 1, 2025 - March 31, 2025',
    'Total Securities Bought',
    'unused',
    boughtValue,
    'Employee Stock Purchase Summary',
    'Employee Purchase',
    '01/12/2025',
    '$12.3500',
    'PLAN INFO',
    '11.180',
    gainValue,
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

        it('still parses the ESPP summary when "Total Securities Bought" fails to parse', () => {
            const result = extractMeaningfulInformation(buildQuarterlyLines({ boughtValue: 'N/A' }));

            expect(result.espp.list).toHaveLength(1);
            expect(result.espp.list[0].gainFromPurchase).toBe(15.23);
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

        it('returns undefined (not 0) when "Securities Bought" is missing', () => {
            const lines = buildAnnualLines();
            const linesWithoutBought = lines.slice(0, lines.indexOf('Securities Bought'));

            const result = extractMeaningfulInformation(linesWithoutBought);

            expect(result.espp.bought).toBeUndefined();
        });

        it('returns undefined (not 0) when "Securities Bought" is non-numeric', () => {
            const result = extractMeaningfulInformation(buildAnnualLines({ boughtValue: 'N/A' }));

            expect(result.espp.bought).toBeUndefined();
        });
    });
});
