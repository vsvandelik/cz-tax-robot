const { extractMeaningfulInformation } = require('../fidelityReportsParser');
const { translateFidelityReports } = require('../fidelityTranslator');
const { getFoundYears, filterByYears, getESPPCount } = require('../serverHelpers');
const { generate } = require('../excelGenerator');
const { INVALID_ESPP_GAIN } = require('../esppGainValidator');

// Full pipeline coverage: parser -> translator -> serverHelpers (getFoundYears/filterByYears)
// -> excelGenerator. A malformed ESPP purchase must never crash or be dropped anywhere along
// the way; it has to arrive at validateEsppGains so the API can return the actionable 400.

const YEAR = '2025';
const PERIOD = 'January 1, 2025 - March 31, 2025';

const VALID_BLOCK = [
    'Employee Purchase',
    '01/12/2025',
    '$12.3500',
    'PLAN INFO',
    '11.180',
    '$15.23',
];

// Same layout, but the date line is blank — the only defect in this block.
const UNDATED_BLOCK = [
    'Employee Purchase',
    '',
    '$13.0000',
    'PLAN INFO',
    '10.000',
    '$20.00',
];

const buildStatementLines = (blocks) => [
    'Quarterly Brokerage Statement',
    PERIOD,
    'Core Account and Credit Balance Cash Flow',
    'Other Activity In',
    '500.00',
    'Total Securities Bought',
    'unused',
    '-500.00',
    'Employee Stock Purchase Summary',
    ...blocks.flat(),
];

const makeGeneratorInput = (excelRaw) => ({
    inputs: {
        exchangeRatesForYears: { [YEAR]: { usdCzk: 21.84, eurCzk: 24.66 } },
        getExchangeRateForDay: () => 22.0,
    },
    stocks: excelRaw.stocks,
    dividends: excelRaw.dividends,
    esppStocks: excelRaw.esppStocks,
});

describe('ESPP pipeline integration — undated malformed purchase', () => {
    const runPipeline = () => {
        const summary = extractMeaningfulInformation(buildStatementLines([VALID_BLOCK, UNDATED_BLOCK]));
        const excelRaw = translateFidelityReports([summary]);
        return { summary, excelRaw };
    };

    it('keeps both purchases through the parser with a stable fallback date', () => {
        const { summary } = runPipeline();

        expect(summary.espp.list).toHaveLength(2);
        expect(summary.espp.list[0]).toMatchObject({
            date: '01/12/2025',
            gainFromPurchase: 15.23,
        });
        expect(summary.espp.list[1].date).toBe(`Unknown ESPP purchase (${PERIOD})`);
        expect(summary.espp.list[1].gainFromPurchase).toBeUndefined();
        expect(summary.espp.list[1].amount).toBeUndefined();
    });

    it('survives the translator without producing a NaN date', () => {
        const { excelRaw } = runPipeline();

        expect(excelRaw.esppStocks).toHaveLength(2);
        expect(excelRaw.esppStocks[0].date).toBe('01-12-2025');
        expect(excelRaw.esppStocks[1].date).toBe(`Unknown ESPP purchase (${PERIOD})`);
        expect(excelRaw.esppStocks[1].date).not.toContain('NaN');
    });

    it('survives getFoundYears / filterByYears / getESPPCount without throwing', () => {
        const { excelRaw } = runPipeline();

        let years;
        expect(() => { years = getFoundYears(excelRaw); }).not.toThrow();
        expect(years).toContain(YEAR);

        let filtered;
        expect(() => { filtered = filterByYears(excelRaw, [YEAR]); }).not.toThrow();
        // The malformed entry must be retained, not silently filtered away.
        expect(filtered.esppStocks).toHaveLength(2);
        // ...but it must not be advertised as a readable purchase in the UI count.
        expect(getESPPCount(excelRaw, [YEAR])).toBe(1);
    });

    it('reaches generate() and throws the actionable INVALID_ESPP_GAIN 400-path error', () => {
        const { excelRaw } = runPipeline();
        const filtered = filterByYears(excelRaw, [YEAR]);

        let thrown;
        try {
            generate(makeGeneratorInput(filtered));
        } catch (error) {
            thrown = error;
        }

        expect(thrown).toBeDefined();
        expect(thrown.code).toBe(INVALID_ESPP_GAIN);
        expect(thrown.message).toContain(`Unknown ESPP purchase (${PERIOD})`);
        expect(thrown.message).toContain('Employee Stock Purchase Summary');
    });

    it('does not throw inside the Array.sort comparator when the gain is available', () => {
        const { excelRaw } = runPipeline();
        const filtered = filterByYears(excelRaw, [YEAR]);
        // Same odd fallback date, but a valid gain: generation (including the date sort of a
        // mixed valid/fallback list) must complete instead of throwing a TypeError.
        filtered.esppStocks[1].gainFromPurchase = 20;
        filtered.esppStocks[1].amount = 10;
        filtered.esppStocks[1].pricePerUnit = 13;
        filtered.esppStocks[1].price = 130;

        let wb;
        expect(() => { wb = generate(makeGeneratorInput(filtered)); }).not.toThrow();
        expect(wb).toBeDefined();
    });
});

describe('ESPP pipeline integration — safety net for unreadable summaries', () => {
    const buildLinesWithoutRows = () => [
        'Quarterly Brokerage Statement',
        PERIOD,
        'Total Securities Bought',
        'unused',
        '-500.00',
        // The summary section is present but no purchase row can be read from it.
        'Employee Stock Purchase Summary',
        'Total Market Value',
        '1,234.00',
    ];

    it('turns an unreadable Employee Stock Purchase Summary into an actionable 400-path error', () => {
        const summary = extractMeaningfulInformation(buildLinesWithoutRows());

        expect(summary.espp.list).toHaveLength(1);
        expect(summary.espp.list[0].gainFromPurchase).toBeUndefined();

        const excelRaw = translateFidelityReports([summary]);
        const filtered = filterByYears(excelRaw, [YEAR]);
        expect(filtered.esppStocks).toHaveLength(1);

        let thrown;
        try {
            generate(makeGeneratorInput(filtered));
        } catch (error) {
            thrown = error;
        }

        expect(thrown).toBeDefined();
        expect(thrown.code).toBe(INVALID_ESPP_GAIN);
        expect(thrown.message).toContain(`Unknown ESPP purchase (${PERIOD})`);
    });

    it('keeps a quarterly statement with explicitly zero purchases free of ESPP entries', () => {
        const summary = extractMeaningfulInformation([
            'Quarterly Brokerage Statement',
            PERIOD,
            'Total Securities Bought',
            'unused',
            '0.00',
        ]);

        expect(summary.espp.list).toBeUndefined();

        const excelRaw = translateFidelityReports([summary]);
        expect(excelRaw.esppStocks).toStrictEqual([]);

        expect(() => generate(makeGeneratorInput(filterByYears(excelRaw, [YEAR])))).not.toThrow();
    });
});

describe('ESPP pipeline integration — marked entries survive year filtering', () => {
    const buildUnreadableSummaryLines = period => [
        'Quarterly Brokerage Statement',
        period,
        'Total Securities Bought',
        'unused',
        '-500.00',
        // The summary section is present but no purchase row can be read from it.
        'Employee Stock Purchase Summary',
        'Total Market Value',
        '1,234.00',
    ];

    const expectRejectedByGenerator = (excelRaw, selectedYears) => {
        const filtered = filterByYears(excelRaw, selectedYears);
        expect(filtered.esppStocks).toHaveLength(1);
        expect(filtered.esppStocks[0].invalidEsppData).toBe(true);

        let thrown;
        try {
            generate(makeGeneratorInput(filtered));
        } catch (error) {
            thrown = error;
        }

        expect(thrown).toBeDefined();
        expect(thrown.code).toBe(INVALID_ESPP_GAIN);
        return thrown;
    };

    it('keeps a placeholder from a cross-year statement period when a later year is selected', () => {
        // The placeholder date resolves to 2024 (the first year in the period) while the user
        // selects 2025: without the marker the malformed entry would silently vanish and the
        // workbook would understate ESPP income instead of failing.
        const crossYearPeriod = 'December 1, 2024 - February 28, 2025';
        const summary = extractMeaningfulInformation(buildUnreadableSummaryLines(crossYearPeriod));
        const excelRaw = translateFidelityReports([summary]);

        const thrown = expectRejectedByGenerator(excelRaw, ['2025']);
        expect(thrown.message).toContain(`Unknown ESPP purchase (${crossYearPeriod})`);
    });

    it('keeps a placeholder whose statement period carries no year at all', () => {
        const noYearPeriod = 'Quarterly Statement';
        const summary = extractMeaningfulInformation(buildUnreadableSummaryLines(noYearPeriod));
        const excelRaw = translateFidelityReports([summary]);

        expect(getFoundYears(excelRaw)).not.toContain(YEAR);

        const thrown = expectRejectedByGenerator(excelRaw, [YEAR]);
        expect(thrown.message).toContain(`Unknown ESPP purchase (${noYearPeriod})`);
    });

    it('still drops a valid ESPP purchase from a non-selected year', () => {
        const summary = extractMeaningfulInformation(buildStatementLines([VALID_BLOCK]));
        const excelRaw = translateFidelityReports([summary]);

        const filtered = filterByYears(excelRaw, ['2024']);

        expect(filtered.esppStocks).toStrictEqual([]);
        expect(() => generate(makeGeneratorInput(filtered))).not.toThrow();
    });
});

describe('ESPP pipeline integration — duplicated purchase rows', () => {
    // The same purchase absorbed twice would otherwise double the reported employment income
    // with no signal at all, because the two lots together still fit inside "Total Securities
    // Bought". The parser's duplicate detection has to reach generate() as an actionable error.
    const buildDuplicatedStatement = () => buildStatementLines([VALID_BLOCK, VALID_BLOCK]);

    it('does not silently double taxable gain when a purchase row is read twice', () => {
        const summary = extractMeaningfulInformation(buildDuplicatedStatement());

        expect(summary.espp.list).toHaveLength(3);
        expect(summary.espp.list[2].invalidEsppData).toBe(true);

        const excelRaw = translateFidelityReports([summary]);
        const filtered = filterByYears(excelRaw, [YEAR]);
        expect(filtered.esppStocks).toHaveLength(3);

        let thrown;
        try {
            generate(makeGeneratorInput(filtered));
        } catch (error) {
            thrown = error;
        }

        expect(thrown).toBeDefined();
        expect(thrown.code).toBe(INVALID_ESPP_GAIN);
        expect(thrown.message).toContain(`Unknown ESPP purchase (${PERIOD})`);
    });

    it('still generates a workbook for two distinct purchases in the same statement', () => {
        const distinctBlock = ['Employee Purchase', '02/12/2025', '$13.0000', 'PLAN INFO', '10.000', '$20.00'];
        const summary = extractMeaningfulInformation(buildStatementLines([VALID_BLOCK, distinctBlock]));

        expect(summary.espp.list).toHaveLength(2);
        expect(summary.espp.list.some(e => e.invalidEsppData)).toBe(false);

        const excelRaw = translateFidelityReports([summary]);
        const filtered = filterByYears(excelRaw, [YEAR]);

        expect(() => generate(makeGeneratorInput(filtered))).not.toThrow();
    });
});

describe('ESPP pipeline integration — annual absence vs malformed value', () => {
    const buildAnnualLines = (boughtLines) => [
        'YEAR-END INVESTMENT REPORT',
        'January 1, 2025 - December 31, 2025',
        'Total Investment Activity',
        '1000.00',
        'Dividends',
        '200.00',
        'Taxes Withheld',
        '30.00',
        ...boughtLines,
    ];

    it('treats a completely absent "Securities Bought" label as no ESPP activity', () => {
        const summary = extractMeaningfulInformation(buildAnnualLines([]));
        expect(summary.espp.bought).toBe(0);

        const excelRaw = translateFidelityReports([summary]);
        expect(excelRaw.esppStocks).toStrictEqual([]);

        expect(() => generate(makeGeneratorInput(excelRaw))).not.toThrow();
    });

    it('keeps a present-but-unparseable "Securities Bought" value rejectable', () => {
        const summary = extractMeaningfulInformation(buildAnnualLines(['Securities Bought', 'N/A']));
        expect(summary.espp.bought).toBeUndefined();

        const excelRaw = translateFidelityReports([summary]);
        expect(excelRaw.esppStocks).toHaveLength(1);

        expect(() => generate(makeGeneratorInput(excelRaw)))
            .toThrow(expect.objectContaining({ code: INVALID_ESPP_GAIN }));
    });

    it('marks the unavailable annual entry so year filtering cannot drop it', () => {
        const summary = extractMeaningfulInformation(buildAnnualLines(['Securities Bought', 'N/A']));
        const excelRaw = translateFidelityReports([summary]);

        expect(excelRaw.esppStocks[0].invalidEsppData).toBe(true);

        // Selecting an unrelated year must still reach generate(), not silently drop the entry.
        const filtered = filterByYears(excelRaw, ['2024']);
        expect(filtered.esppStocks).toHaveLength(1);
        expect(() => generate(makeGeneratorInput(filtered)))
            .toThrow(expect.objectContaining({ code: INVALID_ESPP_GAIN }));
    });
});
