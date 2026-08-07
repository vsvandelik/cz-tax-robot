const {
    getFoundYears,
    getESPPCount,
    getYearFromDate,
    filterByYears,
    sendExcelGenerationError,
    generateAndStoreExcel,
    recordExcelGenerationFailure,
    buildJsonOutput,
    buildExchangeRatesForYears,
    getCurrencyRequirementsForYears,
    getUnavailableSelectedYears,
    resolveSelectYearsRequest,
    isCzkDenominatedSource,
    resolveXlsxResponse,
} = require('../serverHelpers');
const { INVALID_ESPP_GAIN } = require('../esppGainValidator');

describe('serverHelpers', () => {
    describe('getYearFromDate', () => {
        it.each([
            ['a normalized date', '03-15-2025', '2025'],
            ['a slash date', '01/12/2025', '2025'],
            ['a statement period', 'January 1, 2025 - March 31, 2025', '2025'],
        ])('should read the year from %s', (_description, value, expected) => {
            expect(getYearFromDate(value)).toBe(expected);
        });

        // A translated entry can legitimately reach these helpers without a usable date (an
        // upstream parser/translator gap, or a partially built raw object). Returning null keeps
        // the entry out of the year lists instead of crashing the whole upload.
        it.each([
            ['undefined', undefined],
            ['null', null],
            ['a number', 20250112],
            ['an object', { year: '2025' }],
            ['an array', ['2025']],
            ['a boolean', true],
            ['a string without a year', 'Quarterly Statement'],
        ])('should return null for %s instead of throwing', (_description, value) => {
            expect(() => getYearFromDate(value)).not.toThrow();
            expect(getYearFromDate(value)).toBeNull();
        });
    });

    describe('sendExcelGenerationError', () => {
        const createResponse = () => {
            const res = {
                status: jest.fn(),
                json: jest.fn(),
            };
            res.status.mockReturnValue(res);
            return res;
        };

        it('should return HTTP 400 for an invalid ESPP gain', () => {
            const res = createResponse();
            const error = { code: INVALID_ESPP_GAIN, message: 'invalid gain' };

            sendExcelGenerationError(res, error);

            expect(res.status).toHaveBeenCalledWith(400);
            expect(res.json).toHaveBeenCalledWith({ error: 'invalid gain' });
        });

        it('should return HTTP 500 for a different error code', () => {
            const res = createResponse();
            const error = new Error('unexpected');
            error.code = 'DIFFERENT_ERROR';

            sendExcelGenerationError(res, error);

            expect(res.status).toHaveBeenCalledWith(500);
            expect(res.json).toHaveBeenCalledWith({ error: 'unexpected' });
        });

        it.each([null, undefined])(
            'should return a generic HTTP 500 response for %p',
            error => {
                const res = createResponse();

                sendExcelGenerationError(res, error);

                expect(res.status).toHaveBeenCalledWith(500);
                expect(res.json).toHaveBeenCalledWith({
                    error: 'Unexpected error generating Excel',
                });
            }
        );

        it('should return a generic HTTP 500 response for a thrown string (no usable .message)', () => {
            const res = createResponse();

            sendExcelGenerationError(res, 'boom');

            expect(res.status).toHaveBeenCalledWith(500);
            expect(res.json).toHaveBeenCalledWith({
                error: 'Unexpected error generating Excel',
            });
        });

        it('should return a generic HTTP 500 response for a plain object without a message', () => {
            const res = createResponse();

            sendExcelGenerationError(res, {});

            expect(res.status).toHaveBeenCalledWith(500);
            expect(res.json).toHaveBeenCalledWith({
                error: 'Unexpected error generating Excel',
            });
        });

        it('should return a generic HTTP 500 response for an object with an empty string message', () => {
            const res = createResponse();

            sendExcelGenerationError(res, { message: '   ' });

            expect(res.status).toHaveBeenCalledWith(500);
            expect(res.json).toHaveBeenCalledWith({
                error: 'Unexpected error generating Excel',
            });
        });
    });

    describe('getFoundYears', () => {
        it('should return only one year when all dates match', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [{ date: '06-15-2025' }],
                esppStocks: [{ date: '01-12-2025' }],
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should include other years when a stock date differs', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2020' }],
                dividends: [{ date: '06-15-2025' }],
                esppStocks: [{ date: '01-12-2025' }],
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2020');
            expect(years).toContain('2025');
        });

        it('should include other years when a dividend date differs', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [{ date: '06-15-2019' }],
                esppStocks: [{ date: '01-12-2025' }],
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2019');
            expect(years).toContain('2025');
        });

        it('should include other years when an ESPP date differs', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [{ date: '06-15-2025' }],
                esppStocks: [{ date: '01-12-2018' }],
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2018');
            expect(years).toContain('2025');
        });

        it('should return empty array when all arrays are empty', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
            };
            expect(getFoundYears(excelRaw)).toEqual([]);
        });

        // Regression coverage for the retry flow: callers (the select-years route) must derive
        // status.foundYears from the pristine excelRaw, not from a narrower filtered selection —
        // otherwise a successful narrower generation would permanently hide the other years found
        // in the upload from a later attempt to widen the selection.
        it('should keep reporting the full set of years from the pristine data even after filtering to a narrower selection', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2024' }, { date: '06-15-2025' }],
                dividends: [],
                esppStocks: [],
            };
            const filtered = filterByYears(excelRaw, ['2024']);

            expect(getFoundYears(filtered)).toEqual(['2024']);
            expect(getFoundYears(excelRaw)).toEqual(['2024', '2025']);
        });

        it('should include year from COI data', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                coi: { year: '2025' },
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should include COI year alongside other years', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2024' }],
                dividends: [],
                esppStocks: [],
                coi: { year: '2025' },
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2024');
            expect(years).toContain('2025');
        });

        it('should not duplicate COI year if already present', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                esppStocks: [],
                coi: { year: '2025' },
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should include year from crypto transactions', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '02-20-2024' },
                    ],
                },
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should include multiple years from crypto transactions', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '02-20-2024' },
                        { dateSold: '05-15-2024', dateAcquired: '01-01-2022' },
                    ],
                },
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2024');
            expect(years).toContain('2025');
        });

        it('should not duplicate crypto year if already present in stocks', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '02-20-2024' },
                    ],
                },
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should handle null crypto gracefully', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                esppStocks: [],
                crypto: null,
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should handle crypto with empty transactions array', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: { transactions: [] },
            };
            expect(getFoundYears(excelRaw)).toEqual([]);
        });

        it('should include year from income transactions date', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [],
                    incomeTransactions: [
                        { date: '02-16-2025', asset: 'ADA', amount: 4.8, value: 3.57, type: 'Reward' },
                    ],
                },
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should include income transaction year alongside capital gains year', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2024', dateAcquired: '01-01-2022', asset: 'ETH' },
                    ],
                    incomeTransactions: [
                        { date: '02-16-2025', asset: 'ADA', amount: 4.8, value: 3.57, type: 'Reward' },
                    ],
                },
            };
            const years = getFoundYears(excelRaw);
            expect(years).toContain('2024');
            expect(years).toContain('2025');
        });

        it('should return sorted unique years across all entry types', () => {
            const excelRaw = {
                stocks: [
                    { date: '03-15-2025' },
                    { date: '03-15-2020' },
                ],
                dividends: [{ date: '06-15-2019' }],
                esppStocks: [{ date: '01-12-2020' }],
            };
            const years = getFoundYears(excelRaw);
            expect(years).toEqual(['2019', '2020', '2025']);
        });

        it('should deduplicate years', () => {
            const excelRaw = {
                stocks: [
                    { date: '03-15-2025' },
                    { date: '06-15-2025' },
                ],
                dividends: [],
                esppStocks: [],
            };
            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should ignore ESPP entries marked invalidEsppData', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                // A parser placeholder whose fallback date names the statement period, not the
                // purchase: offering 2018 as a selectable year would be misleading.
                esppStocks: [
                    { date: '01-12-2025' },
                    { date: 'Unknown ESPP purchase (January 1, 2018 - March 31, 2018)', invalidEsppData: true },
                ],
            };

            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should not invent a year from a marked ESPP entry alone', () => {
            const excelRaw = {
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                esppStocks: [{ date: '01-12-2020', invalidEsppData: true }],
            };

            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });

        it('should fall back to a marked ESPP year when nothing else offers one', () => {
            const excelRaw = {
                stocks: [],
                dividends: [],
                // Without this fallback the UI would offer no year at all, so the upload could
                // never reach generate() and the actionable INVALID_ESPP_GAIN error.
                esppStocks: [{ date: 'Unknown ESPP purchase (January 1, 2025 - March 31, 2025)', invalidEsppData: true }],
            };

            expect(getFoundYears(excelRaw)).toEqual(['2025']);
        });
    });

    describe('getESPPCount', () => {
        it('should return 0 for empty esppStocks', () => {
            const excelRaw = { esppStocks: [] };
            expect(getESPPCount(excelRaw, ['2025'])).toBe(0);
        });

        it('should count all entries when all dates match selected years', () => {
            const excelRaw = {
                esppStocks: [
                    { date: '01-12-2025' },
                    { date: '04-12-2025' },
                    { date: '07-12-2025' },
                    { date: '10-12-2025' },
                ],
            };
            expect(getESPPCount(excelRaw, ['2025'])).toBe(4);
        });

        it('should return 0 when no dates match selected years', () => {
            const excelRaw = {
                esppStocks: [
                    { date: '01-12-2020' },
                    { date: '04-12-2020' },
                ],
            };
            expect(getESPPCount(excelRaw, ['2025'])).toBe(0);
        });

        it('should count only matching dates in a mixed set', () => {
            const excelRaw = {
                esppStocks: [
                    { date: '01-12-2025' },
                    { date: '04-12-2020' },
                    { date: '07-12-2025' },
                ],
            };
            expect(getESPPCount(excelRaw, ['2025'])).toBe(2);
        });

        it('should count entries matching any of the selected years', () => {
            const excelRaw = {
                esppStocks: [
                    { date: '01-12-2024' },
                    { date: '04-12-2025' },
                    { date: '07-12-2023' },
                ],
            };
            expect(getESPPCount(excelRaw, ['2024', '2025'])).toBe(2);
        });

        it('should not count entries marked invalidEsppData', () => {
            const excelRaw = {
                esppStocks: [
                    { date: '01-12-2025' },
                    // A marked placeholder is unreadable data, not a countable purchase; it still
                    // survives filterByYears so validation can reject it.
                    { date: '04-12-2025', invalidEsppData: true },
                ],
            };

            expect(getESPPCount(excelRaw, ['2025'])).toBe(1);
        });

        it.each([
            ['a missing date', {}],
            ['a null date', { date: null }],
            ['an undefined date', { date: undefined }],
            ['a numeric date', { date: 20250112 }],
        ])('should not throw for an entry with %s', (_description, entry) => {
            const excelRaw = { esppStocks: [{ date: '01-12-2025' }, entry] };

            expect(() => getESPPCount(excelRaw, ['2025'])).not.toThrow();
            // The dateless entry carries no year, so it counts for none.
            expect(getESPPCount(excelRaw, ['2025'])).toBe(1);
        });
    });

    describe('filterByYears', () => {
        it('should keep only entries for selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [
                    { date: '03-15-2024' },
                    { date: '06-15-2025' },
                ],
                dividends: [
                    { date: '01-10-2024' },
                    { date: '07-20-2025' },
                    { date: '12-31-2023' },
                ],
                esppStocks: [
                    { date: '01-12-2025' },
                ],
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.stocks).toHaveLength(1);
            expect(result.stocks[0].date).toBe('06-15-2025');
            expect(result.dividends).toHaveLength(1);
            expect(result.dividends[0].date).toBe('07-20-2025');
            expect(result.esppStocks).toHaveLength(1);
        });

        it('should retain ESPP entries marked invalidEsppData regardless of their year', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [
                    { date: '01-12-2024' },
                    { date: 'Unknown ESPP purchase (December 1, 2024 - February 28, 2025)', invalidEsppData: true },
                    { date: '01-12-2025' },
                ],
            };

            const result = filterByYears(excelRaw, ['2025']);

            // The marked entry must survive so validateEsppGains can reject it with an
            // actionable error instead of the workbook silently omitting the purchase.
            expect(result.esppStocks).toHaveLength(2);
            expect(result.esppStocks[0].invalidEsppData).toBe(true);
            expect(result.esppStocks[1].date).toBe('01-12-2025');
        });

        it('should retain a marked ESPP entry whose date carries no year at all', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [
                    { date: 'Unknown ESPP purchase (Quarterly Statement)', invalidEsppData: true },
                ],
            };

            const result = filterByYears(excelRaw, ['2025']);

            expect(result.esppStocks).toHaveLength(1);
        });

        it('should still filter valid ESPP entries by year when a marked entry is present', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [
                    { date: '01-12-2023', gainFromPurchase: 10 },
                    { date: 'Unknown ESPP purchase (January 1, 2023 - March 31, 2023)', invalidEsppData: true },
                ],
            };

            const result = filterByYears(excelRaw, ['2025']);

            expect(result.esppStocks).toHaveLength(1);
            expect(result.esppStocks[0].invalidEsppData).toBe(true);
        });

        it('should keep entries for multiple selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [
                    { date: '03-15-2023' },
                    { date: '03-15-2024' },
                    { date: '06-15-2025' },
                ],
                dividends: [],
                esppStocks: [],
            };
            const result = filterByYears(excelRaw, ['2024', '2025']);
            expect(result.stocks).toHaveLength(2);
        });

        it('should return empty arrays if no entries match', () => {
            const excelRaw = {
                inputs: {},
                stocks: [{ date: '03-15-2020' }],
                dividends: [{ date: '06-15-2020' }],
                esppStocks: [{ date: '01-12-2020' }],
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.stocks).toHaveLength(0);
            expect(result.dividends).toHaveLength(0);
            expect(result.esppStocks).toHaveLength(0);
        });

        it('should preserve inputs and other properties', () => {
            const excelRaw = {
                inputs: { getExchangeRateForDay: () => 22 },
                stocks: [],
                dividends: [],
                esppStocks: [],
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.inputs.getExchangeRateForDay).toBeDefined();
        });

        it('should handle empty selectedYears array', () => {
            const excelRaw = {
                inputs: {},
                stocks: [{ date: '03-15-2025' }],
                dividends: [],
                esppStocks: [],
            };
            const result = filterByYears(excelRaw, []);
            expect(result.stocks).toHaveLength(0);
        });

        it('should include COI when its year matches selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                coi: { year: '2025', grossIncome: 3408813 },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.coi).not.toBeNull();
            expect(result.coi.grossIncome).toBe(3408813);
        });

        it('should exclude COI when its year does not match selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                coi: { year: '2024', grossIncome: 3408813 },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.coi).toBeNull();
        });

        it('should handle null COI in filterByYears', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                coi: null,
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.coi).toBeNull();
        });

        it('should keep crypto transactions matching selected year', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '02-20-2024', asset: 'ETH' },
                        { dateSold: '05-15-2024', dateAcquired: '01-01-2022', asset: 'BTC' },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto.transactions).toHaveLength(1);
            expect(result.crypto.transactions[0].asset).toBe('ETH');
        });

        it('should keep crypto transactions for multiple selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '01-01-2023', asset: 'ETH' },
                        { dateSold: '05-15-2024', dateAcquired: '01-01-2022', asset: 'BTC' },
                        { dateSold: '03-10-2023', dateAcquired: '01-01-2021', asset: 'ADA' },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2024', '2025']);
            expect(result.crypto.transactions).toHaveLength(2);
        });

        it('should return empty transactions when no crypto dates match', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2023', dateAcquired: '01-01-2021', asset: 'ETH' },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto.transactions).toHaveLength(0);
        });

        it('should pass through null crypto as null', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: null,
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto).toBeNull();
        });

        it('should preserve crypto object structure after filtering', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '01-01-2023', asset: 'ETH', gain: 100 },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto).not.toBeNull();
            expect(result.crypto.transactions[0].gain).toBe(100);
        });

        it('should keep income transactions matching selected year', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [],
                    incomeTransactions: [
                        { date: '02-16-2025', asset: 'ADA', amount: 4.8, value: 3.57, type: 'Reward' },
                        { date: '03-10-2024', asset: 'ETH', amount: 0.05, value: 80, type: 'Staking' },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto.incomeTransactions).toHaveLength(1);
            expect(result.crypto.incomeTransactions[0].asset).toBe('ADA');
        });

        it('should exclude income transactions from non-selected years', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [],
                    incomeTransactions: [
                        { date: '01-01-2023', asset: 'BTC', amount: 0.001, value: 20, type: 'Mining' },
                    ],
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto.incomeTransactions).toHaveLength(0);
        });

        it('should handle missing incomeTransactions field gracefully', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', dateAcquired: '01-01-2023', asset: 'ETH', gain: 100 },
                    ],
                    // incomeTransactions intentionally absent
                },
            };
            const result = filterByYears(excelRaw, ['2025']);
            expect(result.crypto.incomeTransactions).toEqual([]);
        });

        // Any entry can reach filtering without a usable date. Filtering must drop it instead of
        // throwing, so one malformed row never aborts an otherwise complete upload.
        it.each([
            ['a missing date', {}],
            ['a null date', { date: null }],
            ['a numeric date', { date: 20250112 }],
        ])('should not throw for stocks/dividends with %s', (_description, entry) => {
            const excelRaw = {
                inputs: {},
                stocks: [{ date: '03-15-2025' }, entry],
                dividends: [{ date: '06-15-2025' }, entry],
                esppStocks: [],
            };

            let result;
            expect(() => { result = filterByYears(excelRaw, ['2025']); }).not.toThrow();
            expect(result.stocks).toHaveLength(1);
            expect(result.dividends).toHaveLength(1);
        });

        it.each([
            ['a missing date', {}],
            ['a null date', { date: null }],
            ['a numeric date', { date: 20250112 }],
        ])('should not throw for an unmarked ESPP entry with %s', (_description, entry) => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [{ date: '01-12-2025' }, entry],
            };

            let result;
            expect(() => { result = filterByYears(excelRaw, ['2025']); }).not.toThrow();
            expect(result.esppStocks).toHaveLength(1);
        });

        it('should not throw for crypto transactions missing dates', () => {
            const excelRaw = {
                inputs: {},
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '01-09-2025', asset: 'ETH', gain: 100 },
                        { asset: 'BTC', gain: 50 },
                        { dateSold: null, asset: 'SOL', gain: 10 },
                    ],
                    incomeTransactions: [
                        { date: '02-16-2025', asset: 'ADA' },
                        { asset: 'DOT' },
                        { date: null, asset: 'XRP' },
                    ],
                },
            };

            let result;
            expect(() => { result = filterByYears(excelRaw, ['2025']); }).not.toThrow();
            expect(result.crypto.transactions).toHaveLength(1);
            expect(result.crypto.incomeTransactions).toHaveLength(1);
        });

        it('should not throw in getFoundYears for dateless entries of any kind', () => {
            const excelRaw = {
                stocks: [{}, { date: null }],
                dividends: [{ date: 20250112 }],
                esppStocks: [{}],
                crypto: {
                    transactions: [{ asset: 'ETH' }],
                    incomeTransactions: [{ asset: 'ADA' }],
                },
            };

            let years;
            expect(() => { years = getFoundYears(excelRaw); }).not.toThrow();
            expect(years).toEqual([]);
        });
    });

    describe('generateAndStoreExcel', () => {
        // Regression coverage for the retry flow: the pristine excelRaw prepared once per upload
        // must stay untouched so a later attempt can widen the year selection, and a failed
        // generation must leave the previously generated workbook/selection intact.
        it('should store the filtered data as excelSelected and the workbook as excel', () => {
            const pristineRaw = { stocks: [], dividends: [], esppStocks: [] };
            const report = { output: { excelRaw: pristineRaw, excel: {} } };
            const filtered = { stocks: [], dividends: [], esppStocks: [] };
            const workbook = { write: jest.fn() };
            const generateExcel = jest.fn().mockReturnValue(workbook);

            const result = generateAndStoreExcel(report, filtered, generateExcel);

            expect(generateExcel).toHaveBeenCalledWith(filtered);
            expect(result).toBe(workbook);
            expect(report.output.excelSelected).toBe(filtered);
            expect(report.output.excel).toBe(workbook);
        });

        it('should never overwrite the pristine excelRaw', () => {
            const pristineRaw = { stocks: [{ date: '01-01-2024' }], dividends: [], esppStocks: [] };
            const report = { output: { excelRaw: pristineRaw, excel: {} } };
            const filtered = { stocks: [], dividends: [], esppStocks: [] };

            generateAndStoreExcel(report, filtered, () => ({ write: jest.fn() }));

            expect(report.output.excelRaw).toBe(pristineRaw);
        });

        it('should clear a previously recorded excelError on a successful generation', () => {
            const report = {
                output: {
                    excelRaw: { stocks: [], dividends: [], esppStocks: [] },
                    excel: {},
                    excelError: 'previous failure',
                },
            };

            generateAndStoreExcel(report, { stocks: [] }, () => ({ write: jest.fn() }));

            expect(report.output.excelError).toBeNull();
        });

        it('should preserve the previous workbook, selection and raw data when the generator throws', () => {
            const originalRaw = { stocks: [{ date: '01-01-2024' }], dividends: [], esppStocks: [] };
            const originalSelected = { stocks: [], dividends: [], esppStocks: [] };
            const originalExcel = { write: jest.fn() };
            const report = {
                output: {
                    excelRaw: originalRaw,
                    excelSelected: originalSelected,
                    excel: originalExcel,
                },
            };
            const filtered = { stocks: [{ date: '01-01-2025' }], dividends: [], esppStocks: [] };
            const error = new Error('generation failed');
            const generateExcel = jest.fn().mockImplementation(() => { throw error; });

            expect(() => generateAndStoreExcel(report, filtered, generateExcel)).toThrow(error);

            expect(report.output.excelRaw).toBe(originalRaw);
            expect(report.output.excelSelected).toBe(originalSelected);
            expect(report.output.excel).toBe(originalExcel);
        });

        // recordExcelGenerationFailure is now the single owner of excelError/status.excel: a
        // failed generateExcel call must only rethrow, leaving those fields for the caller's catch
        // block to record.
        it('should not record excelError itself on a failed generation, only rethrow', () => {
            const originalExcel = { write: jest.fn() };
            const report = { output: { excelRaw: {}, excel: originalExcel } };
            const generateExcel = () => { throw new Error('Invalid ESPP gain'); };

            expect(() => generateAndStoreExcel(report, {}, generateExcel)).toThrow('Invalid ESPP gain');

            expect(report.output.excelError).toBeUndefined();
            expect(report.output.excel).toBe(originalExcel);
        });

        // The whole point of keeping excelRaw pristine: the second attempt filters the complete
        // upload again, so the user can add a year that the first (narrower) run left out.
        it('should let a repeated generation widen the selected years from the pristine raw data', () => {
            const pristineRaw = {
                inputs: {},
                stocks: [{ date: '03-15-2024' }, { date: '06-15-2025' }],
                dividends: [],
                esppStocks: [],
                coi: null,
                crypto: null,
            };
            const report = { output: { excelRaw: pristineRaw, excel: {} } };
            const generateExcel = jest.fn(filtered => ({ write: jest.fn(), filtered }));

            generateAndStoreExcel(report, filterByYears(report.output.excelRaw, ['2024']), generateExcel);
            expect(report.output.excelSelected.stocks).toHaveLength(1);

            generateAndStoreExcel(
                report,
                filterByYears(report.output.excelRaw, ['2024', '2025']),
                generateExcel
            );

            expect(report.output.excelSelected.stocks).toHaveLength(2);
            expect(report.output.excelRaw).toBe(pristineRaw);
        });

        // A failed retry must not cost the user the workbook they already downloaded once, and
        // the next success must clear the stale diagnostics. excelError is recorded by the
        // caller (via recordExcelGenerationFailure) rather than by generateAndStoreExcel itself.
        it('should keep the previous workbook on a failed retry and clear the error on the next success', () => {
            const pristineRaw = { inputs: {}, stocks: [], dividends: [], esppStocks: [], coi: null, crypto: null };
            const report = { output: { excelRaw: pristineRaw, excel: {} } };
            const firstWorkbook = { write: jest.fn() };

            generateAndStoreExcel(report, filterByYears(pristineRaw, ['2024']), () => firstWorkbook);

            expect(() => generateAndStoreExcel(report, filterByYears(pristineRaw, ['2025']), () => {
                throw new Error('boom');
            })).toThrow('boom');

            expect(report.output.excel).toBe(firstWorkbook);

            const secondWorkbook = { write: jest.fn() };
            generateAndStoreExcel(report, filterByYears(pristineRaw, ['2024']), () => secondWorkbook);

            expect(report.output.excel).toBe(secondWorkbook);
            expect(report.output.excelError).toBeNull();
        });
    });

    describe('recordExcelGenerationFailure', () => {
        // Single owner of what a failed generation attempt means for status.excel and excelError,
        // used both by the select-years route catch and the prepare-data catch.
        it('should record the error message as excelError', () => {
            const report = { status: { excel: 'generating-excel' }, output: { excel: {} } };

            recordExcelGenerationFailure(report, new Error('Invalid ESPP gain'));

            expect(report.output.excelError).toBe('Invalid ESPP gain');
        });

        it('should fall back to a generic message for an error without a usable message', () => {
            const report = { status: { excel: 'generating-excel' }, output: { excel: {} } };

            recordExcelGenerationFailure(report, {});

            expect(report.output.excelError).toBe('Unexpected error generating Excel');
        });

        it('should fall back to a generic message for a non-Error rejection (e.g. a thrown string)', () => {
            const report = { status: { excel: 'generating-excel' }, output: { excel: {} } };

            recordExcelGenerationFailure(report, 'boom');

            expect(report.output.excelError).toBe('Unexpected error generating Excel');
        });

        it('should set status.excel to "failed" when no usable previous workbook exists', () => {
            const report = { status: { excel: 'generating-excel' }, output: { excel: {} } };

            recordExcelGenerationFailure(report, new Error('boom'));

            expect(report.status.excel).toBe('failed');
        });

        // The core retry-safety guarantee: a failed retry must not take away a report the user
        // could already download, so a usable previous workbook keeps status.excel at 'done'.
        it('should keep status.excel as "done" when a usable previous workbook exists', () => {
            const previousWorkbook = { write: jest.fn() };
            const report = {
                status: { excel: 'generating-excel', selectedYears: ['2024'] },
                output: { excel: previousWorkbook, excelSelected: { stocks: [] } },
            };

            recordExcelGenerationFailure(report, new Error('boom'));

            expect(report.status.excel).toBe('done');
            expect(report.output.excelError).toBe('boom');
        });

        it('should preserve excelSelected and status.selectedYears when a usable previous workbook exists', () => {
            const previousWorkbook = { write: jest.fn() };
            const previousSelected = { stocks: [] };
            const report = {
                status: { excel: 'generating-excel', selectedYears: ['2024'] },
                output: { excel: previousWorkbook, excelSelected: previousSelected },
            };

            recordExcelGenerationFailure(report, new Error('boom'));

            expect(report.output.excelSelected).toBe(previousSelected);
            expect(report.status.selectedYears).toEqual(['2024']);
        });

        it('should never mutate the workbook, raw data or selection', () => {
            const previousWorkbook = { write: jest.fn() };
            const pristineRaw = { stocks: [] };
            const previousSelected = { stocks: [] };
            const report = {
                status: { excel: 'generating-excel' },
                output: { excel: previousWorkbook, excelRaw: pristineRaw, excelSelected: previousSelected },
            };

            recordExcelGenerationFailure(report, new Error('boom'));

            expect(report.output.excel).toBe(previousWorkbook);
            expect(report.output.excelRaw).toBe(pristineRaw);
            expect(report.output.excelSelected).toBe(previousSelected);
        });

        it('should not treat an object without a write function as a usable previous workbook', () => {
            const report = { status: { excel: 'generating-excel' }, output: { excel: {} } };

            recordExcelGenerationFailure(report, new Error('boom'));

            expect(report.status.excel).toBe('failed');
        });
    });

    describe('buildJsonOutput', () => {
        const baseOutput = () => ({
            fidelity: { a: 1 },
            morganStanley: { b: 2 },
            morganStanleyNew: { c: 3 },
            degiro: { d: 4 },
            coi: { year: '2025' },
            crypto: { transactions: [] },
        });

        it('should expose the pristine excelRaw while awaiting year selection', () => {
            const excelRaw = { stocks: [{ date: '01-01-2024' }] };
            const output = { ...baseOutput(), excelRaw };

            expect(buildJsonOutput(output).excelRaw).toBe(excelRaw);
        });

        it('should expose excelSelected as excelRaw after a successful year selection', () => {
            const excelRaw = { stocks: [{ date: '01-01-2024' }, { date: '01-01-2025' }] };
            const excelSelected = { stocks: [{ date: '01-01-2025' }] };
            const output = { ...baseOutput(), excelRaw, excelSelected };

            expect(buildJsonOutput(output).excelRaw).toBe(excelSelected);
        });

        it('should pass the parser outputs through unchanged', () => {
            const output = { ...baseOutput(), excelRaw: null };

            expect(buildJsonOutput(output)).toEqual({
                fidelity: { a: 1 },
                morganStanley: { b: 2 },
                morganStanleyNew: { c: 3 },
                degiro: { d: 4 },
                coi: { year: '2025' },
                crypto: { transactions: [] },
                excelRaw: null,
            });
        });

        it('should not leak the internal excel/excelSelected/excelError fields', () => {
            const output = {
                ...baseOutput(),
                excelRaw: {},
                excelSelected: {},
                excel: { write: jest.fn() },
                excelError: 'boom',
            };

            const json = buildJsonOutput(output);

            expect(json.excel).toBeUndefined();
            expect(json.excelSelected).toBeUndefined();
            expect(json.excelError).toBeUndefined();
        });
    });

    describe('resolveXlsxResponse', () => {
        it('should report a 404 when the report is absent', () => {
            expect(resolveXlsxResponse(undefined)).toEqual({
                type: 'not-found',
                status: 404,
                error: 'Report not found',
            });
        });

        it('should report a 409 when no excel output exists yet', () => {
            expect(resolveXlsxResponse({ output: {} })).toEqual({
                type: 'not-ready',
                status: 409,
                error: 'Report not generated yet',
            });
        });

        // The report starts life with `excel: {}` and a failed run leaves the previous value in
        // place, so "has an excel field" is not the same as "has a writable workbook".
        it.each([
            ['an empty placeholder object', {}],
            ['a plain error string', 'generation failed'],
            ['null', null],
            ['an object whose write is not a function', { write: 'nope' }],
        ])('should report a 409 when output.excel is %s', (_description, excel) => {
            expect(resolveXlsxResponse({ output: { excel } })).toEqual({
                type: 'not-ready',
                status: 409,
                error: 'Report not generated yet',
            });
        });

        it('should report the workbook as ready when it can be written', () => {
            const workbook = { write: jest.fn() };

            expect(resolveXlsxResponse({ output: { excel: workbook } })).toEqual({
                type: 'ready',
                status: 200,
                workbook,
            });
        });
    });

    describe('buildExchangeRatesForYears', () => {
        const CONFIGURED_RATES = {
            '2025': { usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75' },
            '2024': { usdCzk: 23.28, eurCzk: 25.16, gfrInstruction: 'Pokyn GFŘ-D-66' },
            '2023': { usdCzk: 'unknown', eurCzk: 'unknown' },
        };

        it('should pass the configured rates through for a known year', () => {
            const { exchangeRatesForYears } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2025']);

            expect(exchangeRatesForYears['2025']).toMatchObject({ usdCzk: 21.84, eurCzk: 24.66 });
        });

        // The workbook cites the official GFŘ instruction per tax year, so the instruction that
        // published a year's rates has to travel with those rates instead of being re-derived.
        it('should carry the GFŘ instruction of each configured year to the generator', () => {
            const { exchangeRatesForYears } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2024', '2025']);

            expect(exchangeRatesForYears['2024'].gfrInstruction).toBe('Pokyn GFŘ-D-66');
            expect(exchangeRatesForYears['2025'].gfrInstruction).toBe('Pokyn GFŘ-D-75');
        });

        it('should zero out unknown rates, warn, and carry no instruction for that year', () => {
            const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2023']);

            expect(exchangeRatesForYears['2023']).toMatchObject({ usdCzk: 0, eurCzk: 0 });
            expect(exchangeRatesForYears['2023'].gfrInstruction).toBeUndefined();
            expect(warnings).toHaveLength(1);
            expect(warnings[0]).toContain('2023');
        });

        it('should zero out a year missing from config, warn, and carry no instruction', () => {
            const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2019']);

            expect(exchangeRatesForYears['2019']).toMatchObject({ usdCzk: 0, eurCzk: 0 });
            expect(exchangeRatesForYears['2019'].gfrInstruction).toBeUndefined();
            expect(warnings).toHaveLength(1);
            expect(warnings[0]).toContain('2019');
        });

        // A year whose rates were published but whose instruction was never recorded must not
        // inherit another year's instruction: the generator has to see the gap.
        it('should leave gfrInstruction undefined for a rated year with no recorded instruction', () => {
            const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(
                { '2026': { usdCzk: 22.0, eurCzk: 25.0 } },
                ['2026']
            );

            expect(exchangeRatesForYears['2026']).toMatchObject({ usdCzk: 22.0, eurCzk: 25.0 });
            expect(exchangeRatesForYears['2026'].gfrInstruction).toBeUndefined();
            expect(warnings).toEqual([]);
        });

        it('should ignore a blank instruction rather than citing an empty pokyn', () => {
            const { exchangeRatesForYears } = buildExchangeRatesForYears(
                { '2026': { usdCzk: 22.0, eurCzk: 25.0, gfrInstruction: '   ' } },
                ['2026']
            );

            expect(exchangeRatesForYears['2026'].gfrInstruction).toBeUndefined();
        });

        it('should build every selected year and collect one warning per unusable year', () => {
            const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(
                CONFIGURED_RATES,
                ['2023', '2024', '2019']
            );

            expect(Object.keys(exchangeRatesForYears).sort()).toEqual(['2019', '2023', '2024']);
            expect(warnings).toHaveLength(2);
        });

        it('should not mutate the config it reads from', () => {
            const config = { '2025': { usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75' } };
            const { exchangeRatesForYears } = buildExchangeRatesForYears(config, ['2025']);

            exchangeRatesForYears['2025'].usdCzk = 1;

            expect(config['2025'].usdCzk).toBe(21.84);
        });

        // Only the currencies a year actually converts may drive its warnings: a crypto-only year
        // must not be reported as unusable because the USD rate is missing, and a Degiro/COI-only
        // year converts nothing at all.
        describe('currency relevance', () => {
            const REQUIRE = (needsUsd, needsEur) => ({ needsUsd, needsEur });

            it('should carry the per-year currency requirements to the generator', () => {
                const { exchangeRatesForYears } = buildExchangeRatesForYears(
                    CONFIGURED_RATES,
                    ['2025'],
                    { '2025': REQUIRE(true, false) }
                );

                expect(exchangeRatesForYears['2025'].needsUsd).toBe(true);
                expect(exchangeRatesForYears['2025'].needsEur).toBe(false);
            });

            it('should default to requiring both currencies when no requirements are supplied', () => {
                const { exchangeRatesForYears } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2025']);

                expect(exchangeRatesForYears['2025'].needsUsd).toBe(true);
                expect(exchangeRatesForYears['2025'].needsEur).toBe(true);
            });

            it('should default to requiring both currencies for a year absent from the requirements map', () => {
                const { exchangeRatesForYears } = buildExchangeRatesForYears(
                    CONFIGURED_RATES,
                    ['2025'],
                    {}
                );

                expect(exchangeRatesForYears['2025'].needsUsd).toBe(true);
                expect(exchangeRatesForYears['2025'].needsEur).toBe(true);
            });

            it('should not warn about an unknown USD rate for a year that only converts EUR', () => {
                const { warnings } = buildExchangeRatesForYears(
                    { '2023': { usdCzk: 'unknown', eurCzk: 24.0 } },
                    ['2023'],
                    { '2023': REQUIRE(false, true) }
                );

                expect(warnings).toEqual([]);
            });

            it('should not warn about an unknown EUR rate for a year that only converts USD', () => {
                const { warnings } = buildExchangeRatesForYears(
                    { '2023': { usdCzk: 22.0, eurCzk: 'unknown' } },
                    ['2023'],
                    { '2023': REQUIRE(true, false) }
                );

                expect(warnings).toEqual([]);
            });

            it('should warn about an unknown EUR rate for a year that converts EUR', () => {
                const { warnings } = buildExchangeRatesForYears(
                    { '2023': { usdCzk: 22.0, eurCzk: 'unknown' } },
                    ['2023'],
                    { '2023': REQUIRE(false, true) }
                );

                expect(warnings).toHaveLength(1);
                expect(warnings[0]).toContain('2023');
            });

            it('should not warn for a year that requires no conversion at all', () => {
                const { exchangeRatesForYears, warnings } = buildExchangeRatesForYears(
                    { '2023': { usdCzk: 'unknown', eurCzk: 'unknown' } },
                    ['2023'],
                    { '2023': REQUIRE(false, false) }
                );

                expect(warnings).toEqual([]);
                expect(exchangeRatesForYears['2023']).toMatchObject({ needsUsd: false, needsEur: false });
            });

            it('should not warn for a year missing from config that requires no conversion', () => {
                const { warnings } = buildExchangeRatesForYears(
                    CONFIGURED_RATES,
                    ['2019'],
                    { '2019': REQUIRE(false, false) }
                );

                expect(warnings).toEqual([]);
            });

            it('should still warn for a year missing from config when a conversion is required', () => {
                const { warnings } = buildExchangeRatesForYears(
                    CONFIGURED_RATES,
                    ['2019'],
                    { '2019': REQUIRE(false, true) }
                );

                expect(warnings).toHaveLength(1);
                expect(warnings[0]).toContain('2019');
            });

            // The warnings are shown to the taxpayer in the browser, not to the maintainer.
            it('should not tell the end user to edit config.json', () => {
                const { warnings } = buildExchangeRatesForYears(CONFIGURED_RATES, ['2023']);

                expect(warnings).toHaveLength(1);
                expect(warnings[0]).not.toContain('config.json');
                expect(warnings[0].toLowerCase()).toContain('before filing');
            });
        });
    });

    // Which currency a tax year actually needs is decided by the data, not by the presence of a
    // Degiro report: Degiro amounts are already CZK, and crypto is the only EUR-denominated source.
    describe('getCurrencyRequirementsForYears', () => {
        const emptyData = (overrides = {}) => ({
            stocks: [],
            dividends: [],
            esppStocks: [],
            coi: null,
            crypto: null,
            ...overrides,
        });

        it('should require USD for Fidelity stocks in a selected year', () => {
            const data = emptyData({
                stocks: [{ date: '03-15-2025', source: 'Fidelity' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        it('should require USD for Fidelity dividends in a selected year', () => {
            const data = emptyData({
                dividends: [{ date: '06-15-2025', source: 'Fidelity' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        it('should require USD for ESPP purchases in a selected year', () => {
            const data = emptyData({
                esppStocks: [{ date: '01-12-2025', source: 'Fidelity' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        it('should require USD for Morgan Stanley stocks in a selected year', () => {
            const data = emptyData({
                stocks: [{ date: '03-15-2025', source: 'MorganStanley' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025']))
                .toEqual({ '2025': { needsUsd: true, needsEur: false } });
        });

        // Degiro statements are already denominated in CZK — the generator copies them through
        // without touching an exchange rate, so they can never make a currency relevant.
        it('should require neither currency for Degiro-only dividends', () => {
            const data = emptyData({
                dividends: [{ date: '06-15-2025', source: 'Degiro' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should not let Degiro entries mask a real USD requirement in the same year', () => {
            const data = emptyData({
                dividends: [
                    { date: '06-15-2025', source: 'Degiro' },
                    { date: '07-15-2025', source: 'Fidelity' },
                ],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        // Crypto is the actual EUR consumer: Koinly FIFO values are EUR-denominated.
        it('should require EUR for crypto capital-gain transactions of a selected year', () => {
            const data = emptyData({
                crypto: {
                    transactions: [{ dateSold: '01-09-2025', dateAcquired: '02-20-2024', gain: 100 }],
                    incomeTransactions: [],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: true },
            });
        });

        it('should require EUR for crypto income transactions of a selected year', () => {
            const data = emptyData({
                crypto: {
                    transactions: [],
                    incomeTransactions: [{ date: '02-16-2025', value: 3.57 }],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: true },
            });
        });

        it('should require both currencies when USD stocks and crypto share a year', () => {
            const data = emptyData({
                stocks: [{ date: '03-15-2025', source: 'Fidelity' }],
                crypto: {
                    transactions: [{ dateSold: '01-09-2025', dateAcquired: '02-20-2024', gain: 100 }],
                    incomeTransactions: [],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: true },
            });
        });

        it('should resolve requirements per year, not for the whole selection', () => {
            const data = emptyData({
                stocks: [{ date: '03-15-2024', source: 'Fidelity' }],
                dividends: [{ date: '06-15-2025', source: 'Degiro' }],
                crypto: {
                    transactions: [{ dateSold: '01-09-2025', dateAcquired: '02-20-2024', gain: 100 }],
                    incomeTransactions: [],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2024', '2025'])).toEqual({
                '2024': { needsUsd: true, needsEur: false },
                '2025': { needsUsd: false, needsEur: true },
            });
        });

        it('should require neither currency for a COI-only year', () => {
            const data = emptyData({ coi: { year: '2025', grossIncome: 1000000 } });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should ignore entries outside the selected years', () => {
            const data = emptyData({
                stocks: [{ date: '03-15-2024', source: 'Fidelity' }],
                crypto: {
                    transactions: [{ dateSold: '01-09-2024', dateAcquired: '02-20-2023', gain: 100 }],
                    incomeTransactions: [],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should return an entry for every selected year even with no data at all', () => {
            expect(getCurrencyRequirementsForYears(emptyData(), ['2024', '2025'])).toEqual({
                '2024': { needsUsd: false, needsEur: false },
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should not throw when the entry arrays are missing entirely', () => {
            expect(() => getCurrencyRequirementsForYears({}, ['2025'])).not.toThrow();
            expect(getCurrencyRequirementsForYears({}, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should not throw for null/undefined data or a missing selection', () => {
            expect(getCurrencyRequirementsForYears(null, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
            expect(getCurrencyRequirementsForYears(undefined, undefined)).toEqual({});
            expect(getCurrencyRequirementsForYears({ stocks: null, crypto: null }, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should not throw for entries without a usable date', () => {
            const data = emptyData({
                stocks: [{ source: 'Fidelity' }, { date: null, source: 'Fidelity' }],
                dividends: [null],
                esppStocks: [{ date: undefined, source: 'Fidelity' }],
                crypto: {
                    transactions: [{ dateAcquired: '01-01-2025' }, null],
                    incomeTransactions: [{ value: 1 }],
                },
            });

            expect(() => getCurrencyRequirementsForYears(data, ['2025'])).not.toThrow();
        });

        // An entry denominated in a foreign currency whose date cannot be read still has to be
        // converted somewhere. Silently dropping it would let a year be declared "needs nothing"
        // and print "all amounts are already in CZK" over data that is not in CZK at all, so an
        // unreadable date conservatively marks that currency for every selected year.
        it('should conservatively require USD for every selected year when a USD entry has no readable year', () => {
            const data = emptyData({
                stocks: [{ date: null, source: 'Fidelity' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2024', '2025'])).toEqual({
                '2024': { needsUsd: true, needsEur: false },
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        it('should conservatively require EUR for every selected year when a crypto entry has no readable year', () => {
            const data = emptyData({
                crypto: {
                    transactions: [{ dateAcquired: '01-01-2025', gain: 1 }],
                    incomeTransactions: [],
                },
            });

            expect(getCurrencyRequirementsForYears(data, ['2024', '2025'])).toEqual({
                '2024': { needsUsd: false, needsEur: true },
                '2025': { needsUsd: false, needsEur: true },
            });
        });

        it('should conservatively require EUR when a crypto income entry has no readable date', () => {
            const data = emptyData({
                crypto: { transactions: [], incomeTransactions: [{ value: 1 }] },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: true },
            });
        });

        it('should not let a dateless Degiro entry demand a USD rate', () => {
            const data = emptyData({
                dividends: [{ date: null, source: 'Degiro' }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        // A marked-invalid ESPP placeholder carries a statement-period fallback date, not a
        // purchase: it must not drive currency requirements. Generation still rejects it.
        it('should ignore an ESPP entry marked invalidEsppData', () => {
            const data = emptyData({
                esppStocks: [{ date: 'January 1, 2025 - March 31, 2025', source: 'Fidelity', invalidEsppData: true }],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: false },
            });
        });

        it('should still require USD for a valid ESPP entry alongside a marked one', () => {
            const data = emptyData({
                esppStocks: [
                    { date: 'January 1, 2025 - March 31, 2025', source: 'Fidelity', invalidEsppData: true },
                    { date: '01-12-2025', source: 'Fidelity' },
                ],
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: true, needsEur: false },
            });
        });

        it('should tolerate crypto without an incomeTransactions array', () => {
            const data = emptyData({
                crypto: { transactions: [{ dateSold: '01-09-2025', gain: 1 }] },
            });

            expect(getCurrencyRequirementsForYears(data, ['2025'])).toEqual({
                '2025': { needsUsd: false, needsEur: true },
            });
        });
    });

    // A year the user did not upload any data for must never reach the generator: it would be
    // given an exchange-rate row, be judged to convert nothing and print the untrue line
    // "no foreign-currency conversion is required — all amounts are already in CZK".
    describe('getUnavailableSelectedYears', () => {
        it('should return nothing when every selected year was found', () => {
            expect(getUnavailableSelectedYears(['2024', '2025'], ['2023', '2024', '2025'])).toEqual([]);
        });

        it('should return the selected years absent from the found years', () => {
            expect(getUnavailableSelectedYears(['2024', '2019'], ['2024', '2025'])).toEqual(['2019']);
        });

        it('should return every unavailable year, deduplicated and in the order selected', () => {
            expect(getUnavailableSelectedYears(['2019', '2018', '2019'], ['2025'])).toEqual(['2019', '2018']);
        });

        it('should compare years as strings so a numeric selection still matches', () => {
            expect(getUnavailableSelectedYears([2025], ['2025'])).toEqual([]);
            expect(getUnavailableSelectedYears([2019], ['2025'])).toEqual(['2019']);
        });

        it('should treat every selected year as unavailable when nothing was found', () => {
            expect(getUnavailableSelectedYears(['2025'], [])).toEqual(['2025']);
        });

        it('should not throw for missing or non-array arguments', () => {
            expect(getUnavailableSelectedYears(undefined, undefined)).toEqual([]);
            expect(getUnavailableSelectedYears(null, null)).toEqual([]);
            expect(getUnavailableSelectedYears(['2025'], null)).toEqual(['2025']);
        });

        it('should not mutate the arrays it reads', () => {
            const selected = ['2019', '2025'];
            const found = ['2025'];
            getUnavailableSelectedYears(selected, found);
            expect(selected).toEqual(['2019', '2025']);
            expect(found).toEqual(['2025']);
        });
    });

    describe('resolveSelectYearsRequest', () => {
        const reportWith = (excelRaw) => ({ status: {}, output: { excelRaw } });
        const rawWithYears = (years) => ({
            stocks: years.map(year => ({ date: `03-15-${year}`, source: 'Fidelity' })),
            dividends: [],
            esppStocks: [],
            coi: null,
            crypto: null,
        });

        it('should report a 404 when the report is gone', () => {
            expect(resolveSelectYearsRequest(null, ['2025'])).toEqual({
                type: 'not-found', status: 404, error: 'Report not found',
            });
        });

        it('should report a 400 when the prepared data is not ready yet', () => {
            const decision = resolveSelectYearsRequest({ status: {}, output: {} }, ['2025']);
            expect(decision.status).toBe(400);
            expect(decision.type).toBe('not-ready');
        });

        it('should report a 400 for a missing or empty selection', () => {
            const report = reportWith(rawWithYears(['2025']));
            [undefined, null, [], '2025', {}].forEach(selection => {
                const decision = resolveSelectYearsRequest(report, selection);
                expect(decision.status).toBe(400);
                expect(decision.type).toBe('invalid-selection');
            });
        });

        it('should accept a selection fully covered by the pristine found years', () => {
            const report = reportWith(rawWithYears(['2024', '2025']));
            const decision = resolveSelectYearsRequest(report, ['2024', '2025']);

            expect(decision.type).toBe('ok');
            expect(decision.status).toBe(200);
            expect(decision.foundYears).toEqual(['2024', '2025']);
            expect(decision.selectedYears).toEqual(['2024', '2025']);
        });

        // Years are compared as strings, so a JSON body carrying numbers is accepted — but every
        // downstream consumer compares against the string `getYearFromDate` returns, so passing
        // the raw numbers on would filter every entry away and leave the workbook claiming the
        // year needed no conversion at all. The decision hands back normalised years instead.
        it('should hand back normalised, deduplicated string years for the caller to use', () => {
            const report = reportWith(rawWithYears(['2024', '2025']));
            const decision = resolveSelectYearsRequest(report, [2025, '2025', 2024]);

            expect(decision.type).toBe('ok');
            expect(decision.selectedYears).toEqual(['2025', '2024']);
        });

        it('should reject a year that is not present in the pristine data with a 400', () => {
            const report = reportWith(rawWithYears(['2025']));
            const decision = resolveSelectYearsRequest(report, ['2025', '2019']);

            expect(decision.type).toBe('unknown-years');
            expect(decision.status).toBe(400);
            expect(decision.error).toContain('2019');
            expect(decision.unavailableYears).toEqual(['2019']);
        });

        it('should reject every selected year when the upload contains no year at all', () => {
            const decision = resolveSelectYearsRequest(reportWith(rawWithYears([])), ['2025']);

            expect(decision.type).toBe('unknown-years');
            expect(decision.status).toBe(400);
            expect(decision.unavailableYears).toEqual(['2025']);
        });

        it('should decide from the pristine excelRaw, not from a narrower previous selection', () => {
            const report = reportWith(rawWithYears(['2024', '2025']));
            report.output.excelSelected = rawWithYears(['2025']);

            expect(resolveSelectYearsRequest(report, ['2024']).type).toBe('ok');
        });

        // A year with no data of its own converts nothing, so the workbook would print
        // "no foreign-currency conversion is required — all amounts are already in CZK" for it.
        // That claim is untrue: there are no amounts at all. The year never reaches the generator.
        it('should stop a data-less year before it can claim its amounts are already in CZK', () => {
            const report = reportWith(rawWithYears(['2025']));
            const decision = resolveSelectYearsRequest(report, ['2020']);

            expect(decision.type).toBe('unknown-years');
            expect(decision.status).toBe(400);
            expect(decision.error).toContain('2020');
            expect(decision.error).toContain('2025');
        });
    });

    describe('isCzkDenominatedSource', () => {
        it('should recognise Degiro statements as already denominated in CZK', () => {
            expect(isCzkDenominatedSource('Degiro')).toBe(true);
        });

        it.each(['Fidelity', 'Morgan Stanley', '', undefined, null])(
            'should not treat %s as a CZK-denominated source',
            (source) => {
                expect(isCzkDenominatedSource(source)).toBe(false);
            }
        );
    });
});
