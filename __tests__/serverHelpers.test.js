const {
    getFoundYears,
    getESPPCount,
    filterByYears,
    sendExcelGenerationError,
} = require('../serverHelpers');
const { INVALID_ESPP_GAIN } = require('../esppGainValidator');

describe('serverHelpers', () => {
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
    });
});
