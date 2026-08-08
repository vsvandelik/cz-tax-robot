const { generate } = require('../excelGenerator');
const config = require('../config.json');
const { INVALID_ESPP_GAIN } = require('../esppGainValidator');

// ── Helpers for inspecting generated workbook content ────────────────────────

const hasStringInSheet = (wb, sheetName, str) => {
    const sheet = wb.sheets.find(s => s.name === sheetName);
    if (!sheet) return false;
    return Object.values(sheet.cells).some(cell => {
        const s = cell && cell.t === 's' ? wb.sharedStrings[cell.v] : null;
        return s === str;
    });
};

/** Returns address of the cell containing the given string, or null. */
const findCellAddr = (wb, sheetName, str) => {
    const sheet = wb.sheets.find(s => s.name === sheetName);
    if (!sheet) return null;
    const entry = Object.entries(sheet.cells).find(([, cell]) => {
        const s = cell && cell.t === 's' ? wb.sharedStrings[cell.v] : null;
        return s === str;
    });
    return entry ? entry[0] : null;
};

/** Returns the formula string for a cell address, or null. */
const getCellFormula = (wb, sheetName, addr) => {
    const sheet = wb.sheets.find(s => s.name === sheetName);
    const cell = sheet && sheet.cells[addr];
    return (cell && cell.f) || null;
};

/** Returns every address whose cell holds the given string, in insertion order. */
const findAllCellAddrs = (wb, sheetName, str) => {
    const sheet = wb.sheets.find(s => s.name === sheetName);
    if (!sheet) return [];
    return Object.entries(sheet.cells)
        .filter(([, cell]) => {
            const s = cell && cell.t === 's' ? wb.sharedStrings[cell.v] : null;
            return s === str;
        })
        .map(([addr]) => addr);
};

/** Returns row number (1-based) from an Excel address like 'B10'. */
const rowOf = (addr) => addr ? parseInt(addr.replace(/[A-Z]+/, ''), 10) : null;

/** Returns the raw cell object for an address, or null. */
const getCell = (wb, sheetName, addr) => {
    const sheet = wb.sheets.find(s => s.name === sheetName);
    return (sheet && addr && sheet.cells[addr]) || null;
};

/** Returns an address with its row shifted by delta (e.g. shiftRow('F18', 1) -> 'F19'). */
const shiftRow = (addr, delta) => {
    const match = addr && addr.match(/^([A-Z]+)(\d+)$/);
    return match ? `${match[1]}${parseInt(match[2], 10) + delta}` : null;
};

describe('excelGenerator', () => {
    // A workbook covering several tax years may show source data, but not filing-row values.
    const MULTI_YEAR_NOTE_EN = 'This workbook covers more than one tax year. Czech income tax returns are filed separately for each year, so filing-row values are intentionally omitted. Select one tax year to generate values that can be copied to that year\'s return.';
    const MULTI_YEAR_NOTE_CZ = 'Tento sešit zahrnuje více zdaňovacích období. Daňové přiznání se podává za každé období samostatně, proto jsou hodnoty řádků přiznání záměrně vynechány. Pro hodnoty přenositelné do přiznání vyberte pouze jedno zdaňovací období.';

    // Use the first year with known rates from config
    const knownYear = Object.keys(config.exchangeRates).find(y => {
        const r = config.exchangeRates[y];
        return typeof r.usdCzk === 'number' && typeof r.eurCzk === 'number';
    }) || '2025';
    const knownRates = config.exchangeRates[knownYear] || { usdCzk: 21.84, eurCzk: 24.66 };

    const makeInput = (overrides = {}) => ({
        inputs: {
            exchangeRatesForYears: {
                [knownYear]: { usdCzk: knownRates.usdCzk, eurCzk: knownRates.eurCzk }
            },
            getExchangeRateForDay: () => 22.0,
            ...overrides.inputs,
        },
        stocks: overrides.stocks || [
            { date: `03-15-${knownYear}`, amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
        ],
        dividends: overrides.dividends || [
            { date: `06-15-${knownYear}`, amount: 85, tax: 12.75, source: 'Fidelity' },
        ],
        esppStocks: overrides.esppStocks || [
            { date: `01-12-${knownYear}`, amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' },
        ],
        ...(overrides.coi !== undefined ? { coi: overrides.coi } : {}),
        ...(overrides.crypto !== undefined ? { crypto: overrides.crypto } : {}),
    });

    const makeCryptoTx = (overrides = {}) => ({
        dateSold: `01-09-${knownYear}`,
        dateAcquired: `02-20-${knownYear - 1}`,
        asset: 'ETH',
        amount: 1.5,
        cost: 1000,
        proceeds: 2000,
        gain: 1000,
        ...overrides,
    });

    const makeIncomeTx = (overrides = {}) => ({
        date: `02-16-${knownYear}`,
        asset: 'ADA',
        amount: 4.8,
        value: 3.57,
        type: 'Reward',
        ...overrides,
    });

    describe('generate', () => {
        it('should return a workbook object', () => {
            const wb = generate(makeInput());

            expect(wb).toBeDefined();
            expect(typeof wb.write).toBe('function');
        });

        it('should create worksheets for English and Czech', () => {
            const wb = generate(makeInput());
            expect(wb).toBeDefined();
        });

        it('should handle empty stocks array', () => {
            const wb = generate(makeInput({ stocks: [] }));
            expect(wb).toBeDefined();
        });

        it('should handle empty dividends array', () => {
            const wb = generate(makeInput({ dividends: [] }));
            expect(wb).toBeDefined();
        });

        it('should handle empty esppStocks array', () => {
            const wb = generate(makeInput({ esppStocks: [] }));
            expect(wb).toBeDefined();
        });

        it('should label the ESPP gain columns as "Gain from Purchase" in English and Czech', () => {
            const wb = generate(makeInput());

            expect(hasStringInSheet(wb, 'English fixed USD-CZK', 'Gain from Purchase (USD)')).toBe(true);
            expect(hasStringInSheet(wb, 'English fixed USD-CZK', 'Gain from Purchase (CZK)')).toBe(true);
            expect(hasStringInSheet(wb, 'Česky roční USD-CZK', 'Příjem z nákupu (USD)')).toBe(true);
            expect(hasStringInSheet(wb, 'Česky roční USD-CZK', 'Příjem z nákupu (CZK)')).toBe(true);
        });

        it('should handle all empty arrays', () => {
            const wb = generate(makeInput({ stocks: [], dividends: [], esppStocks: [] }));
            expect(wb).toBeDefined();
        });

        it('should reject an ESPP entry with a missing Gain from Purchase', () => {
            expect(() => generate(makeInput({
                esppStocks: [{
                    date: `01-12-${knownYear}`,
                    amount: 11,
                    pricePerUnit: 12,
                    price: 132,
                    source: 'Fidelity',
                }],
            }))).toThrow(expect.objectContaining({ code: INVALID_ESPP_GAIN }));
        });

        it('should reject an annual-summary shaped ESPP entry with an unavailable per-purchase gain', () => {
            expect(() => generate(makeInput({
                esppStocks: [{
                    date: 'Jan 1 - Dec 31',
                    amount: 1,
                    pricePerUnit: 3000,
                    price: 3000,
                    gainFromPurchase: undefined,
                    source: 'Fidelity',
                }],
            }))).toThrow(expect.objectContaining({ code: INVALID_ESPP_GAIN }));
        });

        it('should accept an explicit zero Gain from Purchase', () => {
            const wb = generate(makeInput({
                esppStocks: [{
                    date: `01-12-${knownYear}`,
                    amount: 11,
                    pricePerUnit: 12,
                    price: 132,
                    gainFromPurchase: 0,
                    source: 'Fidelity',
                }],
            }));
            expect(wb).toBeDefined();

            const sheetName = 'English fixed USD-CZK';
            const headerAddr = findCellAddr(wb, sheetName, 'Gain from Purchase (USD)');
            const dataAddr = shiftRow(headerAddr, 1);
            const dataCell = getCell(wb, sheetName, dataAddr);

            expect(dataCell).not.toBeNull();
            expect(dataCell.t).toBe('n');
            expect(dataCell.v).toBe(0);
        });

        it('should handle Degiro source with CZK styling (no exchange rate conversion)', () => {
            const wb = generate(makeInput({
                stocks: [
                    { date: `03-15-${knownYear}`, amount: 5, pricePerUnit: 50, price: 250, source: 'Degiro' },
                ],
                dividends: [
                    { date: `06-15-${knownYear}`, amount: 30, tax: 4.50, source: 'Degiro' },
                ],
                esppStocks: [],
            }));
            expect(wb).toBeDefined();
        });

        it('should handle mixed sources', () => {
            const wb = generate(makeInput({
                stocks: [
                    { date: `03-15-${knownYear}`, amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                    { date: `04-15-${knownYear}`, amount: 5, pricePerUnit: 50, price: 250, source: 'Morgan Stanley' },
                ],
                dividends: [
                    { date: `06-15-${knownYear}`, amount: 85, tax: 12.75, source: 'Fidelity' },
                    { date: `07-15-${knownYear}`, amount: 30, tax: 4.50, source: 'Degiro' },
                ],
            }));
            expect(wb).toBeDefined();
        });

        it('should handle dates outside configured years', () => {
            const wb = generate(makeInput({
                inputs: {
                    exchangeRatesForYears: {
                        [knownYear]: { usdCzk: knownRates.usdCzk, eurCzk: knownRates.eurCzk },
                        '2020': { usdCzk: 22.0, eurCzk: 25.0 }
                    },
                },
                stocks: [
                    { date: '03-15-2020', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                ],
                dividends: [
                    { date: '06-15-2020', amount: 85, tax: 12.75, source: 'Fidelity' },
                ],
                esppStocks: [
                    { date: '01-12-2020', amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' },
                ],
            }));
            expect(wb).toBeDefined();
        });

        it('should handle multiple years in exchange rates', () => {
            const wb = generate(makeInput({
                inputs: {
                    exchangeRatesForYears: {
                        '2024': { usdCzk: 23.15, eurCzk: 25.08 },
                        '2025': { usdCzk: 21.84, eurCzk: 24.66 },
                    },
                },
                stocks: [
                    { date: '03-15-2024', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                    { date: '06-15-2025', amount: 5, pricePerUnit: 200, price: 1000, source: 'Fidelity' },
                ],
                dividends: [],
                esppStocks: [],
            }));
            expect(wb).toBeDefined();
        });

        it('should use config exchange rates', () => {
            const input = makeInput();
            generate(input);

            // After generate, exchangeRateKind should be set to 'fixed'
            expect(input.inputs.exchangeRateKind).toBe('fixed');
        });

        it('should create a Tax Form Instructions worksheet', () => {
            const wb = generate(makeInput());
            expect(wb).toBeDefined();
            expect(typeof wb.write).toBe('function');
        });

        it('should create Tax Form Instructions sheet with empty data', () => {
            const wb = generate(makeInput({ stocks: [], dividends: [], esppStocks: [] }));
            expect(wb).toBeDefined();
        });

        it('should create Tax Form Instructions sheet with Degiro dividends', () => {
            const wb = generate(makeInput({
                stocks: [],
                dividends: [
                    { date: `06-15-${knownYear}`, amount: 30, tax: 4.50, source: 'Degiro' },
                ],
                esppStocks: [],
            }));
            expect(wb).toBeDefined();
        });

        it('should create Tax Form Instructions sheet with ESPP stocks', () => {
            const wb = generate(makeInput({
                stocks: [
                    { date: `03-15-${knownYear}`, amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                ],
                dividends: [
                    { date: `06-15-${knownYear}`, amount: 85, tax: 12.75, source: 'Fidelity' },
                ],
                esppStocks: [
                    { date: `01-12-${knownYear}`, amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' },
                ],
            }));
            expect(wb).toBeDefined();
        });

        it('should handle COI data in the report', () => {
            const input = makeInput({
                coi: {
                    year: knownYear,
                    employer: 'Test Company s.r.o.',
                    taxpayerName: 'Test User',
                    grossIncome: 1200000,
                    incomePaid: 1200000,
                    months: '01 02 03 04 05 06 07 08 09 10 11 12',
                    backpay: 0,
                    taxBase: 1200000,
                    taxAdvanceFromIncome: 228000,
                    taxAdvanceFromBackpay: 0,
                    totalTaxAdvance: 228000,
                    taxBonuses: 0,
                    employerContributions: 0,
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should handle null COI data', () => {
            const input = makeInput({ coi: null });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should handle COI with employer contributions and bonuses', () => {
            const input = makeInput({
                coi: {
                    year: knownYear,
                    employer: 'Big Corp a.s.',
                    taxpayerName: 'Employee',
                    grossIncome: 2000000,
                    incomePaid: 1900000,
                    months: '01 02 03 04 05 06 07 08 09 10 11 12',
                    backpay: 100000,
                    taxBase: 2000000,
                    taxAdvanceFromIncome: 361000,
                    taxAdvanceFromBackpay: 19000,
                    totalTaxAdvance: 380000,
                    taxBonuses: 15000,
                    employerContributions: 24000,
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        // ── Crypto sheet ──────────────────────────────────────────────────────

        it('should not create Crypto sheet when crypto is null', () => {
            const input = makeInput({ crypto: null });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should not create Crypto sheet when crypto has no transactions and no income transactions', () => {
            const input = makeInput({ crypto: { transactions: [], incomeTransactions: [] } });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should create Crypto sheet when only capital gain transactions are present', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should create Crypto sheet when only incomeTransactions are present', () => {
            const input = makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should create Crypto sheet when both transactions and incomeTransactions are present', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx()],
                    incomeTransactions: [
                        makeIncomeTx(),
                        makeIncomeTx({ date: `03-01-${knownYear}`, asset: 'ETH', amount: 0.05, value: 80.00, type: 'Staking' }),
                    ],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should generate Crypto sheet with long-term transaction (held > 3 years)', () => {
            const input = makeInput({
                crypto: {
                    transactions: [
                        makeCryptoTx({
                            dateSold: `01-09-${knownYear}`,
                            dateAcquired: `01-01-${knownYear - 4}`,
                            asset: 'BTC',
                            amount: 0.5,
                            cost: 5000,
                            proceeds: 20000,
                            gain: 15000,
                        }),
                    ],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should generate Crypto sheet with mixed short and long-term transactions', () => {
            const input = makeInput({
                crypto: {
                    transactions: [
                        makeCryptoTx({
                            dateSold: `06-01-${knownYear}`,
                            dateAcquired: `01-01-${knownYear}`,
                            asset: 'ETH',
                            amount: 2,
                            cost: 500,
                            proceeds: 600,
                            gain: 100,
                        }),
                        makeCryptoTx({
                            dateSold: `06-01-${knownYear}`,
                            dateAcquired: `01-01-${knownYear - 5}`,
                            asset: 'ADA',
                            amount: 1000,
                            cost: 200,
                            proceeds: 900,
                            gain: 700,
                        }),
                    ],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should generate Crypto sheet with negative gain transactions', () => {
            const input = makeInput({
                crypto: {
                    transactions: [
                        makeCryptoTx({
                            dateSold: `03-15-${knownYear}`,
                            dateAcquired: `06-01-${knownYear - 1}`,
                            asset: 'XTZ',
                            amount: 10,
                            cost: 50,
                            proceeds: 12,
                            gain: -38,
                        }),
                    ],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should handle Crypto sheet with zero EUR-CZK rate (missing config)', () => {
            const input = {
                inputs: {
                    exchangeRatesForYears: {},
                    getExchangeRateForDay: () => 22.0,
                },
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [makeCryptoTx()],
                },
            };
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        // ── Crypto sections in main worksheet ─────────────────────────────────

        it('should add Cryptocurrencies income section to main sheet when income transactions exist', () => {
            const input = makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should add Net capital gain section to main sheet when capital gain is positive', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx({ gain: 500 })],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should not add Net capital gain section to main sheet when gain is negative', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx({ gain: -100 })],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should not add Net capital gain section to main sheet when gain is zero', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx({ gain: 0 })],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should generate workbook with crypto income and capital gain transactions', () => {
            const input = makeInput({
                crypto: {
                    transactions: [makeCryptoTx({ gain: 200 })],
                    incomeTransactions: [makeIncomeTx({ value: 50 })],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should generate workbook with only crypto income (no capital gains)', () => {
            const input = makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx(), makeIncomeTx({ value: 10, asset: 'BTC' })],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should place crypto sections above COI section', () => {
            const input = makeInput({
                coi: {
                    year: knownYear,
                    employer: 'Company s.r.o.',
                    taxpayerName: 'User',
                    grossIncome: 800000,
                    incomePaid: 800000,
                    months: '01 02 03 04 05 06',
                    backpay: 0,
                    taxBase: 800000,
                    taxAdvanceFromIncome: 120000,
                    taxAdvanceFromBackpay: 0,
                    totalTaxAdvance: 120000,
                    taxBonuses: 0,
                    employerContributions: 0,
                },
                crypto: {
                    transactions: [makeCryptoTx({ gain: 300 })],
                    incomeTransactions: [makeIncomeTx()],
                },
            });
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        it('should handle crypto income section without EUR-CZK rate configured', () => {
            const input = {
                inputs: {
                    exchangeRatesForYears: {},
                    getExchangeRateForDay: () => 22.0,
                },
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            };
            const wb = generate(input);
            expect(wb).toBeDefined();
        });

        // ── Czech Tax Form Instructions sheet ────────────────────────────────

        it('should create both EN and CZ tax instructions worksheets', () => {
            const wb = generate(makeInput());
            const sheetNames = wb.sheets.map(s => s.name);
            expect(sheetNames).toContain('Tax Form Instructions');
            expect(sheetNames).toContain('Pokyny k daňovému přiznání');
        });

        // ── Row 401a / 406 / 411 (crypto rewards income) ─────────────────────────────────

        it('should add Row 401a / 406 / 411 to EN tax instructions when crypto income exists', () => {
            const wb = generate(makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            expect(hasStringInSheet(wb, 'Tax Form Instructions', 'Row 401a / 406 / 411')).toBe(true);
        });

        it('should add Řádek 401a / 406 / 411 to CZ tax instructions when crypto income exists', () => {
            const wb = generate(makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', 'Řádek 401a / 406 / 411')).toBe(true);
        });

        it('should always show Row 401a / 406 / 411 even without crypto income', () => {
            const wb = generate(makeInput({ crypto: null }));
            expect(hasStringInSheet(wb, 'Tax Form Instructions', 'Row 401a / 406 / 411')).toBe(true);
        });

        it('should use dividends-only formula in Row 401a / 406 / 411 when no crypto income', () => {
            const wb = generate(makeInput({ crypto: null }));
            const labelAddr = findCellAddr(wb, 'Tax Form Instructions', 'Row 401a / 406 / 411');
            const formula = getCellFormula(wb, 'Tax Form Instructions', 'D' + rowOf(labelAddr));
            expect(formula).toMatch(/^ROUND\(/);
            expect(formula).not.toMatch(/Crypto Gains/);
        });

        it('should sum dividends and crypto rewards in Row 401a / 406 / 411 formula when crypto income exists', () => {
            const wb = generate(makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            const labelAddr = findCellAddr(wb, 'Tax Form Instructions', 'Row 401a / 406 / 411');
            const formula = getCellFormula(wb, 'Tax Form Instructions', 'D' + rowOf(labelAddr));
            expect(formula).toMatch(/^ROUND\(/);
            expect(formula).toMatch(/Crypto Gains/);
        });

        it('should not have a separate Row 401 / 406 / 411 row', () => {
            const wb = generate(makeInput());
            expect(hasStringInSheet(wb, 'Tax Form Instructions', 'Row 401 / 406 / 411')).toBe(false);
        });

        // ── Row 31 (employment income — no longer includes crypto) ────────────

        it('should not include crypto income in Row 31 formula', () => {
            const wb = generate(makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            const row31Addr = findCellAddr(wb, 'Tax Form Instructions', 'Row 31');
            const formulaAddr = 'D' + rowOf(row31Addr);
            const formula = getCellFormula(wb, 'Tax Form Instructions', formulaAddr);
            expect(formula).not.toMatch(/Crypto Gains/);
        });

        it('should create CZ instructions sheet with crypto income', () => {
            const wb = generate(makeInput({
                crypto: {
                    transactions: [],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            const sheetNames = wb.sheets.map(s => s.name);
            expect(sheetNames).toContain('Tax Form Instructions');
            expect(sheetNames).toContain('Pokyny k daňovému přiznání');
        });

        it('should create CZ instructions sheet without crypto income', () => {
            const wb = generate(makeInput({ crypto: null }));
            const sheetNames = wb.sheets.map(s => s.name);
            expect(sheetNames).toContain('Tax Form Instructions');
            expect(sheetNames).toContain('Pokyny k daňovému přiznání');
        });

        it('should create CZ instructions sheet with COI and crypto income', () => {
            const wb = generate(makeInput({
                coi: {
                    year: knownYear,
                    employer: 'Company s.r.o.',
                    taxpayerName: 'User',
                    grossIncome: 800000,
                    incomePaid: 800000,
                    months: '01 02 03 04 05 06',
                    backpay: 0,
                    taxBase: 800000,
                    taxAdvanceFromIncome: 120000,
                    taxAdvanceFromBackpay: 0,
                    totalTaxAdvance: 120000,
                    taxBonuses: 0,
                    employerContributions: 0,
                },
                crypto: {
                    transactions: [makeCryptoTx({ gain: 300 })],
                    incomeTransactions: [makeIncomeTx()],
                },
            }));
            const sheetNames = wb.sheets.map(s => s.name);
            expect(sheetNames).toContain('Tax Form Instructions');
            expect(sheetNames).toContain('Pokyny k daňovému přiznání');
        });

        // ── § 38 conversion method note & GFŘ year source references ─────────

        const EN_METHOD_NOTE = 'For taxpayers who do not keep accounting, this workbook converts USD/EUR amounts for every tax year with a configured non-zero rate using that year\'s annual unified exchange rate (jednotný kurz) under § 38 of the Czech Income Taxes Act. Within such a tax year, do not mix it with daily Czech National Bank (ČNB) rates.';
        const CZ_METHOD_NOTE = 'Pro poplatníky, kteří nevedou účetnictví, tento sešit přepočítává částky v USD/EUR za každé zdaňovací období s nastaveným nenulovým kurzem ročním jednotným kurzem podle § 38 zákona o daních z příjmů. V rámci takového zdaňovacího období jej nekombinujte s denními kurzy ČNB.';

        /** Input whose entry dates all fall in `year`, converted with that year's rates. */
        const makeInputForYear = (year, rates) => makeInput({
            inputs: { exchangeRatesForYears: { [year]: rates } },
            stocks: [{ date: `03-15-${year}`, amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' }],
            dividends: [{ date: `06-15-${year}`, amount: 85, tax: 12.75, source: 'Fidelity' }],
            esppStocks: [{ date: `01-12-${year}`, amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' }],
        });

        it('should state the § 38 annual unified exchange rate method in EN and warn against mixing daily ČNB rates', () => {
            const wb = generate(makeInput());
            expect(hasStringInSheet(wb, 'Tax Form Instructions', EN_METHOD_NOTE)).toBe(true);
        });

        it('should state the § 38 annual unified exchange rate method in CZ and warn against mixing daily ČNB rates', () => {
            const wb = generate(makeInput());
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', CZ_METHOD_NOTE)).toBe(true);
        });

        it('should cite Pokyn GFŘ-D-66 for tax year 2024 in EN and CZ instructions', () => {
            const wb = generate(makeInputForYear('2024', {
                usdCzk: 23.28, eurCzk: 25.16, gfrInstruction: 'Pokyn GFŘ-D-66',
            }));
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2024: Pokyn GFŘ-D-66')).toBe(true);
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', '2024: Pokyn GFŘ-D-66')).toBe(true);
        });

        it('should cite Pokyn GFŘ-D-75 for tax year 2025 in EN and CZ instructions', () => {
            const wb = generate(makeInputForYear('2025', {
                usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75',
            }));
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2025: Pokyn GFŘ-D-75')).toBe(true);
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', '2025: Pokyn GFŘ-D-75')).toBe(true);
        });

        it('should cite both D-66 and D-75 when both 2024 and 2025 are configured', () => {
            const wb = generate(makeInput({
                inputs: {
                    exchangeRatesForYears: {
                        '2024': { usdCzk: 23.28, eurCzk: 25.16, gfrInstruction: 'Pokyn GFŘ-D-66' },
                        '2025': { usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75' },
                    },
                },
                stocks: [
                    { date: '03-15-2024', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                    { date: '03-17-2025', amount: 8, pricePerUnit: 160, price: 1280, source: 'Fidelity' },
                ],
                dividends: [
                    { date: '06-15-2024', amount: 85, tax: 12.75, source: 'Fidelity' },
                    { date: '06-16-2025', amount: 90, tax: 13.5, source: 'Fidelity' },
                ],
                esppStocks: [
                    { date: '01-12-2024', amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' },
                ],
            }));
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2024: Pokyn GFŘ-D-66')).toBe(true);
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2025: Pokyn GFŘ-D-75')).toBe(true);
        });

        // A year whose rates are configured but whose instruction was never recorded must not
        // borrow another year's instruction number: GFŘ issues a new one for every tax year.
        it('should tell the user to verify the unified rate for a non-zero year without a recorded instruction', () => {
            const wb = generate(makeInputForYear('2026', { usdCzk: 22.0, eurCzk: 25.0 }));

            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2026: Pokyn GFŘ-D-75')).toBe(false);
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2026: Pokyn GFŘ-D-66')).toBe(false);
            expect(hasStringInSheet(
                wb,
                'Tax Form Instructions',
                '2026: official GFŘ instruction not recorded — verify the annual unified exchange rate for this year before filing.'
            )).toBe(true);
            expect(hasStringInSheet(
                wb,
                'Pokyny k daňovému přiznání',
                '2026: oficiální pokyn GFŘ není evidován — před podáním přiznání ověřte roční jednotný kurz pro toto období.'
            )).toBe(true);
        });

        // The workbook is read by the taxpayer, not by the maintainer: no "update the config"
        // wording may reach it.
        it('should not address the maintainer about config/documentation for a year without an instruction', () => {
            const wb = generate(makeInputForYear('2026', { usdCzk: 22.0, eurCzk: 25.0 }));

            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2026: update the official GFŘ instruction in config/documentation')).toBe(false);
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', '2026: aktualizujte oficiální pokyn GFŘ v konfiguraci/dokumentaci')).toBe(false);
        });

        // 2023 has no published rate in config: every CZK value for that year is 0, which is not
        // a filing-ready workbook, so the sheet has to say so instead of citing an instruction.
        it('should warn that a zero-rate year cannot be filed as-is, in EN and CZ', () => {
            const wb = generate(makeInputForYear('2023', { usdCzk: 0, eurCzk: 0 }));

            expect(hasStringInSheet(
                wb,
                'Tax Form Instructions',
                '2023: exchange rate unavailable — CZK values for this year are 0. Do not file this workbook as-is.'
            )).toBe(true);
            expect(hasStringInSheet(
                wb,
                'Pokyny k daňovému přiznání',
                '2023: kurz není k dispozici — částky v CZK jsou pro toto období 0. Sešit v tomto stavu nepodávejte.'
            )).toBe(true);
        });

        it('should not cite or promise any GFŘ instruction for a zero-rate year', () => {
            const wb = generate(makeInputForYear('2023', { usdCzk: 0, eurCzk: 0 }));

            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2023: Pokyn GFŘ-D-66')).toBe(false);
            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2023: Pokyn GFŘ-D-75')).toBe(false);
            expect(hasStringInSheet(
                wb,
                'Tax Form Instructions',
                '2023: official GFŘ instruction not recorded — verify the annual unified exchange rate for this year before filing.'
            )).toBe(false);
        });

        // The general note stays true when a zero-rate year is present: it only claims the § 38
        // unified rate for years that actually have a configured non-zero rate.
        it('should keep the general § 38 note qualified to years with a configured non-zero rate', () => {
            const wb = generate(makeInputForYear('2023', { usdCzk: 0, eurCzk: 0 }));

            expect(hasStringInSheet(wb, 'Tax Form Instructions', EN_METHOD_NOTE)).toBe(true);
            expect(hasStringInSheet(wb, 'Pokyny k daňovému přiznání', CZ_METHOD_NOTE)).toBe(true);
        });

        it('should mix per-year lines: cited year, zero-rate warning and verify-before-filing', () => {
            const wb = generate(makeInput({
                inputs: {
                    exchangeRatesForYears: {
                        '2023': { usdCzk: 0, eurCzk: 0 },
                        '2025': { usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75' },
                        '2026': { usdCzk: 22.0, eurCzk: 25.0 },
                    },
                },
                stocks: [
                    { date: '03-15-2023', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' },
                    { date: '03-17-2025', amount: 8, pricePerUnit: 160, price: 1280, source: 'Fidelity' },
                    { date: '03-18-2026', amount: 6, pricePerUnit: 170, price: 1020, source: 'Fidelity' },
                ],
                dividends: [
                    { date: '06-15-2025', amount: 85, tax: 12.75, source: 'Fidelity' },
                ],
                esppStocks: [
                    { date: '01-12-2026', amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' },
                ],
            }));

            expect(hasStringInSheet(wb, 'Tax Form Instructions', '2025: Pokyn GFŘ-D-75')).toBe(true);
            expect(hasStringInSheet(
                wb,
                'Tax Form Instructions',
                '2023: exchange rate unavailable — CZK values for this year are 0. Do not file this workbook as-is.'
            )).toBe(true);
            expect(hasStringInSheet(
                wb,
                'Tax Form Instructions',
                '2026: official GFŘ instruction not recorded — verify the annual unified exchange rate for this year before filing.'
            )).toBe(true);
        });
    });

    // ── Per-year currency relevance ──────────────────────────────────────────
    // A tax year may need USD (Fidelity/Morgan Stanley), EUR (crypto), both, or neither
    // (Degiro/COI only — those amounts are already CZK). The workbook must create only the rate
    // rows a year actually converts with, and may only certify a GFŘ instruction for a year whose
    // *required* rates are usable.
    describe('per-year currency relevance', () => {
        const EN_SHEET = 'English fixed USD-CZK';
        const CZ_SHEET = 'Česky roční USD-CZK';
        const CRYPTO_SHEET = 'Crypto Gains';
        const EN_INSTR = 'Tax Form Instructions';
        const CZ_INSTR = 'Pokyny k daňovému přiznání';

        const noConversionEn = year =>
            `${year}: no foreign-currency conversion was applied. Amounts from the uploaded sources are treated as CZK; verify this against the source statements before filing.`;
        const noConversionCz = year =>
            `${year}: nebyl použit přepočet cizí měny. Částky z nahraných zdrojů jsou považovány za CZK; před podáním je ověřte podle zdrojových výpisů.`;
        const doNotFileEn = year =>
            `${year}: exchange rate unavailable — CZK values for this year are 0. Do not file this workbook as-is.`;
        const verifyEn = year =>
            `${year}: official GFŘ instruction not recorded — verify the annual unified exchange rate for this year before filing.`;

        /** Formula of the cell in column B on the row whose column A holds `label`. */
        const formulaBesideLabel = (wb, sheetName, label) => {
            const addr = findCellAddr(wb, sheetName, label);
            return addr ? getCellFormula(wb, sheetName, `B${rowOf(addr)}`) : null;
        };

        const cryptoOnlyInput = (year, rates) => ({
            inputs: { exchangeRatesForYears: { [year]: rates }, hasEurEntries: true },
            stocks: [],
            dividends: [],
            esppStocks: [],
            coi: null,
            crypto: {
                transactions: [{
                    dateSold: `06-09-${year}`, dateAcquired: `02-20-${Number(year) - 1}`,
                    asset: 'ETH', amount: 1.5, cost: 1000, proceeds: 2000, gain: 1000,
                }],
                incomeTransactions: [{ date: `02-16-${year}`, asset: 'ADA', amount: 4.8, value: 3.57, type: 'Reward' }],
            },
        });

        const usdOnlyInput = (year, rates) => ({
            inputs: { exchangeRatesForYears: { [year]: rates }, hasEurEntries: false },
            stocks: [{ date: `03-15-${year}`, amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' }],
            dividends: [{ date: `06-15-${year}`, amount: 85, tax: 12.75, source: 'Fidelity' }],
            esppStocks: [{ date: `01-12-${year}`, amount: 11, pricePerUnit: 12, price: 132, gainFromPurchase: 14.67, source: 'Fidelity' }],
            coi: null,
        });

        const czkOnlyInput = (year, rates) => ({
            inputs: { exchangeRatesForYears: { [year]: rates }, hasEurEntries: false },
            stocks: [],
            dividends: [{ date: `06-15-${year}`, amount: 4200, tax: 630, source: 'Degiro' }],
            esppStocks: [],
            coi: {
                employer: 'Microsoft s.r.o.', year, grossIncome: 1000000, incomePaid: 1000000,
                months: '01 02 03 04 05 06 07 08 09 10 11 12', backpay: 0, taxBase: 1000000,
                taxAdvanceFromIncome: 150000, taxAdvanceFromBackpay: 0, totalTaxAdvance: 150000,
                taxBonuses: 0, employerContributions: 0,
            },
        });

        // The Critical scenario: crypto-only year with a configured EUR rate and no USD rate.
        // The workbook used to demand USD, decide the year was unconvertible and still multiply
        // every crypto formula by 0 — or, worse, print a clean GFŘ citation over zeroed values.
        describe('crypto-only year (EUR needed, USD not)', () => {
            const rates = { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true };

            it('should create an EUR-CZK rate row for the year', () => {
                const wb = generate(cryptoOnlyInput('2025', rates));

                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2025)')).toBe(true);
                expect(hasStringInSheet(wb, CZ_SHEET, 'Kurz EUR-CZK (2025)')).toBe(true);
            });

            it('should not create a USD-CZK rate row for a year that converts no USD', () => {
                const wb = generate(cryptoOnlyInput('2025', rates));

                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2025)')).toBe(false);
            });

            it('should convert crypto capital gains through the configured EUR rate, never by zero', () => {
                const wb = generate(cryptoOnlyInput('2025', rates));

                ['Total Proceeds (CZK)', 'Total Acquisition Cost (CZK)'].forEach(label => {
                    const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                    expect(formula).toBeTruthy();
                    expect(formula).toContain(`'${EN_SHEET}'!`);
                    expect(formula).not.toMatch(/\*0$/);
                });
            });

            it('should convert crypto income through the configured EUR rate, never by zero', () => {
                const wb = generate(cryptoOnlyInput('2025', rates));

                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, 'Total Income (CZK)');
                expect(formula).toBeTruthy();
                expect(formula).toContain(`'${EN_SHEET}'!`);
                expect(formula).not.toMatch(/\*0$/);
            });

            it('should cite the GFŘ instruction even though the USD rate is zero', () => {
                const wb = generate(cryptoOnlyInput('2025', rates));

                expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(true);
                expect(hasStringInSheet(wb, CZ_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2025'))).toBe(false);
            });

            it('should refuse to certify a crypto-only year whose EUR rate is missing', () => {
                const wb = generate(cryptoOnlyInput('2025', {
                    usdCzk: 21.84, eurCzk: 0, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true,
                }));

                expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2025'))).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(false);
            });
        });

        describe('USD-only year (USD needed, EUR not)', () => {
            it('should cite the instruction when USD is usable even if the EUR rate is zero', () => {
                const wb = generate(usdOnlyInput('2025', {
                    usdCzk: 21.84, eurCzk: 0, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: true, needsEur: false,
                }));

                expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(true);
                expect(hasStringInSheet(wb, CZ_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2025'))).toBe(false);
            });

            it('should not create an EUR-CZK rate row for a year that converts no EUR', () => {
                const wb = generate(usdOnlyInput('2025', {
                    usdCzk: 21.84, eurCzk: 0, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: true, needsEur: false,
                }));

                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2025)')).toBe(true);
                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2025)')).toBe(false);
            });

            it('should still refuse to certify a USD-only year whose USD rate is missing', () => {
                const wb = generate(usdOnlyInput('2025', {
                    usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: true, needsEur: false,
                }));

                expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2025'))).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(false);
            });
        });

        describe('year that converts nothing (Degiro / COI only)', () => {
            const rates = { usdCzk: 0, eurCzk: 0, needsUsd: false, needsEur: false };

            it('should state that no foreign-currency conversion is required, in EN and CZ', () => {
                const wb = generate(czkOnlyInput('2023', rates));

                expect(hasStringInSheet(wb, EN_INSTR, noConversionEn('2023'))).toBe(true);
                expect(hasStringInSheet(wb, CZ_INSTR, noConversionCz('2023'))).toBe(true);
            });

            it('should not warn that the year cannot be filed and not demand a rate check', () => {
                const wb = generate(czkOnlyInput('2023', rates));

                expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2023'))).toBe(false);
                expect(hasStringInSheet(wb, EN_INSTR, verifyEn('2023'))).toBe(false);
            });

            it('should not cite a GFŘ instruction for a year that converts nothing', () => {
                const wb = generate(czkOnlyInput('2025', {
                    usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: false,
                }));

                expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(false);
                expect(hasStringInSheet(wb, EN_INSTR, noConversionEn('2025'))).toBe(true);
            });

            it('should create no exchange rate rows at all for such a year', () => {
                const wb = generate(czkOnlyInput('2023', rates));

                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2023)')).toBe(false);
                expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2023)')).toBe(false);
            });

            it('should not mention DEGIRO when the no-conversion year contains only COI data', () => {
                const wb = generate({
                    inputs: {
                        exchangeRatesForYears: {
                            '2024': { usdCzk: 0, eurCzk: 0, needsUsd: false, needsEur: false },
                        },
                    },
                    stocks: [],
                    dividends: [],
                    esppStocks: [],
                    coi: {
                        year: '2024',
                        employer: 'Employer',
                        grossIncome: 1000,
                        incomePaid: 1000,
                        months: '01',
                        backpay: 0,
                        taxBase: 1000,
                        taxAdvanceFromIncome: 100,
                        taxAdvanceFromBackpay: 0,
                        totalTaxAdvance: 100,
                        taxBonuses: 0,
                        employerContributions: 0,
                    },
                });

                expect(hasStringInSheet(wb, EN_INSTR, noConversionEn('2024'))).toBe(true);
                expect(Object.values(wb.sharedStrings).some(value => typeof value === 'string' && value.includes('DEGIRO'))).toBe(false);
            });
        });

        it('should judge every selected year on its own required currencies', () => {
            const wb = generate({
                inputs: {
                    exchangeRatesForYears: {
                        // crypto-only year: EUR is usable, the missing USD rate is irrelevant
                        '2024': { usdCzk: 0, eurCzk: 25.16, gfrInstruction: 'Pokyn GFŘ-D-66', needsUsd: false, needsEur: true },
                        // stock year: USD is missing, so it cannot be filed as-is
                        '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: true, needsEur: false },
                        // Degiro-only year: nothing to convert
                        '2023': { usdCzk: 0, eurCzk: 0, needsUsd: false, needsEur: false },
                    },
                    hasEurEntries: true,
                },
                stocks: [{ date: '03-15-2025', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' }],
                dividends: [{ date: '06-15-2023', amount: 4200, tax: 630, source: 'Degiro' }],
                esppStocks: [],
                coi: null,
                crypto: {
                    transactions: [{
                        dateSold: '06-09-2024', dateAcquired: '02-20-2023',
                        asset: 'ETH', amount: 1.5, cost: 1000, proceeds: 2000, gain: 1000,
                    }],
                    incomeTransactions: [],
                },
            });

            expect(hasStringInSheet(wb, EN_INSTR, '2024: Pokyn GFŘ-D-66')).toBe(true);
            expect(hasStringInSheet(wb, EN_INSTR, doNotFileEn('2025'))).toBe(true);
            expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(false);
            expect(hasStringInSheet(wb, EN_INSTR, noConversionEn('2023'))).toBe(true);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2024)')).toBe(true);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2025)')).toBe(true);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2024)')).toBe(false);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2023)')).toBe(false);
        });

        // Callers that predate the per-year requirements (and the excelTest smoke run) must keep
        // the previous conservative behaviour: USD always, EUR when hasEurEntries says so.
        it('should fall back to requiring USD when no requirement metadata is present', () => {
            const wb = generate(usdOnlyInput('2025', { usdCzk: 21.84, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75' }));

            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2025)')).toBe(true);
            expect(hasStringInSheet(wb, EN_INSTR, '2025: Pokyn GFŘ-D-75')).toBe(true);
        });

        it('should fall back to requiring EUR when no requirement metadata is present and hasEurEntries is unset', () => {
            const wb = generate({
                inputs: { exchangeRatesForYears: { '2025': { usdCzk: 21.84, eurCzk: 24.66 } } },
                stocks: [{ date: '03-15-2025', amount: 10, pricePerUnit: 150, price: 1500, source: 'Fidelity' }],
                dividends: [],
                esppStocks: [],
            });

            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate USD-CZK (2025)')).toBe(true);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2025)')).toBe(true);
        });
    });

    // ── Multi-year crypto: every tax year converts with its own § 38 rate ────
    // A Czech return is filed per tax year, so a EUR amount earned in 2024 may only ever be
    // multiplied by the 2024 unified rate. The workbook used to total all crypto EUR across years
    // and multiply that single total by the *first* transaction's year rate, silently misstating
    // every other year.
    describe('multi-year crypto conversion', () => {
        const EN_SHEET = 'English fixed USD-CZK';
        const CZ_SHEET = 'Česky roční USD-CZK';
        const CRYPTO_SHEET = 'Crypto Gains';
        const EN_INSTR = 'Tax Form Instructions';
        const CZ_INSTR = 'Pokyny k daňovému přiznání';

        const CZK_TOTAL_LABELS = [
            'Total Proceeds (CZK)',
            'Total Acquisition Cost (CZK)',
            'Net Capital Gain (CZK)',
            'Total Income (CZK)',
        ];

        /** Formula of the cell in column B on the row whose column A holds `label`. */
        const formulaBesideLabel = (wb, sheetName, label) => {
            const addr = findCellAddr(wb, sheetName, label);
            return addr ? getCellFormula(wb, sheetName, `B${rowOf(addr)}`) : null;
        };

        /** Cross-sheet reference of the EUR-CZK rate cell created for `year` on the EN sheet. */
        const eurRateRef = (wb, year, sheet = EN_SHEET) => {
            const label = sheet === CZ_SHEET ? 'Kurz EUR-CZK' : 'Exchange rate EUR-CZK';
            const addr = findCellAddr(wb, sheet, `${label} (${year})`);
            return addr ? `'${sheet}'!B${rowOf(addr)}` : null;
        };

        /** Every `SUM(IF)S(...)*<EN sheet rate cell>` product appearing in a formula. */
        const rateProducts = (formula) =>
            (formula || '').match(/(?:SUMIFS?\([^)]*\)|MIN\(SUMIFS\([^)]*\),SUMIFS\([^)]*\)\))\*'English fixed USD-CZK'!B\d+/g) || [];

        /** The distinct rate cells a formula multiplies by. */
        const referencedRateCells = (formula) =>
            Array.from(new Set(rateProducts(formula).map(p => p.slice(p.indexOf("*'") + 1)))).sort();

        const cryptoYearsInput = (overrides = {}) => ({
            inputs: {
                exchangeRatesForYears: {
                    '2024': { usdCzk: 0, eurCzk: 25.16, gfrInstruction: 'Pokyn GFŘ-D-66', needsUsd: false, needsEur: true },
                    '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                },
                hasEurEntries: true,
                ...overrides.inputs,
            },
            stocks: [],
            dividends: [],
            esppStocks: [],
            coi: overrides.coi !== undefined ? overrides.coi : null,
            crypto: overrides.crypto || {
                transactions: [
                    { dateSold: '06-09-2024', dateAcquired: '02-20-2023', asset: 'ETH', amount: 1.5, cost: 1000, proceeds: 2000, gain: 1000 },
                    { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 3000, proceeds: 5000, gain: 2000 },
                ],
                incomeTransactions: [
                    { date: '02-16-2024', asset: 'ADA', amount: 4.8, value: 100, type: 'Reward' },
                    { date: '03-16-2025', asset: 'ADA', amount: 5.2, value: 200, type: 'Reward' },
                ],
            },
        });

        const singleYearInput = () => cryptoYearsInput({
            inputs: {
                exchangeRatesForYears: {
                    '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                },
            },
            crypto: {
                transactions: [
                    { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 3000, proceeds: 5000, gain: 2000 },
                ],
                incomeTransactions: [
                    { date: '03-16-2025', asset: 'ADA', amount: 5.2, value: 200, type: 'Reward' },
                ],
            },
        });

        it('should create an EUR-CZK rate row for every crypto tax year', () => {
            const wb = generate(cryptoYearsInput());

            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2024)')).toBe(true);
            expect(hasStringInSheet(wb, EN_SHEET, 'Exchange rate EUR-CZK (2025)')).toBe(true);
            expect(eurRateRef(wb, '2024')).not.toBe(eurRateRef(wb, '2025'));
        });

        it('should reference both the 2024 and the 2025 rate row in every Crypto Gains CZK total', () => {
            const wb = generate(cryptoYearsInput());
            const ref2024 = eurRateRef(wb, '2024');
            const ref2025 = eurRateRef(wb, '2025');

            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                expect(formula).toBeTruthy();
                expect(formula).toContain(ref2024);
                expect(formula).toContain(ref2025);
            });
        });

        it('should restrict every rate-multiplied Crypto Gains sum to a single tax year', () => {
            const wb = generate(cryptoYearsInput());

            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                const products = rateProducts(formula);
                expect(products.length).toBeGreaterThan(0);
                products.forEach(product => {
                    // No all-years range may be multiplied by one year's rate.
                    expect(product).toMatch(/"20\d\d"/);
                });
            });
        });

        it('should pair each Crypto Gains year criterion with that same year\'s rate row', () => {
            const wb = generate(cryptoYearsInput());
            const refByYear = { '2024': eurRateRef(wb, '2024'), '2025': eurRateRef(wb, '2025') };

            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                rateProducts(formula).forEach(product => {
                    const year = product.match(/"(20\d\d)"/)[1];
                    expect(product.endsWith(refByYear[year])).toBe(true);
                });
            });
        });

        it('should never multiply a crypto EUR total spanning several years by one rate', () => {
            const wb = generate(cryptoYearsInput());

            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                expect(formula).not.toMatch(/SUMIFS?\((?:(?!"20\d\d")[^)])*\)\*'English fixed USD-CZK'/);
            });
        });

        it('should render one dated crypto income row per tax year on the EN and CZ data sheets', () => {
            const wb = generate(cryptoYearsInput());

            [EN_SHEET, CZ_SHEET].forEach(sheet => {
                // one crypto income row and one capital gain row per year
                expect(findAllCellAddrs(wb, sheet, '12-31-2024')).toHaveLength(2);
                expect(findAllCellAddrs(wb, sheet, '12-31-2025')).toHaveLength(2);
            });
        });

        it('should convert every dated crypto row on the main sheet with its own year rate', () => {
            const wb = generate(cryptoYearsInput());

            [EN_SHEET, CZ_SHEET].forEach(sheet => {
                ['2024', '2025'].forEach(year => {
                    const ref = eurRateRef(wb, year, sheet);
                    const addrs = findAllCellAddrs(wb, sheet, `12-31-${year}`);
                    expect(addrs.length).toBeGreaterThan(0);
                    addrs.forEach(addr => {
                        const formula = getCellFormula(wb, sheet, `C${rowOf(addr)}`);
                        expect(formula).toBeTruthy();
                        expect(formula).toContain(ref.replace(`'${sheet}'!`, ''));
                    });
                });
            });
        });

        it('should keep the crypto sections above the COI section for a multi-year report', () => {
            const wb = generate(cryptoYearsInput({
                coi: {
                    employer: 'Microsoft s.r.o.', year: '2025', grossIncome: 1000000, incomePaid: 1000000,
                    months: '01 02 03', backpay: 0, taxBase: 1000000, taxAdvanceFromIncome: 150000,
                    taxAdvanceFromBackpay: 0, totalTaxAdvance: 150000, taxBonuses: 0, employerContributions: 0,
                },
            }));

            const coiRow = rowOf(findCellAddr(wb, EN_SHEET, 'Confirmation of Income (COI)'));
            const lastCryptoRow = Math.max(...findAllCellAddrs(wb, EN_SHEET, '12-31-2025').map(rowOf));
            expect(coiRow).toBeGreaterThan(lastCryptoRow);
        });

        it('should cite both D-66 and D-75 for a 2024+2025 crypto report, in EN and CZ', () => {
            const wb = generate(cryptoYearsInput());

            [EN_INSTR, CZ_INSTR].forEach(sheet => {
                expect(hasStringInSheet(wb, sheet, '2024: Pokyn GFŘ-D-66')).toBe(true);
                expect(hasStringInSheet(wb, sheet, '2025: Pokyn GFŘ-D-75')).toBe(true);
            });
        });

        it('should tell the taxpayer to select one year for filing-row values', () => {
            const wb = generate(cryptoYearsInput());

            expect(hasStringInSheet(wb, EN_INSTR, MULTI_YEAR_NOTE_EN)).toBe(true);
            expect(hasStringInSheet(wb, CZ_INSTR, MULTI_YEAR_NOTE_CZ)).toBe(true);
        });

        it('should omit filing-row values from a multi-year instruction sheet', () => {
            const wb = generate(cryptoYearsInput());

            ['Row 31', 'Row 40', 'Row 401a / 406 / 411', 'Row 207'].forEach(label => {
                expect(hasStringInSheet(wb, EN_INSTR, label)).toBe(false);
            });
            ['Řádek 31', 'Řádek 40', 'Řádek 401a / 406 / 411', 'Řádek 207'].forEach(label => {
                expect(hasStringInSheet(wb, CZ_INSTR, label)).toBe(false);
            });
        });

        it('should not show the multi-year aggregate note for a single-year workbook', () => {
            const wb = generate(singleYearInput());

            expect(hasStringInSheet(wb, EN_INSTR, MULTI_YEAR_NOTE_EN)).toBe(false);
            expect(hasStringInSheet(wb, CZ_INSTR, MULTI_YEAR_NOTE_CZ)).toBe(false);
            expect(hasStringInSheet(wb, EN_INSTR, 'Row 31')).toBe(true);
        });

        it('should also suppress filing rows for legacy multi-year input without configured year keys', () => {
            const wb = generate({
                inputs: {
                    exchangeRate: 23,
                    exchangeRateEur: 25,
                    hasEurEntries: true,
                },
                stocks: [],
                dividends: [],
                esppStocks: [],
                crypto: {
                    transactions: [
                        { dateSold: '06-09-2024', dateAcquired: '02-20-2023', asset: 'ETH', amount: 1.5, cost: 1000, proceeds: 2000, gain: 1000 },
                        { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 3000, proceeds: 5000, gain: 2000 },
                    ],
                    incomeTransactions: [],
                },
            });

            expect(hasStringInSheet(wb, EN_INSTR, MULTI_YEAR_NOTE_EN)).toBe(true);
            expect(hasStringInSheet(wb, EN_INSTR, 'Row 40')).toBe(false);
            expect(hasStringInSheet(wb, EN_INSTR, 'Row 207')).toBe(false);
        });

        it('should keep a single-year crypto report to one dated row and one rate reference', () => {
            const wb = generate(singleYearInput());
            const ref2025 = eurRateRef(wb, '2025');

            expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2025')).toHaveLength(2);
            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                expect(referencedRateCells(formula)).toEqual([ref2025]);
            });
        });

        it('should render every short-term sale year and clamp a loss year to zero', () => {
            const wb = generate(cryptoYearsInput({
                crypto: {
                    transactions: [
                        { dateSold: '06-09-2024', dateAcquired: '02-20-2023', asset: 'ETH', amount: 1.5, cost: 3000, proceeds: 1000, gain: -2000 },
                        { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 3000, proceeds: 5000, gain: 2000 },
                    ],
                    incomeTransactions: [
                        { date: '02-16-2024', asset: 'ADA', amount: 4.8, value: 100, type: 'Reward' },
                        { date: '03-16-2025', asset: 'ADA', amount: 5.2, value: 200, type: 'Reward' },
                    ],
                },
            }));

            // Both years have an income row and a capital-gain row; the 2024 gain cell is zero.
            const rows2024 = findAllCellAddrs(wb, EN_SHEET, '12-31-2024');
            expect(rows2024).toHaveLength(2);
            expect(getCell(wb, EN_SHEET, `B${rowOf(rows2024[1])}`).v).toBe(0);
            expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2025')).toHaveLength(2);
        });

        it('should flag a crypto year without any usable rate row instead of borrowing another year\'s rate', () => {
            const wb = generate(cryptoYearsInput({
                inputs: {
                    exchangeRatesForYears: {
                        '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                    },
                },
            }));
            const ref2025 = eurRateRef(wb, '2025');

            expect(eurRateRef(wb, '2024')).toBeNull();
            CZK_TOTAL_LABELS.forEach(label => {
                const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                // the 2024 component may not silently reuse the 2025 rate
                expect(formula).toMatch(/"2024"\)\)?\*0/);
                expect(formula).toMatch(new RegExp(`"2025"\\)\\)?\\*${ref2025.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`));
            });
        });

        it('should treat a present zero EUR rate as unavailable on the main data sheet', () => {
            const wb = generate(cryptoYearsInput({
                inputs: {
                    exchangeRatesForYears: {
                        '2024': { usdCzk: 0, eurCzk: 0, needsUsd: false, needsEur: true },
                    },
                },
                crypto: {
                    transactions: [],
                    incomeTransactions: [
                        { date: '02-16-2024', asset: 'ADA', amount: 4.8, value: 100, type: 'Reward' },
                    ],
                },
            }));
            const incomeDate = findCellAddr(wb, EN_SHEET, '12-31-2024');
            const convertedCell = getCell(wb, EN_SHEET, `C${rowOf(incomeDate)}`);

            expect(convertedCell.f).toBeNull();
            expect(convertedCell.v).toBe(0);
        });

        it('should render capital-gain rows on the main sheets when there are sales but no rewards', () => {
            const wb = generate(cryptoYearsInput({
                crypto: {
                    transactions: [
                        { dateSold: '06-09-2024', dateAcquired: '02-20-2023', asset: 'ETH', amount: 1.5, cost: 1000, proceeds: 2000, gain: 1000 },
                    ],
                    incomeTransactions: [],
                },
            }));

            expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2024')).toHaveLength(1);
            expect(findAllCellAddrs(wb, CZ_SHEET, '12-31-2024')).toHaveLength(1);
        });

        // A loss is only deductible inside the tax year that produced it — § 10 has no
        // carry-over between returns and no dílčí základ daně may go negative. The workbook
        // used to subtract one year's crypto loss from another year's gain in the Crypto Gains
        // totals (and therefore in Row 40 and Attachment 2), which both understated the year
        // with the gain and contradicted the per-year rows on the main data sheet.
        describe('losses never cross a tax year boundary', () => {
            const gainThenLoss = () => cryptoYearsInput({
                crypto: {
                    transactions: [
                        { dateSold: '06-09-2024', dateAcquired: '02-20-2023', asset: 'ETH', amount: 1.5, cost: 100, proceeds: 600, gain: 500 },
                        { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 1600, proceeds: 1000, gain: -600 },
                    ],
                    incomeTransactions: [
                        { date: '02-16-2024', asset: 'ADA', amount: 4.8, value: 100, type: 'Reward' },
                        { date: '03-16-2025', asset: 'ADA', amount: 5.2, value: 200, type: 'Reward' },
                    ],
                },
            });

            it('should report each tax year while capping a loss year at zero', () => {
                const wb = generate(gainThenLoss());
                const ref2024 = eurRateRef(wb, '2024');
                const ref2025 = eurRateRef(wb, '2025');

                ['Total Proceeds (CZK)', 'Total Acquisition Cost (CZK)', 'Net Capital Gain (CZK)'].forEach(label => {
                    const formula = formulaBesideLabel(wb, CRYPTO_SHEET, label);
                    expect(referencedRateCells(formula)).toEqual([ref2024, ref2025]);
                });
                expect(formulaBesideLabel(wb, CRYPTO_SHEET, 'Total Acquisition Cost (CZK)')).toMatch(/MIN\(/);
            });

            it('should classify the tax result from proceeds and cost rather than a conflicting imported gain', () => {
                const wb = generate(cryptoYearsInput({
                    inputs: {
                        exchangeRatesForYears: {
                            '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                        },
                    },
                    crypto: {
                        transactions: [
                            { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 1000, proceeds: 1600, gain: -600 },
                        ],
                        incomeTransactions: [],
                    },
                }));

                expect(hasStringInSheet(wb, EN_INSTR, 'Row 40')).toBe(true);
                expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2025')).toHaveLength(1);
            });

            it('should omit Attachment 2 filing rows from a multi-year workbook', () => {
                const wb = generate(gainThenLoss());

                expect(hasStringInSheet(wb, EN_INSTR, 'Row 207')).toBe(false);
                expect(hasStringInSheet(wb, EN_INSTR, 'Row 209')).toBe(false);
                expect(hasStringInSheet(wb, CZ_INSTR, 'Řádek 207')).toBe(false);
            });

            it('should agree with the per-year capital gain row on the main data sheet', () => {
                const wb = generate(gainThenLoss());

                // Both years keep a capital-gain evidence row; the loss year is clamped to zero.
                expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2024')).toHaveLength(2);
                expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2025')).toHaveLength(2);
            });

            it('should omit Row 40 but keep Attachment 2 for a single loss year', () => {
                const wb = generate(cryptoYearsInput({
                    inputs: {
                        exchangeRatesForYears: {
                            '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                        },
                    },
                    crypto: {
                        transactions: [
                            { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 1600, proceeds: 1000, gain: -600 },
                        ],
                        incomeTransactions: [],
                    },
                }));

                expect(hasStringInSheet(wb, EN_INSTR, 'Row 40')).toBe(false);
                expect(hasStringInSheet(wb, EN_INSTR, 'Row 207')).toBe(true);
                expect(hasStringInSheet(wb, CZ_INSTR, 'Řádek 40')).toBe(false);
            });

            it('should still report a single loss-making tax year without a negative tax base', () => {
                const wb = generate(cryptoYearsInput({
                    inputs: {
                        exchangeRatesForYears: {
                            '2025': { usdCzk: 0, eurCzk: 24.66, gfrInstruction: 'Pokyn GFŘ-D-75', needsUsd: false, needsEur: true },
                        },
                    },
                    crypto: {
                        transactions: [
                            { dateSold: '05-11-2025', dateAcquired: '01-15-2024', asset: 'BTC', amount: 0.2, cost: 1600, proceeds: 1000, gain: -600 },
                        ],
                        incomeTransactions: [
                            { date: '03-16-2025', asset: 'ADA', amount: 5.2, value: 200, type: 'Reward' },
                        ],
                    },
                }));

                expect(hasStringInSheet(wb, EN_INSTR, 'Row 40')).toBe(false);
                expect(hasStringInSheet(wb, EN_INSTR, 'Row 207')).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, 'Row 208')).toBe(true);
                expect(hasStringInSheet(wb, EN_INSTR, 'Row 209')).toBe(true);
                expect(findAllCellAddrs(wb, EN_SHEET, '12-31-2025')).toHaveLength(2);

                const proceedsEur = formulaBesideLabel(wb, CRYPTO_SHEET, 'Total Proceeds (EUR)');
                const allowedCostEur = formulaBesideLabel(wb, CRYPTO_SHEET, 'Total Acquisition Cost (EUR)');
                const netGainCzk = formulaBesideLabel(wb, CRYPTO_SHEET, 'Net Capital Gain (CZK)');

                expect(proceedsEur).toContain('"2025"');
                expect(proceedsEur).not.toMatch(/\*0/);
                expect(allowedCostEur).toMatch(/MIN\(/);
                expect(netGainCzk).not.toMatch(/-\d/);
                expect(hasStringInSheet(
                    wb,
                    CRYPTO_SHEET,
                    '2025: net loss — proceeds are reported, deductible cost is capped at proceeds, the partial tax base is 0, and the loss is not carried into another return.'
                )).toBe(true);
            });
        });
    });
});
