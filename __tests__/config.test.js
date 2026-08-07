const config = require('../config.json');

describe('config.json', () => {
    it('should have an exchangeRates object', () => {
        expect(typeof config.exchangeRates).toBe('object');
        expect(config.exchangeRates).not.toBeNull();
    });

    it('should have at least one year in exchangeRates', () => {
        const years = Object.keys(config.exchangeRates);
        expect(years.length).toBeGreaterThan(0);
    });

    it('should have 4-digit year keys in exchangeRates', () => {
        Object.keys(config.exchangeRates).forEach(year => {
            expect(year).toMatch(/^\d{4}$/);
        });
    });

    it('should have usdCzk and eurCzk for each year', () => {
        Object.entries(config.exchangeRates).forEach(([year, rates]) => {
            expect(rates).toHaveProperty('usdCzk');
            expect(rates).toHaveProperty('eurCzk');
        });
    });

    it('should have numeric rates or "unknown" for each year', () => {
        Object.entries(config.exchangeRates).forEach(([year, rates]) => {
            ['usdCzk', 'eurCzk'].forEach(key => {
                const val = rates[key];
                const isValid = (typeof val === 'number' && val > 0) || val === 'unknown';
                expect(isValid).toBe(true);
            });
        });
    });

    it('should have at least one year with known numeric rates', () => {
        const hasKnownYear = Object.values(config.exchangeRates).some(
            rates => typeof rates.usdCzk === 'number' && typeof rates.eurCzk === 'number'
        );
        expect(hasKnownYear).toBe(true);
    });

    it('should not have esppDiscount (gain is now extracted from Fidelity PDF)', () => {
        expect(config.esppDiscount).toBeUndefined();
    });

    describe('gfrInstruction metadata', () => {
        // GFŘ publishes a new instruction with the §38 annual unified rates for every tax year, so
        // the instruction lives next to the rates it published instead of a separate map that can
        // drift. These are the instructions cited in README.md / docs for the documented years.
        const DOCUMENTED_INSTRUCTIONS = {
            '2024': 'Pokyn GFŘ-D-66',
            '2025': 'Pokyn GFŘ-D-75',
        };

        const hasNonZeroRates = rates =>
            typeof rates.usdCzk === 'number' && rates.usdCzk > 0
            && typeof rates.eurCzk === 'number' && rates.eurCzk > 0;

        it('should cite the documented GFŘ instruction for every documented year present in config', () => {
            Object.entries(DOCUMENTED_INSTRUCTIONS).forEach(([year, instruction]) => {
                const rates = config.exchangeRates[year];
                if (!rates) return;
                expect(rates.gfrInstruction).toBe(instruction);
            });
        });

        it('should record a GFŘ instruction for every year configured with non-zero rates', () => {
            Object.entries(config.exchangeRates)
                .filter(([, rates]) => hasNonZeroRates(rates))
                .forEach(([year, rates]) => {
                    expect(typeof rates.gfrInstruction).toBe('string');
                    expect(rates.gfrInstruction.trim()).not.toBe('');
                });
        });

        it('should not require a GFŘ instruction for years without usable rates', () => {
            const unusableYears = Object.entries(config.exchangeRates)
                .filter(([, rates]) => !hasNonZeroRates(rates));

            unusableYears.forEach(([year, rates]) => {
                if (rates.gfrInstruction !== undefined) {
                    expect(typeof rates.gfrInstruction).toBe('string');
                }
                expect(year).toMatch(/^\d{4}$/);
            });
        });

        it('should never carry an empty or non-string gfrInstruction', () => {
            Object.values(config.exchangeRates).forEach(rates => {
                if (rates.gfrInstruction === undefined) return;
                expect(typeof rates.gfrInstruction).toBe('string');
                expect(rates.gfrInstruction.trim()).not.toBe('');
            });
        });
    });
});
