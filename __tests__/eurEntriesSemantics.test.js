const fs = require('fs');
const path = require('path');

// `hasEurEntries` decides an end-user label and, historically, whether the workbook created an
// EUR rate row at all. It used to be derived from the presence of Degiro entries even though
// Degiro amounts are already CZK, while crypto — the only EUR-denominated source — was ignored.
// These are source-level guards: the wiring itself is what regressed, and it is not reachable
// from a unit under test without booting the express app.
describe('EUR-entry semantics', () => {
    const readSource = relativePath =>
        fs.readFileSync(path.join(__dirname, '..', relativePath), 'utf8');

    describe('server.js', () => {
        const source = readSource('server.js');

        it('should derive hasEurEntries from the computed currency requirements', () => {
            expect(source).toContain('getCurrencyRequirementsForYears');
            expect(source).toMatch(/hasEurEntries\s*=\s*Object\s*\.\s*values\s*\(\s*currencyRequirementsByYear\s*\)/);
        });

        it('should not derive hasEurEntries from Degiro entries', () => {
            const hasEurLine = source
                .split('\n')
                .filter(line => line.includes('hasEurEntries'))
                .join('\n');

            expect(hasEurLine).not.toContain('Degiro');
        });

        it('should pass the per-year currency requirements into the exchange rate builder', () => {
            expect(source).toMatch(/buildExchangeRatesForYears\([^)]*currencyRequirementsByYear\s*\)/);
        });
    });

    describe('public/ui.js', () => {
        const source = readSource(path.join('public', 'ui.js'));

        it('should label EUR data generically rather than attributing it to Degiro', () => {
            expect(source).toContain('includes EUR-denominated entries');
            expect(source).not.toContain('includes Degiro EUR entries');
        });

        it('should warn that multi-year reports omit copy-ready filing rows', () => {
            expect(source).toContain('select a single year for copy-ready tax-return row values');
        });
    });
});
