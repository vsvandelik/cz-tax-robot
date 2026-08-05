const {
    INVALID_ESPP_GAIN,
    validateEsppGains,
} = require('../esppGainValidator');

function captureError(callback) {
    try {
        callback();
    } catch (error) {
        return error;
    }

    throw new Error('Expected callback to throw');
}

describe('validateEsppGains', () => {
    it('accepts an empty ESPP list', () => {
        expect(() => validateEsppGains([])).not.toThrow();
    });

    it('accepts a finite positive gain', () => {
        expect(() => validateEsppGains([
            { date: '01-12-2025', gainFromPurchase: 15.23, source: 'Fidelity' },
        ])).not.toThrow();
    });

    it('accepts an explicit numeric zero', () => {
        expect(() => validateEsppGains([
            { date: '01-12-2025', gainFromPurchase: 0, source: 'Fidelity' },
        ])).not.toThrow();
    });

    it.each([
        ['undefined', undefined],
        ['null', null],
        ['NaN', NaN],
        ['Infinity', Infinity],
        ['negative number', -1],
        ['numeric string', '15.23'],
    ])('rejects %s gain with actionable context', (description, gainFromPurchase) => {
        const error = captureError(() => validateEsppGains([
            { date: '01-12-2025', gainFromPurchase, source: 'Fidelity' },
        ]));

        expect(INVALID_ESPP_GAIN).toBe('INVALID_ESPP_GAIN');
        expect(error).toBeInstanceOf(Error);
        expect(error.code).toBe('INVALID_ESPP_GAIN');
        expect(error.message).toContain('01-12-2025');
        expect(error.message).toContain('Employee Stock Purchase Summary');
    });

    it('uses a numbered fallback when the entry date is missing', () => {
        const error = captureError(() => validateEsppGains([
            { gainFromPurchase: undefined, source: 'Fidelity' },
        ]));

        expect(error.message).toContain('ESPP purchase 1');
    });
});
