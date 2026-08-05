const INVALID_ESPP_GAIN = 'INVALID_ESPP_GAIN';

function createInvalidEsppGainError(entry, index) {
    const identifier = entry && typeof entry === 'object' && entry.date
        ? entry.date
        : `ESPP purchase ${index + 1}`;
    const error = new Error(
        `Missing or invalid Gain from Purchase for ${identifier}. ` +
        'Upload the quarterly Fidelity statement containing the Employee Stock Purchase Summary.'
    );
    error.code = INVALID_ESPP_GAIN;
    return error;
}

function validateEsppGains(esppStocks = []) {
    const entries = esppStocks === null ? [] : esppStocks;
    entries.forEach((entry, index) => {
        if (entry === null || typeof entry !== 'object') {
            throw createInvalidEsppGainError(entry, index);
        }

        const gain = entry.gainFromPurchase;
        if (typeof gain !== 'number' || !Number.isFinite(gain) || gain < 0) {
            throw createInvalidEsppGainError(entry, index);
        }
    });
}

module.exports = {
    INVALID_ESPP_GAIN,
    validateEsppGains,
};
