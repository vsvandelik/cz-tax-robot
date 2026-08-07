const { readJsonResponse } = require('../public/http');

// Minimal fetch-Response-like stub. Real Response.json() rejects on invalid JSON, which is what
// these tests exercise via `jsonImpl`.
const createResponse = ({ ok, status, jsonImpl }) => ({
    ok,
    ...(status === undefined ? {} : { status }),
    json: jsonImpl,
});

const rejectionOf = async promise => {
    try {
        await promise;
    } catch (e) {
        return e;
    }
    throw new Error('Expected the promise to reject');
};

describe('http', () => {
    describe('readJsonResponse', () => {
        it('should return the parsed body for a successful JSON response', async () => {
            const response = createResponse({
                ok: true,
                status: 200,
                jsonImpl: async () => ({ status: { excel: 'done' }, warnings: [] }),
            });

            const result = await readJsonResponse(response);

            expect(result).toEqual({ status: { excel: 'done' }, warnings: [] });
        });

        it('should throw the server-provided error message for a non-OK JSON response', async () => {
            const response = createResponse({
                ok: false,
                status: 400,
                jsonImpl: async () => ({ error: 'No exchange rate configured for year 2025.' }),
            });

            await expect(readJsonResponse(response, 'Failed to generate report')).rejects.toThrow(
                'No exchange rate configured for year 2025.'
            );
        });

        it('should fall back to a generic message when a non-OK body has no error field', async () => {
            const response = createResponse({
                ok: false,
                status: 500,
                jsonImpl: async () => ({}),
            });

            await expect(readJsonResponse(response, 'Failed to generate report')).rejects.toThrow(
                'Failed to generate report (HTTP 500)'
            );
        });

        it('should fall back to a generic message when a non-OK body is not valid JSON', async () => {
            const response = createResponse({
                ok: false,
                status: 502,
                jsonImpl: async () => { throw new Error('Unexpected token < in JSON'); },
            });

            await expect(readJsonResponse(response, 'Failed to generate report')).rejects.toThrow(
                'Failed to generate report (HTTP 502)'
            );
        });

        it('should throw a clear invalid-response error when an OK body is not valid JSON', async () => {
            const response = createResponse({
                ok: true,
                status: 200,
                jsonImpl: async () => { throw new Error('Unexpected end of JSON input'); },
            });

            await expect(readJsonResponse(response)).rejects.toThrow(/invalid response/i);
        });

        // The helper is shared by every fetch on the page, so the caller names the operation that
        // failed instead of every response being reported as a failed report generation.
        it('should use the generic default fallback message when no fallback is given', async () => {
            const response = createResponse({
                ok: false,
                status: 503,
                jsonImpl: async () => ({}),
            });

            await expect(readJsonResponse(response)).rejects.toThrow('Request failed (HTTP 503)');
        });

        it('should use the caller-provided fallback message', async () => {
            const response = createResponse({
                ok: false,
                status: 404,
                jsonImpl: async () => ({}),
            });

            await expect(readJsonResponse(response, 'Failed to load config')).rejects.toThrow(
                'Failed to load config (HTTP 404)'
            );
        });

        it('should omit the HTTP suffix when the response carries no status', async () => {
            const response = createResponse({
                ok: false,
                jsonImpl: async () => ({}),
            });

            const error = await rejectionOf(readJsonResponse(response, 'Failed to generate report'));

            expect(error.message).toBe('Failed to generate report');
            expect(error.status).toBeUndefined();
        });

        it('should attach the response status to the thrown error', async () => {
            const response = createResponse({
                ok: false,
                status: 400,
                jsonImpl: async () => ({ error: 'selectedYears must be a non-empty array' }),
            });

            const error = await rejectionOf(readJsonResponse(response, 'Failed to generate report'));

            expect(error.message).toBe('selectedYears must be a non-empty array');
            expect(error.status).toBe(400);
        });

        // A body.error that is not a usable string (an object from a framework error handler, a
        // number, an empty string) would surface as "[object Object]" or an empty alert.
        it.each([
            ['an object', { code: 'BOOM' }],
            ['a number', 500],
            ['null', null],
            ['an empty string', ''],
            ['a whitespace-only string', '   '],
        ])('should fall back when body.error is %s', async (_description, errorValue) => {
            const response = createResponse({
                ok: false,
                status: 500,
                jsonImpl: async () => ({ error: errorValue }),
            });

            await expect(readJsonResponse(response, 'Failed to generate report')).rejects.toThrow(
                'Failed to generate report (HTTP 500)'
            );
        });

        it('should read the response body only once', async () => {
            const jsonImpl = jest.fn().mockResolvedValue({ error: 'nope' });
            const response = createResponse({ ok: false, status: 400, jsonImpl });

            await rejectionOf(readJsonResponse(response, 'Failed to generate report'));

            expect(jsonImpl).toHaveBeenCalledTimes(1);
        });

        it('should read the response body only once for a successful response', async () => {
            const jsonImpl = jest.fn().mockResolvedValue({ ok: true });
            const response = createResponse({ ok: true, status: 200, jsonImpl });

            await readJsonResponse(response);

            expect(jsonImpl).toHaveBeenCalledTimes(1);
        });
    });
});
