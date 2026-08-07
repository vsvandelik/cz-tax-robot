const { readJsonResponse } = require('../public/http');

// Minimal fetch-Response-like stub. Real Response.json() rejects on invalid JSON, which is what
// these tests exercise via `jsonImpl`.
const createResponse = ({ ok, jsonImpl }) => ({
    ok,
    json: jsonImpl,
});

describe('http', () => {
    describe('readJsonResponse', () => {
        it('should return the parsed body for a successful JSON response', async () => {
            const response = createResponse({
                ok: true,
                jsonImpl: async () => ({ status: { excel: 'done' }, warnings: [] }),
            });

            const result = await readJsonResponse(response);

            expect(result).toEqual({ status: { excel: 'done' }, warnings: [] });
        });

        it('should throw the server-provided error message for a non-OK JSON response', async () => {
            const response = createResponse({
                ok: false,
                jsonImpl: async () => ({ error: 'No exchange rate configured for year 2025.' }),
            });

            await expect(readJsonResponse(response)).rejects.toThrow(
                'No exchange rate configured for year 2025.'
            );
        });

        it('should fall back to a generic message when a non-OK body has no error field', async () => {
            const response = createResponse({
                ok: false,
                jsonImpl: async () => ({}),
            });

            await expect(readJsonResponse(response)).rejects.toThrow('Failed to generate report');
        });

        it('should fall back to a generic message when a non-OK body is not valid JSON', async () => {
            const response = createResponse({
                ok: false,
                jsonImpl: async () => { throw new Error('Unexpected token < in JSON'); },
            });

            await expect(readJsonResponse(response)).rejects.toThrow('Failed to generate report');
        });

        it('should throw a clear invalid-response error when an OK body is not valid JSON', async () => {
            const response = createResponse({
                ok: true,
                jsonImpl: async () => { throw new Error('Unexpected end of JSON input'); },
            });

            await expect(readJsonResponse(response)).rejects.toThrow(/invalid response/i);
        });
    });
});
