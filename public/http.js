// Small browser/Node-compatible helper for reading a fetch Response body as JSON while
// surfacing a useful error message instead of a generic failure or a silent JSON parse error.
//
// Loaded as a plain <script> in the browser (exposing `Http` as a global, alongside `UI`), and
// required directly as a CommonJS module in Jest.
const Http = {};

// A server error message is only usable if it is a non-empty string: an object from a framework
// error handler would reach the user as "[object Object]", and an empty string as a blank alert.
const usableErrorMessage = value =>
    (typeof value === 'string' && value.trim() !== '') ? value : null;

// Reads a fetch Response as JSON.
// - On a non-OK response: throws Error(body.error) when the body parses as JSON and carries a
//   usable `error` string, otherwise falls back to `fallbackMessage`, suffixed with the HTTP
//   status when the response exposes one (e.g. 'Failed to generate report (HTTP 500)') so an
//   opaque failure is still diagnosable.
// - On an OK response: returns the parsed JSON, or throws a clear invalid-response error if the
//   body isn't valid JSON (a successful response that isn't parseable JSON is a server bug, not
//   something the caller can recover a message from).
// The thrown error carries `status` so callers can branch on it without re-reading the response.
Http.readJsonResponse = async function readJsonResponse(response, fallbackMessage = 'Request failed') {
    let body;
    let parseError = null;

    try {
        body = await response.json();
    } catch (e) {
        parseError = e;
    }

    const status = typeof response.status === 'number' ? response.status : undefined;
    const fail = message => {
        const error = new Error(message);
        if (status !== undefined) {
            error.status = status;
        }
        throw error;
    };

    if (!response.ok) {
        const serverMessage = (parseError || !body) ? null : usableErrorMessage(body.error);
        const fallback = status !== undefined
            ? `${fallbackMessage} (HTTP ${status})`
            : fallbackMessage;
        fail(serverMessage || fallback);
    }

    if (parseError) {
        fail('Invalid response from server: expected JSON');
    }

    return body;
};

if (typeof module !== 'undefined' && module.exports) {
    module.exports = Http;
}
