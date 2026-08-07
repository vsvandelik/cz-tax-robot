// Small browser/Node-compatible helper for reading a fetch Response body as JSON while
// surfacing a useful error message instead of a generic "Failed to generate report" or a
// silent JSON parse failure.
//
// Loaded as a plain <script> in the browser (exposing `Http` as a global, alongside `UI`), and
// required directly as a CommonJS module in Jest.
const Http = {};

// Reads a fetch Response as JSON.
// - On a non-OK response: throws Error(body.error) when the body parses as JSON and carries an
//   `error` field, otherwise falls back to Error('Failed to generate report').
// - On an OK response: returns the parsed JSON, or throws a clear invalid-response error if the
//   body isn't valid JSON (a successful response that isn't parseable JSON is a server bug, not
//   something the caller can recover a message from).
Http.readJsonResponse = async function readJsonResponse(response) {
    let body;
    let parseError = null;

    try {
        body = await response.json();
    } catch (e) {
        parseError = e;
    }

    if (!response.ok) {
        const message = (!parseError && body && body.error) || 'Failed to generate report';
        throw new Error(message);
    }

    if (parseError) {
        throw new Error('Invalid response from server: expected JSON');
    }

    return body;
};

if (typeof module !== 'undefined' && module.exports) {
    module.exports = Http;
}
