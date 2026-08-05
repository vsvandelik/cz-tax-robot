# ESPP Gain Rebase Implementation Plan

> **For agentic workers:** REQUIRED: Use superpowers:subagent-driven-development (if subagents available) or superpowers:executing-plans to implement this plan. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Rebase PR #2 onto current upstream master and make Microsoft Fidelity ESPP tax output use strictly validated `Gain from Purchase` data.

**Architecture:** Preserve the parser-to-translator-to-workbook data flow, but represent unavailable annual-summary gain as missing data and validate all ESPP entries in a focused top-level module before workbook rendering. Integrate the PR's gain columns into upstream's current Excel structure, map expected validation failures to HTTP 400, and document the Czech Section 6 tax-base and Section 38 exchange-rate assumptions.

**Tech Stack:** Node.js, CommonJS, Express, excel4node, Jest, Git/GitHub CLI

---

## File Structure

- Create `esppGainValidator.js`: validate translated ESPP entries and construct stable `INVALID_ESPP_GAIN` errors.
- Create `__tests__/esppGainValidator.test.js`: unit tests for valid, zero, missing, negative, non-finite, and annual-summary values.
- Modify `fidelityTranslator.js`: omit empty annual ESPP entries and preserve missing gain for annual activity.
- Modify `__tests__/fidelityTranslator.test.js`: cover annual-summary absence/unavailability and quarterly pass-through.
- Modify `excelGenerator.js`: invoke validation and integrate gain columns/formulas into current upstream workbook.
- Modify `__tests__/excelGenerator.test.js`: cover valid workbook generation and validation rejection.
- Modify `server.js`: map `INVALID_ESPP_GAIN` to HTTP 400 in the year-selection route.
- Modify/create a route-focused Jest test according to existing server export/test patterns after upstream rebase inspection.
- Modify `README.md` and `docs/config-extraction-and-tests.md`: remove obsolete percentage configuration and document legal/data assumptions.
- Preserve `docs/superpowers/specs/2026-08-04-espp-gain-rebase-design.md`.

## Chunk 1: Rebase and Core Validation

### Task 1: Rebase the PR Work onto Current Upstream Master

**Files:**
- Modify through conflict resolution: `excelGenerator.js`
- Modify through conflict resolution: `__tests__/excelGenerator.test.js`
- Preserve: `docs/superpowers/specs/2026-08-04-espp-gain-rebase-design.md`
- Preserve: `docs/superpowers/plans/2026-08-04-espp-gain-rebase.md`

- [ ] **Step 1: Capture the exact branch tips and create a local backup ref**

Run:

```powershell
git fetch upstream master
git fetch origin fix/espp-gain-from-purchase
git branch backup/pr2-before-rebase origin/fix/espp-gain-from-purchase
git rev-parse upstream/master origin/fix/espp-gain-from-purchase backup/pr2-before-rebase
```

Expected: the remote PR tip and backup ref resolve to the same SHA; upstream master resolves to its latest SHA.

- [ ] **Step 2: Rebase the functional PR commits while preserving planning commits**

Run:

```powershell
git rebase --onto upstream/master 0b4712bd0e9aa1b83eb6924aa82852c2982db5d6 copilot/pr2-rebase
```

Expected: Git stops only on genuine overlapping changes, primarily `excelGenerator.js` and `__tests__/excelGenerator.test.js`.

- [ ] **Step 3: Resolve each conflict by preserving both upstream and PR behavior**

For `excelGenerator.js`, retain upstream crypto/tax-form locale keys, sheets, formulas, and row names. Integrate the PR's ESPP columns:

```javascript
gainUSD: 'Gain from Purchase (USD)',
gainCZK: 'Gain from Purchase (CZK)',
```

and Czech equivalents:

```javascript
gainUSD: 'Příjem z nákupu (USD)',
gainCZK: 'Příjem z nákupu (CZK)',
```

Keep the gain columns in the ESPP table and include the CZK gain total in employment income. Do not restore `esppDiscount`.

For `__tests__/excelGenerator.test.js`, retain upstream workbook inspection helpers and all crypto/tax-form tests, then adapt PR fixtures to include explicit valid `gainFromPurchase`.

- [ ] **Step 4: Continue the rebase after each resolved commit**

Run:

```powershell
git add excelGenerator.js __tests__/excelGenerator.test.js
git rebase --continue
```

Repeat conflict resolution and `git rebase --continue` until complete.

Expected: branch history begins at current `upstream/master` and includes the
rebased PR, design, and committed plan.

- [ ] **Step 5: Verify upstream changes were not dropped**

Run:

```powershell
git diff --check
git diff --stat upstream/master...HEAD
git log --oneline --decorate upstream/master..HEAD
npm test -- --runInBand
```

Expected: no whitespace errors; crypto and current tax-form tests remain present; tests either pass or fail only on the known strict-validation behavior not yet implemented.

### Task 2: Define Strict ESPP Gain Validation with TDD

**Files:**
- Create: `esppGainValidator.js`
- Create: `__tests__/esppGainValidator.test.js`

- [ ] **Step 1: Write failing tests for accepted values**

Create tests:

```javascript
const { validateEsppGains } = require('../esppGainValidator');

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
});
```

- [ ] **Step 2: Write failing tests for rejected values and error contract**

Add a table-driven test for `undefined`, `null`, `NaN`, `Infinity`, `-1`, and a numeric string. Assert:

```javascript
expect(error.code).toBe('INVALID_ESPP_GAIN');
expect(error.message).toContain('01-12-2025');
expect(error.message).toContain('Employee Stock Purchase Summary');
```

Use an entry without a date to assert the fallback identifier `ESPP purchase 1`.

- [ ] **Step 3: Run the validator tests and verify failure**

Run:

```powershell
npx jest __tests__/esppGainValidator.test.js --runInBand
```

Expected: FAIL because `esppGainValidator.js` does not exist.

- [ ] **Step 4: Implement the minimal validator**

Create:

```javascript
const INVALID_ESPP_GAIN = 'INVALID_ESPP_GAIN';

function createInvalidEsppGainError(entry, index) {
    const identifier = entry.date || `ESPP purchase ${index + 1}`;
    const error = new Error(
        `Missing or invalid Gain from Purchase for ${identifier}. ` +
        'Upload the quarterly Fidelity statement containing the Employee Stock Purchase Summary.'
    );
    error.code = INVALID_ESPP_GAIN;
    return error;
}

function validateEsppGains(esppStocks = []) {
    esppStocks.forEach((entry, index) => {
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
```

- [ ] **Step 5: Run the validator tests**

Run:

```powershell
npx jest __tests__/esppGainValidator.test.js --runInBand
```

Expected: PASS.

- [ ] **Step 6: Commit the validator**

Run:

```powershell
git add esppGainValidator.js __tests__/esppGainValidator.test.js
git commit -m "Validate Fidelity ESPP gain data"
```

## Chunk 2: Translator, Workbook, and API Integration

### Task 3: Distinguish Annual ESPP Absence from Unavailable Gain

**Files:**
- Modify: `fidelityTranslator.js`
- Modify: `__tests__/fidelityTranslator.test.js`

- [ ] **Step 1: Write a failing annual-summary no-activity test**

Add:

```javascript
it('omits annual ESPP data when no purchases occurred', () => {
    const result = translateFidelityReports([{
        periodIsWholeYear: true,
        period: '01/01/2025 - 12/31/2025',
        stocks: { received: 1000 },
        dividends: { received: 50, taxesPaid: 7.5 },
        espp: { bought: 0 },
    }]);

    expect(result.esppStocks).toEqual([]);
});
```

- [ ] **Step 2: Write a failing annual-summary unavailable-gain test**

Add:

```javascript
it('marks annual ESPP activity as missing per-purchase gain', () => {
    const result = translateFidelityReports([{
        periodIsWholeYear: true,
        period: '01/01/2025 - 12/31/2025',
        stocks: { received: 1000 },
        dividends: { received: 50, taxesPaid: 7.5 },
        espp: { bought: 500 },
    }]);

    expect(result.esppStocks).toStrictEqual([{
        date: '01/01/2025 - 12/31/2025',
        amount: 1,
        pricePerUnit: 500,
        price: 500,
        gainFromPurchase: undefined,
        source: 'Fidelity',
    }]);
});
```

- [ ] **Step 3: Run focused translator tests**

Run:

```powershell
npx jest __tests__/fidelityTranslator.test.js --runInBand
```

Expected: FAIL because annual translation currently always emits an ESPP entry with gain `0`.

- [ ] **Step 4: Implement annual translation semantics**

Build the annual `esppStocks` value separately:

```javascript
const esppStocks = yearlyReport.espp.bought
    ? [{
        date: yearlyReport.period,
        amount: 1,
        pricePerUnit: yearlyReport.espp.bought,
        price: yearlyReport.espp.bought,
        gainFromPurchase: undefined,
        source: 'Fidelity',
    }]
    : [];
```

Return `esppStocks` in the annual result. Preserve quarterly `gainFromPurchase` pass-through unchanged.

- [ ] **Step 5: Run focused translator and validator tests**

Run:

```powershell
npx jest __tests__/fidelityTranslator.test.js __tests__/esppGainValidator.test.js --runInBand
```

Expected: PASS.

- [ ] **Step 6: Commit annual translation handling**

Run:

```powershell
git add fidelityTranslator.js __tests__/fidelityTranslator.test.js
git commit -m "Distinguish unavailable annual ESPP gain"
```

### Task 4: Enforce Validation Before Workbook Rendering

**Files:**
- Modify: `excelGenerator.js`
- Modify: `__tests__/excelGenerator.test.js`

- [ ] **Step 1: Write failing generator rejection tests**

Import `INVALID_ESPP_GAIN` and add tests that `generate()` throws for an ESPP entry with missing gain and for an annual-summary entry with missing gain:

```javascript
expect(() => generate(makeInput({
    esppStocks: [{
        date: `01-12-${knownYear}`,
        amount: 11,
        pricePerUnit: 12,
        price: 132,
        source: 'Fidelity',
    }],
}))).toThrow(expect.objectContaining({ code: INVALID_ESPP_GAIN }));
```

Ensure all unrelated ESPP fixtures in the test file contain valid gain values.

- [ ] **Step 2: Write a zero-gain success test**

Add:

```javascript
it('accepts an explicit zero Gain from Purchase', () => {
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
});
```

- [ ] **Step 3: Run focused generator tests and verify failure**

Run:

```powershell
npx jest __tests__/excelGenerator.test.js --runInBand
```

Expected: rejection tests FAIL because generation does not invoke validation and still uses a zero fallback.

- [ ] **Step 4: Invoke validation at the start of generation**

At module scope:

```javascript
const { validateEsppGains } = require('./esppGainValidator');
```

At the start of `generate(input)` before workbook creation:

```javascript
validateEsppGains(input.esppStocks);
```

Replace:

```javascript
const gain = s.gainFromPurchase || 0;
```

with:

```javascript
const gain = s.gainFromPurchase;
```

- [ ] **Step 5: Run focused generator tests**

Run:

```powershell
npx jest __tests__/excelGenerator.test.js __tests__/esppGainValidator.test.js --runInBand
```

Expected: PASS.

- [ ] **Step 6: Commit workbook validation**

Run:

```powershell
git add excelGenerator.js __tests__/excelGenerator.test.js
git commit -m "Require valid gain before ESPP workbook output"
```

### Task 5: Map Expected Validation Failures to HTTP 400

**Files:**
- Modify: `server.js`
- Modify: `__tests__/serverHelpers.test.js` only if extracting a pure mapping helper there follows the post-rebase code pattern
- Otherwise create: `__tests__/server.test.js`

- [ ] **Step 1: Inspect the post-rebase server export/test seam**

Run:

```powershell
Get-Content server.js -Tail 80
git grep -n -E "module.exports|supertest|select-years|Error generating excel" -- __tests__ server.js
```

Expected: identify whether the Express app is exported. Prefer a pure helper over adding a new dependency.

- [ ] **Step 2: Write a failing pure error-status test**

If the app is not exported, add a small response helper to `serverHelpers.js`
that owns both the status and body contract:

```javascript
function sendExcelGenerationError(res, error) {
    const status = error && error.code === 'INVALID_ESPP_GAIN' ? 400 : 500;
    return res.status(status).json({ error: error.message });
}
```

First add tests:

```javascript
const res = {
    status: jest.fn().mockReturnThis(),
    json: jest.fn().mockReturnThis(),
};

sendExcelGenerationError(res, {
    code: 'INVALID_ESPP_GAIN',
    message: 'invalid gain',
});
expect(res.status).toHaveBeenCalledWith(400);
expect(res.json).toHaveBeenCalledWith({ error: 'invalid gain' });
```

Add a second test asserting an unexpected `Error` produces status 500 and its
message.

- [ ] **Step 3: Run the focused tests and verify failure**

Run:

```powershell
npx jest __tests__/serverHelpers.test.js --runInBand
```

Expected: FAIL because `sendExcelGenerationError` is not exported.

- [ ] **Step 4: Implement and use the status mapping**

Export `sendExcelGenerationError` and update the route catch:

```javascript
sendExcelGenerationError(res, e);
```

Keep logging and `report.status.excel = 'failed'`.

- [ ] **Step 5: Run server-helper and generator tests**

Run:

```powershell
npx jest __tests__/serverHelpers.test.js __tests__/excelGenerator.test.js --runInBand
```

Expected: PASS.

- [ ] **Step 6: Commit API error mapping**

Run:

```powershell
git add server.js serverHelpers.js __tests__/serverHelpers.test.js
git commit -m "Return bad request for invalid ESPP gain"
```

## Chunk 3: Documentation, Verification, and PR Delivery

### Task 6: Update User and Maintainer Documentation

**Files:**
- Modify: `README.md`
- Modify: `docs/config-extraction-and-tests.md`
- Modify if necessary: PR body via `gh pr edit`

- [ ] **Step 1: Remove obsolete discount configuration documentation**

Delete examples and descriptions of `esppDiscount` from `README.md` and `docs/config-extraction-and-tests.md`. Keep only the exchange-rate configuration.

- [ ] **Step 2: Document the ESPP data requirement**

Add concise text stating:

```markdown
For Microsoft Fidelity ESPP purchases, upload the quarterly statement that
contains the Employee Stock Purchase Summary. The annual summary does not
contain Gain from Purchase and cannot be used to calculate the ESPP employment
benefit.
```

- [ ] **Step 3: Document the Czech tax assumptions**

State that:

- the workbook assumes Microsoft ESPP income is taxable in the acquisition year;
- `Gain from Purchase` is used as evidence of the Section 6(3) difference between market value at acquisition and employee consideration;
- USD values use the configured annual unified rate under Section 38;
- users must not mix annual unified and daily CNB conversion methods within one tax year;
- this is calculation guidance, not individualized tax advice.

- [ ] **Step 4: Verify stale references are gone**

Run:

```powershell
git grep -n -E "esppDiscount|purchasePrice / 0\.9|configured 10%|Sleva pro ESPP" -- README.md docs config.json server.js excelGenerator.js __tests__
```

Expected: no active obsolete behavior references. The intentional negative
assertion in `__tests__/config.test.js` and historical design text that clearly
documents removal may remain.

- [ ] **Step 5: Commit documentation**

Run:

```powershell
git add README.md docs/config-extraction-and-tests.md
git commit -m "Document Fidelity ESPP tax assumptions"
```

### Task 7: Verify the Complete Rebased Change

**Files:**
- Verify all modified files

- [ ] **Step 1: Run targeted tests together**

Run:

```powershell
npx jest __tests__/esppGainValidator.test.js __tests__/fidelityTranslator.test.js __tests__/excelGenerator.test.js __tests__/serverHelpers.test.js --runInBand
```

Expected: all targeted tests pass.

- [ ] **Step 2: Run the complete suite**

Run:

```powershell
npm test -- --runInBand
```

Expected: all Jest suites and tests pass with no haste-map collision.

- [ ] **Step 3: Inspect repository integrity and final diff**

Run:

```powershell
git status --short
git diff --check
git diff --stat upstream/master...HEAD
git diff upstream/master...HEAD -- config.json fidelityReportsParser.js fidelityTranslator.js esppGainValidator.js excelGenerator.js server.js README.md docs/config-extraction-and-tests.md __tests__
```

Expected: clean worktree; no conflict markers; only intended PR, validation, test, and documentation changes.

- [ ] **Step 4: Review commit history**

Run:

```powershell
git log --oneline --decorate upstream/master..HEAD
```

Expected: coherent rebased PR commits followed by focused design, validation, integration, documentation, and plan commits.

### Task 8: Review, Push, and Resolve the GitHub Comment

**Files:**
- No repository files unless review finds a defect

- [ ] **Step 1: Invoke `superpowers:requesting-code-review`**

Dispatch a code reviewer against `upstream/master...HEAD`. Fix any high-confidence correctness issues and repeat targeted/full verification.

- [ ] **Step 2: Confirm the remote PR branch has not moved**

Run:

```powershell
git fetch origin fix/espp-gain-from-purchase
git rev-parse origin/fix/espp-gain-from-purchase backup/pr2-before-rebase
```

Expected: both SHAs match. If they differ, stop and inspect the new remote commits instead of pushing.

- [ ] **Step 3: Push the rebased branch safely**

Run:

```powershell
git push --force-with-lease=refs/heads/fix/espp-gain-from-purchase:$(git rev-parse backup/pr2-before-rebase) origin HEAD:fix/espp-gain-from-purchase
```

Expected: push succeeds and only replaces the known pre-rebase PR tip.

- [ ] **Step 4: Update the PR description**

Use `gh pr edit 2 --repo nikuklic/cz-tax-robot --body-file <temporary-file>` to state:

- rebased onto current master;
- strict quarterly Fidelity `Gain from Purchase` requirement;
- missing/invalid gain returns an actionable error;
- Czech Section 6(3) and Section 38 assumptions;
- full test result.

Delete the temporary body file afterward.

Create the temporary file under the session artifact directory or as a named
file inside the worktree, and delete it immediately after `gh pr edit` so it
cannot pollute the final Git status.

- [ ] **Step 5: Reply to the linked comment**

Run:

```powershell
gh api repos/nikuklic/cz-tax-robot/issues/2/comments `
  -f body='Rebased onto current master and resolved the conflicts. The ESPP path now requires Fidelity quarterly-statement Gain from Purchase data instead of estimating or silently using zero, with tests and documentation for the Czech Section 6/Section 38 assumptions.'
```

Expected: GitHub returns the created comment URL.

- [ ] **Step 6: Verify PR mergeability and checks**

Run:

```powershell
gh pr view 2 --repo nikuklic/cz-tax-robot --json headRefOid,baseRefOid,mergeable,mergeStateStatus,statusCheckRollup,url
```

Expected: the head SHA matches the pushed branch; the PR is mergeable or only waiting on external checks/review, not conflicts.
