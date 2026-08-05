# ESPP Gain Rebase and Czech Tax Validity Design

## Goal

Rebase PR #2 onto the current upstream `master`, preserve all newer upstream
functionality, and make Microsoft Fidelity ESPP reporting fail safely when the
statutory employment-income amount cannot be derived from the uploaded
statement.

## Scope

The change targets Microsoft ESPP purchases reported by Fidelity. Microsoft
does not support the Czech employee-share tax deferral for this workflow, so
the workbook continues to report the employment benefit in the acquisition
year. General deferred-tax-plan support is out of scope.

## Legal Model

For a discounted employee share acquisition, the Czech employment benefit is
the difference between the share's usual market value at acquisition and the
amount paid by the employee under Section 6(3) of Act No. 586/1992 Coll.

Fidelity's `Gain from Purchase` is used as evidence of that difference, not as
an independent legal definition. This is more accurate than reconstructing the
benefit from a configured nominal discount because the statement reflects the
actual purchase values and rounding.

The USD benefit is converted to CZK using the configured annual unified
exchange rate under Section 38. The workbook and documentation must identify
that method so users do not mix it with daily exchange rates within the same
tax period.

## Data Flow

1. The Fidelity quarterly-statement parser reads `Gain from Purchase` from the
   `Employee Stock Purchase Summary`.
2. The Fidelity translator carries the parsed value unchanged into each ESPP
   stock entry.
3. A focused ESPP validation helper validates the selected tax years before
   Excel generation.
4. The Excel generator writes the USD gain and converts it to CZK using the
   selected year's configured USD/CZK rate.
5. The CZK gain is included in the employment-income summary and tax-form
   instructions.

Annual Fidelity summaries do not contain the required per-purchase gain. The
translator must therefore:

- omit the ESPP entry when the annual summary reports no ESPP purchases; and
- represent annual-summary ESPP activity as unavailable data, not as numeric
  zero, so validation can require the corresponding quarterly statement.

## Validation and Error Handling

Every selected Fidelity ESPP purchase must contain an explicitly parsed,
finite, non-negative `gainFromPurchase` number. The implementation must
distinguish a genuine numeric zero from missing or annual-summary-only data;
truthiness checks such as `value || 0` are prohibited.

A standalone top-level `esppGainValidator.js` module owns this rule so it can
be tested separately from workbook rendering. Excel generation invokes the
helper before writing the workbook. Invalid data raises an error carrying the
stable code `INVALID_ESPP_GAIN`. The `/status/:token/select-years` API catch
path branches on that code, maps it to HTTP 400, and returns its actionable
message; unexpected generation failures remain HTTP 500.

The validation message must identify the affected purchase by date when
available and instruct the user to upload the quarterly Fidelity statement
containing the `Employee Stock Purchase Summary`.

There is no configured-percentage fallback and no silent zero fallback. An
estimated value could understate employment income and would contradict the
strict source-data requirement.

Existing exchange-rate behavior remains intact: missing rates produce warnings
and zero CZK values. This intentionally differs from ESPP gain handling because
the requested strict source-data rule applies specifically to the tax-base
amount.

## Rebase Strategy

Create a local backup ref for the pre-rebase PR tip, then rebase the PR work
onto the current `upstream/master`. Resolve the
overlapping changes in `excelGenerator.js` and its tests by integrating the
ESPP gain columns and formulas into the latest upstream workbook structure.
Preserve upstream crypto reporting, renamed tax-form sheets and rows, and all
other changes introduced after the original PR base.

The final branch should contain the rebased functional commits plus the design
commit and any focused validation, documentation, and test commits required by
this design.

## Tests

Add focused coverage for:

- exact `Gain from Purchase` parsing and translator pass-through;
- explicit numeric zero remaining distinguishable from missing data;
- rejection of missing, negative, `NaN`, or otherwise invalid gain values;
- successful annual-report processing when no ESPP activity exists;
- rejection of annual-summary ESPP activity without quarterly gain data;
- successful Excel generation with valid Fidelity ESPP gain data;
- correct USD-to-CZK formula integration on the latest upstream workbook;
- HTTP 400 mapping for `INVALID_ESPP_GAIN` while unexpected errors remain 500;
- preservation of all current upstream tests and PR behavior.

Run the complete Jest suite after the rebase and inspect the final diff against
`upstream/master`.

## Delivery

Update the existing PR branch using `git push --force-with-lease` because the
requested rebase rewrites its history. Reply to the linked GitHub comment after
the push, stating that conflicts are resolved and summarizing the strict
Fidelity-gain validation and Czech-law assumptions.

If the lease is rejected because the remote branch moved, stop without
overwriting it, inspect the new remote commits, and reconcile them before any
subsequent push.
