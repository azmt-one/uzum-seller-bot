# BotHost update: R124 loss-scope and review-window hotfix

Release: `2026.08.26-r124-loss-scope-review-window`

## Fixed

- Calculated FBO-loss candidates are now blocked when unmapped or ambiguous
  outbound movements could reduce the apparent gap. This prevents incomplete
  return/FBS/DBS mapping from producing gross false-loss totals.
- Candidate rows remain available only for a complete movement reconciliation
  or a mathematically safe invoice-only lower bound. They remain non-confirmed,
  non-claimable, and excluded from automatic notifications.
- A repeated review page no longer discards the successfully loaded current
  review window. The bot shows that window with an explicit incomplete-archive
  warning and never treats it as a complete notification baseline.
- The review access check now validates the same all-page loader used by the
  inbox and reports a usable partial window honestly.

## Verification

- The Market Plus control workbook remains QA-only: 94 SKU, 213 units, and
  24,935,621 UZS in its historical snapshot. No control row is copied into
  production output.
- Regression coverage blocks the previously observed 295 SKU / 63,969-unit
  incomplete-scope shape.
- Repeated-page, page-limit, later-page failure, exact-loss arithmetic, and
  safe invoice-only lower-bound paths are covered.

## BotHost

1. Pull the current `main` branch and restart the service.
2. Confirm `LOSS_SCOPE_R124_LOADED` in startup logs.
3. Run the administrator loss diagnostic for the target Shop ID. It sends one
   start message and one final result; the client is not contacted.
