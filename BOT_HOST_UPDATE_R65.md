# BotHost update R65 — accurate FBO loss ledger

## Root cause

The removed R63 calculation subtracted the paginated `finance/orders` result
from all-time accepted FBO invoices. That endpoint is not an all-time sales
ledger, so shop 41000 was falsely reported as 295 SKU / 63,969 units instead
of the Market Plus control of 94 SKU / 213 units.

## R65 calculation

For each uniquely mapped current SKU:

1. Sum accepted units from non-cancelled FBO invoices.
2. Read the documented all-time `quantitySold` counter.
3. Subtract terminal `COMPLETED` FBS/DBS units from `quantitySold` to isolate
   FBO sales.
4. Add every current FBO stock state, completed seller-return invoices,
   recent buyer returns still in transit, and documented compensation.
5. Report only a positive difference where all required sources and the SKU
   mapping are complete. A zero is authoritative only when the whole accepted
   SKU scope is complete.

`quantityReturned` remains an audit field and is not subtracted from
`quantitySold`; doing so double-counts buyer returns. `finance/orders` is used
only for recent returns in transit, compensation and price—not as sales
history.

## Admin diagnostics

- Only the start and final messages are sent; there are no minute-by-minute
  progress notifications.
- The workbook now contains a complete `FBO ledger` sheet for every current
  SKU with accepted units, total sold, terminal FBS/DBS, FBO sold, stock,
  returns, compensation, accounted units, calculated loss and exclusion
  reason.
- Client messages are not sent by the admin diagnostic.

## Deploy and verify

Deploy the merge commit on BotHost and confirm startup contains:

```text
LOSS_RECONCILIATION_R65_LOADED: production_history_inference=True
LOSS_DIAGNOSTICS_R65_LOADED: official quantityMissing + documented-counter FBO ledger + no progress spam
```

Run the administrator loss diagnostic once for shop `41000`. The result and
Excel file are posted only to the administrator chat. No client interaction is
required.

