# BotHost update R68

## Why
Shop 41000 reached R67 after deployment but the live diagnostic failed closed with `invalid_invoice_quantity` and returned 0 lost SKU.

## Fix
- accept documented `quantityAccepted` / `quantityToStock`
- accept manager/legacy aliases `acceptedQuantity`, `accepted`, `toStock`, `quantity`
- treat `quantityAccepted > quantityToStock` as zero shortfall (over-acceptance), not a global reconciliation failure
- keep missing or negative quantities fail-closed
- emit aggregate quantity-normalization diagnostics without logging raw invoice payloads

## Verification after deploy
Run admin loss diagnostic for shop 41000. Expected log marker:

`R68 invoice quantity compatibility shop=41000 ... history_error=none authoritative=True`

Then compare the generated loss workbook against the Market Plus control (94 SKU / 213 units as of 2026-08-12).
