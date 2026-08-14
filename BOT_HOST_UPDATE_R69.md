# BotHost update R69

## Root cause
Live shop 41000 proved that the manager cabinet `invoice/getInvoiceProducts` payload is not the same DTO as the Seller OpenAPI full FBO invoice. R67/R68 therefore rejected at least one manager-detail line as `invalid_invoice_quantity`.

## Production change
- historical FBO loss events now come from `GET /v1/shop/{shopId}/invoice`
- page size is fixed at 50 for the Seller OpenAPI invoice history
- quantities are read from the full invoice SKU DTO (`quantityToStock`, `quantityAccepted`)
- manager `getInvoiceProducts` is not called for loss quantities
- every ACCEPTED invoice must expose at least one SKU line or the scan fails closed
- any cross-shop record fails closed
- R67 event/re-sort logic and net compensation pricing are preserved

## Live verification
After deploy, shop 41000 diagnostics should show:

- `history_formula_version=11`
- `history_mapping_strategy=r69_seller_openapi_full_invoice`
- `history_invoice_source=seller_openapi_shop_invoice_full_dto`
- `history_manager_invoice_detail_calls=0`
- `history_error=none`
- `history_authoritative=True`

Then compare the loss rows against the Market Plus baseline (94 SKU / 213 units as of 2026-08-12).