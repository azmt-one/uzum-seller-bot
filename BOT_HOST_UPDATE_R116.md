# BotHost update: R116 manual possible-loss claims

Release: `2026.08.22-r116-manual-possible-loss-claim`

## What changed

- The manual `Претензии` route now includes possible FBO losses that passed the full `quantityAccepted` movement reconciliation.
- Seller details, products, SKU/barcodes, quantities, and available compensation values are inserted into the PDF claim.
- The accompanying Excel register is generated from the same rows as the PDF.
- Candidate arithmetic is revalidated immediately before document generation.
- Background loss notifications and automatic claim generation remain disabled for possible-loss rows.

## Deploy

1. Pull the merged `main` branch in BotHost.
2. Restart the bot process.
3. Confirm the startup log contains:

   `POSSIBLE_LOSS_CLAIMS_R116_LOADED`

4. Open `Претензии` for a shop with possible FBO losses and confirm that both the Excel register and the prefilled PDF are delivered.
