# BotHost update: R117 editable Word claims

Release: `2026.08.22-r117-editable-word-claims`

## What changed

- The manual `Претензии` route now sends an editable `.docx` claim instead of a PDF.
- The accompanying Excel register remains unchanged and is generated from the same rows as the Word claim.
- Seller details, shop ID, products, SKU/variants, barcodes, quantities, and available compensation values are prefilled.
- Possible FBO loss rows are labeled `Возможные потери` and remain available only through the seller's explicit manual request.
- DOCX containers are validated before Telegram delivery.

## Deploy

1. Pull the merged `main` branch in BotHost.
2. Restart the bot process.
3. Confirm the startup log contains:

   `EDITABLE_WORD_CLAIMS_R117_LOADED`

4. Open `Претензии` for a connected shop with claim rows and confirm that Telegram delivers one `.xlsx` register and one editable `.docx` claim for each available claim type.
