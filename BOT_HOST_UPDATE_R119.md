# BotHost update: R119 blank Word claim template

Release: `2026.08.23-r119-blank-claim-template`

## What changed

- The Word claim now follows an original graphite-and-slate layout with a compact recipient block and a repeating goods-table header.
- Seller name, company, tax number, bank account, MFO, shop ID, date, and signature are intentionally left blank for the client to edit.
- The claim can be generated without a saved seller profile.
- Stored seller details are not inserted into the Word file.
- Bot branding, API attribution, and Market Plus links or styling are not used.

## BotHost

1. Pull the current `main` branch.
2. Restart the service.
3. Confirm the startup marker:
   `BLANK_WORD_CLAIMS_R119_LOADED`
