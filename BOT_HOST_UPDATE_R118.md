# BotHost update: R118 minimal Word claims

Release: `2026.08.22-r118-minimal-word-claims`

## What changed

- Word claims use a neutral, minimal black-and-white layout.
- All Seller Pro branding was removed from the claim body, footer, and document metadata.
- The `сформировано по данным Uzum API` footer was removed.
- The editable seller details, calculation note, goods table, totals, and signature remain.

## BotHost

1. Pull the current `main` branch.
2. Restart the service.
3. Confirm the startup marker:
   `MINIMAL_WORD_CLAIMS_R118_LOADED`
