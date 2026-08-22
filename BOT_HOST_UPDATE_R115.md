# BotHost update: R115 Seller Pro loss design

Release: `2026.08.22-r115-sellerpro-loss-design`

## What changed

- The FBO report now uses a distinct Seller Pro dark-blue and orange design.
- The client-facing column is named `Возможные потери`.
- The top disclaimer was replaced by a compact report title and calculation line.
- Telegram text is shorter and links the result to the exact balance formula.
- Calculation fields, candidate selection, claim eligibility, and automatic notification safeguards are unchanged.

## Deploy

1. Pull the merged `main` branch in BotHost.
2. Restart the bot process.
3. Confirm the startup log contains:

   `SELLERPRO_LOSS_DESIGN_R115_LOADED`

4. Request the possible-loss report for a test shop and confirm the workbook title is:

   `SELLER PRO  ·  ВОЗМОЖНЫЕ ПОТЕРИ FBO`
