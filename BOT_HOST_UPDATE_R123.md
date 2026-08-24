# BotHost update: R123 preview-safe Excel totals hotfix

Release: `2026.08.25-r123-static-excel-totals-hotfix`

## Root cause

The possible FBO loss workbook stored its final quantity and estimated amount
as Excel `SUM(...)` formulas. Files created by openpyxl do not contain a
calculated result for those formulas. Telegram and iOS Quick Look do not run an
Excel calculation engine, so their previews displayed `0` even though every
detail row contained the correct quantity.

## Fix

- possible-loss totals are calculated by the bot and saved as numeric values;
- the same preview-safe behavior is applied to legacy loss/damage registers;
- `data_only=True` regression checks prove that viewers without formula
  recalculation receive the real total;
- row-level loss calculations and candidate selection are unchanged.

## BotHost

1. Pull the current `main` branch and restart the service.
2. Confirm the startup marker:
   `EXCEL_TOTALS_R123_LOADED: static_client_totals=True preview_safe=True`
3. Generate the possible FBO loss Excel again. The old downloaded file is not
   rewritten; only newly generated reports contain the corrected total.
