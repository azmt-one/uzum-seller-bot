# Seller.pro.uz r34 rollback

1. Stop the r34 process.
2. Preserve a copy of the current `/app/data/bot.db` before changing anything.
3. Reinstall the known-good r33 code and keep the current database. r33 ignores
   r34 additive tables and columns.
4. Start r33 and verify the shop connection, subscription and reports.

Only if `PRAGMA integrity_check` fails or migration startup was interrupted,
stop the bot and restore the backup created immediately before the r34
installation. Restoring an older database discards all payments, reviews,
notifications and settings created after that backup.

Do not roll back or rotate `ENCRYPTION_KEY` independently of the database.
Live booking must remain disabled throughout rollback.

