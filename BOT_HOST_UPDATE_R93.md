# BotHost update R93.2 — manager-only loss diagnostic

**Release:** `2026.08.20-r93.2-manager-loss-diagnostic`  
**Status:** code-ready and locally verified; not deployed by this audit.

R93 must be deployed as one complete release. Do not copy only `main.py` or
only the loss module: API validation, snapshots, outbox, reports and tests form
one contract.

## Before deployment

1. Run `/backup_db` and download the backup outside BotHost.
2. Record the currently deployed commit/image and keep it available for
   rollback.
3. Keep `/app/data/bot.db`, `ENCRYPTION_KEY`, Telegram token, Seller API keys
   and manager sessions unchanged. Do not paste credentials into logs or CI.
4. From the exact private release tree run:

```bash
python -m pip install --require-hashes -r requirements.lock
python -m compileall -q .
python qa/validate_config.py --schema config.schema.json --example .env.example
python qa/inspect_release_context.py
PYTHONPATH=qa/stubs:. python -m unittest discover -s qa -p "test_*.py"
PYTHONPATH=. python qa/architecture_guard.py
PYTHONPATH=. python qa/production_schema_smoke.py
PYTHONPATH=. python qa/load_smoke.py
PYTHONPATH=qa/stubs:. python qa/import_smoke.py
PYTHONPATH=qa/stubs:. python qa/startup_smoke.py
python qa/verify_release_manifest.py
```

5. Require green CI for Ruff, Bandit, Pyright, pip-audit, gitleaks, container
   build and Trivy. These analyzers were not installed in the local audit
   runtime and must not be silently skipped.
6. Set `SOURCE_REVISION` to the deployed private commit SHA and
   `RELEASE_ARTIFACT_SHA256` to the immutable artifact digest.

## Deploy

Deploy the complete tagged source and restart exactly one application instance.
Do not run an old and a new worker concurrently against copied databases.

Expected startup markers include:

```text
LOSS_RECONCILIATION_R93_LOADED: public_policy=confirmed_exact_rows_only lower_bounds_diagnostic_only=True
PREMIUM_RELEASE_LOADED version=2026.08.20-r93.2-manager-loss-diagnostic base=2026.08.20-r93.2-manager-loss-diagnostic
```

Then verify `/health` reports a ready database, no failed/stale worker and no
unexpected dead-letter growth.

## Mandatory live reconciliation for shop 41000

Use the same Telegram user and the same connection scope for every comparison.
Do not compare an API-only user with a manager-enabled user.

### Losses and defects

1. If the saved Seller API token is expired but this shop has a verified full
   manager connection, first run the manager-only read:

```text
/loss_diag_manager 41000 TELEGRAM_ID
```

   This command must not call Seller OpenAPI, run the historical formula,
   update a client snapshot or send a client notification. A missing or
   incomplete `quantityMissing` field must produce unavailable/partial status,
   never a zero all-clear.

2. After the personal Seller API token is valid, run the full reconciliation:

```text
/loss_diag 41000 TELEGRAM_ID
```

3. Save the diagnostic workbook and the logged loss/damage snapshot IDs.
4. From `TELEGRAM_ID`, generate the ordinary loss report and claim Excel/PDF.
5. Compare exact sets, not just totals:

```text
(shop_id, sku_id/barcode, quantity, source, source_status)
```

6. If a new confirmed loss appears, wait for the worker alert and verify:

```text
source rows = alert rows = Telegram report rows = Excel rows = PDF rows
sum(source quantity) = every displayed total
```

7. A lower-bound diagnostic row with `confirmed_loss=False` or
   `claim_eligible=False` must never appear in the client alert/report/files.
8. If the source is incomplete, every client surface must say that data is
   temporarily unavailable; `0` or “потерь нет” is a deployment failure.

### Sales and finance

Choose one closed UZT period with known orders. For the same shop and period,
compare order-item identities and amounts in:

- instant/hourly notifications;
- “Продажи сегодня” or the chosen period report;
- daily finance Telegram output;
- Excel;
- PDF.

Acceptance invariant:

```text
sum(confirmed Finance order-item revenue)
  = hourly total
  = Telegram total
  = Excel total
  = PDF total
```

Repeat for quantity. Commission, logistics, payout and profit may be shown only
when their respective completeness flags are true. Missing fields must be
displayed as unavailable, never as zero.

### Stock and FBO

1. Compare several SKU rows against the same live Seller OpenAPI response:
   FBO physical, FBS/DBS sellable, unavailable and total are separate fields.
2. Force no mutation. Observe one FBO invoice through pending acceptance and
   final acceptance. `sent - accepted` while pending must not create a loss.
3. Verify incomplete pagination/429/invalid response leaves the previous
   snapshot unchanged and does not send a zero/empty alert.

## Release acceptance

Accept R93 only if all are true:

- `PREMIUM_RELEASE_VERSION`, runtime log and `RELEASE_MANIFEST.json` match;
- `/health` is ready;
- no duplicate loss/stock/FBO delivery appears during a two-worker contention
  test against the same database;
- loss and sales row sets reconcile across every surface;
- unavailable API data never appears as 0;
- CI security/type/container gates are green.

Stop the rollout if any snapshot ID, shop scope, SKU row or total differs.
Do not copy one module's number into another to make the comparison pass.

## Rollback

1. Stop R93 workers before starting the old release.
2. Preserve the R93 database and logs for diagnosis; do not manually delete
   outbox or watcher rows.
3. Restore the pre-deploy source/image. Restore the downloaded database backup
   only if the old release cannot open the additive R93 schema.
4. Confirm the previous release marker and `/health`.
5. Keep client loss/sales alerts paused until the root cause is understood if
   rollback was triggered by a data mismatch.

## Known delivery limit

The durable outbox prevents concurrent duplicate sends. Telegram does not
offer an idempotency key, so a process death after Telegram accepts a message
but before SQLite records `sent` can still cause one repeat after lease expiry.
This is an explicit residual risk, not proof of a data mismatch.
