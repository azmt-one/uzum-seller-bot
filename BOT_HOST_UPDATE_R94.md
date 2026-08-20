# BotHost update R94 — manager-history loss reconciliation

**Release:** `2026.08.20-r94-manager-history-losses`

R94 replaces the manager diagnostic's direct-`quantityMissing` limitation with
a complete historical movement reconciliation. Deploy the complete repository;
do not copy only `main.py`.

## Before deployment

1. Run `/backup_db` and download the backup.
2. Keep `/app/data/bot.db`, `ENCRYPTION_KEY`, Telegram token, Seller API keys
   and the encrypted manager session unchanged.
3. Deploy the exact R94 source and restart one BotHost instance.

Expected startup markers:

```text
LOSS_DIAGNOSTICS_R94_LOADED: ... manager_full_history=True manager_direct_missing_only=False
PREMIUM_RELEASE_LOADED version=2026.08.20-r94-manager-history-losses base=2026.08.20-r94-manager-history-losses
```

## Mandatory live check for shop 41000

Run:

```text
/loss_diag_manager 41000
```

The command uses only the verified manager session. It now reads:

- active and archived SKU cards and their physical counters;
- all accepted FBO supply invoices and per-invoice SKU quantities;
- seller returns/withdrawals;
- FBS/DBS orders, to exclude those sales from the FBO balance;
- Finance rows for current buyer cancellations/returns and compensation.

The result must contain an Excel workbook with populated `FBO ledger` and
`SKU audit` sheets. `Потерянные SKU` is populated only when the complete
movement balance finds positive, authoritative candidates.

Do not accept any of these as a successful result:

- `MANAGER_HISTORY_INCOMPLETE`;
- an empty `FBO ledger` with a message that the history source is unavailable;
- “0 losses” after a truncated page, HTTP error, invalid response or incomplete
  SKU mapping;
- a lower-bound row being presented as an exact or claim-eligible loss.

For every reported SKU verify the equation:

```text
max(quantityToStock, quantityAccepted)
- FBO sales
- current Uzum physical stock
- seller returns
- buyer returns/cancellations in transit
- compensation
= unresolved loss
```

The compensation estimate uses the available sale price less Uzum commission;
if either input is missing, the quantity remains visible but the amount must be
blank/unavailable.

## Local release gates

```bash
python -m compileall -q .
python qa/validate_config.py --schema config.schema.json --example .env.example
PYTHONPATH=qa/stubs:. python -m unittest discover -s qa -p "test_*.py" -v
PYTHONPATH=. python qa/architecture_guard.py
PYTHONPATH=. python qa/production_schema_smoke.py
PYTHONPATH=. python qa/load_smoke.py
PYTHONPATH=qa/stubs:. python qa/import_smoke.py
PYTHONPATH=qa/stubs:. python qa/startup_smoke.py
python qa/verify_release_manifest.py
```

## Rollback

Stop R94, restore the previous source/image and restart one instance. Preserve
the R94 database and logs for diagnosis. Restore the downloaded database only
if the previous release cannot open the additive schema.
