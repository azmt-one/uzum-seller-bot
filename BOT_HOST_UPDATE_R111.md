# BotHost update R111 — accepted FBO loss truth

**Release:** `2026.08.22-r111-accepted-fbo-loss-truth`

R111 separates direct Uzum loss evidence from a calculated FBO movement gap.
The movement ledger starts only from `quantityAccepted`; the seller-declared
`quantityToStock` is diagnostic and cannot become warehouse custody. A positive
official `LEFT_OUT_REPORT` may confirm a client loss, while an incomplete
movement ledger, an absent report or an empty report never proves zero.

Deploy the complete repository. Do not copy only `main.py`.

## Before deployment

1. Run `/backup_db` and download the backup.
2. Keep `/app/data/bot.db`, `ENCRYPTION_KEY`, Telegram token, Seller API keys
   and the encrypted manager session unchanged.
3. Deploy the exact R111 source and restart one BotHost instance.

Expected startup markers:

```text
LOSS_RECONCILIATION_R111_LOADED: ... quantity_accepted_custody=True movement_and_official_layers=True ...
LOSS_DIAGNOSTICS_R111_LOADED: ... quantity_accepted_custody=True truth_layers=True ...
PREMIUM_RELEASE_LOADED version=2026.08.22-r111-accepted-fbo-loss-truth base=2026.08.22-r111-accepted-fbo-loss-truth
```

The existing `PDF_FONT_READY` marker and all supervised workers must also reach
`healthy`. A red GitHub Actions run that says the job was not started because
of billing/spending limits is an account restriction, not a test result; the
release must still pass the local gates below.

## Mandatory live check for shop 41000

Run:

```text
/loss_diag_manager 41000
```

The diagnostic must contain the R111 two-level block:

- **Officially confirmed by Uzum** — rows from a valid positive
  `LEFT_OUT_REPORT` only;
- **Calculated FBO gap** — a separate diagnostic based on accepted invoice
  quantities;
- invoice lines without usable or consistent `quantityAccepted` are counted
  explicitly;
- the client result layer is `official_confirmed`, `movement_gap` or
  `incomplete`.

Accept a client loss only when the result layer is `official_confirmed`, the
source is `official_left_out_report`, XLSX parsing and scope are complete, and
the same SKU quantities appear in Telegram, Excel and PDF. The administrator
diagnostic itself must not send a client notification.

If no valid official report exists, a positive movement gap remains an
administrator diagnostic. It must not be labelled exact or claim-eligible.
An incomplete result must not be shown as “0 losses”.

## What is needed for a complete movement ledger

For every SKU the bot needs:

1. accepted FBO supply invoice lines with `quantityAccepted`;
2. outbound sales or another conservative FBO outbound upper bound;
3. current physical FBO stock;
4. seller returns and current buyer reverse movements;
5. confirmed compensation/write-off data when applicable.

The Noorza sales and stock reports cover only part of this equation. They do
not provide the accepted FBO custody baseline, so they cannot independently
prove an exact loss. A suitable FBO acceptance/supply invoice or a direct
official loss register is required.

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
python qa/inspect_release_context.py
python qa/verify_release_manifest.py
```

## Rollback

Stop R111, restore the previous source/image and restart one instance. Preserve
the R111 database and logs for diagnosis. R111 introduces no destructive
database migration.
