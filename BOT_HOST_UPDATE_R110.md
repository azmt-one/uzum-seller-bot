# BotHost update R110 — official LEFT_OUT loss registry

**Release:** `2026.08.22-r110-official-left-out-losses`

R110 replaces the unfinished R109 finance candidate probe as the production
loss source. It reads one newest completed Uzum `LEFT_OUT_REPORT` XLSX through
the verified manager session and projects only directly confirmed positive
rows into the shared loss snapshot. Deploy the complete repository; do not copy
only `main.py`.

## Before deployment

1. Run `/backup_db` and download the backup.
2. Keep `/app/data/bot.db`, `ENCRYPTION_KEY`, Telegram token, Seller API keys
   and the encrypted manager session unchanged.
3. Deploy the exact R110 source and restart one BotHost instance.

Expected startup markers:

```text
LOSS_RECONCILIATION_R110_LOADED: official_left_out_positive=True ... empty_report_zero_authoritative=False
LOSS_DIAGNOSTICS_R110_LOADED: ... official_left_out_positive=True official_left_out_zero=False
PREMIUM_RELEASE_LOADED version=2026.08.22-r110-official-left-out-losses base=2026.08.22-r110-official-left-out-losses
```

## Mandatory live check for shop 41000

Run:

```text
/loss_diag_manager 41000
```

Accept a positive result only when the diagnostic shows:

- source `official_left_out_report`;
- `LEFT_OUT_REPORT` rows and units greater than zero;
- XLSX parse complete and report scope complete;
- no `LEFT_OUT_REPORT_INCOMPLETE` marker;
- the attached `Потерянные SKU` sheet contains the same SKU quantities as the
  message;
- no client message was sent by the administrator diagnostic itself.

Then open the client's **Потерянные товары** report. Its total and SKU rows must
match the same official snapshot. A subsequent loss alert, Excel and PDF must
carry that same quantity and snapshot ID.

Do not accept any of these as success:

- an empty/absent/expired report presented as zero losses;
- `left_out_parse_incomplete`, `left_out_scope_incomplete`, a formula quantity,
  ambiguous quantity columns, a missing strong SKU identity or bounded dates;
- R109 finance cancellation candidates presented as confirmed losses;
- Market Plus rows presented as production evidence;
- a calculated FBO movement gap presented as exact or claim-eligible.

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

Stop R110, restore the previous source/image and restart one instance. Preserve
the R110 database and logs for diagnosis. No destructive database migration is
introduced by this release.
