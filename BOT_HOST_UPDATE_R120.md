# BotHost update: R120 reliability hardening

Release: `2026.08.24-r120-reliability-hardening`

## What changed

- Missing FBO quantities and purchase prices are no longer rendered as zero or used to calculate false discrepancies.
- Review scans now load every page and fail closed if pagination is incomplete or stalled.
- Stale FBO checks and subscription reminder claims recover after a process restart.
- One outbox delivery failure no longer blocks unrelated claimed notifications.
- Scheduled reports, trial notices, review alerts, subscription digests, and broadcast completion notices use durable idempotent outbox keys across multiple bot processes.
- Review notifications and automatic replies can be enabled independently, and failures are isolated per shop.
- Process caches are bounded and all release gates are synchronized with `run_bot.py`.

## BotHost

1. Pull the current `main` branch.
2. Restart the service.
3. Confirm the startup marker:
   `RELIABILITY_R120_LOADED`
4. Check that all background workers reach `healthy` without repeated restarts.
