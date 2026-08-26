# Seller.pro.uz r34 configuration

`config.schema.json` is the machine-readable source of truth for every
environment variable referenced by r34. `.env.example` contains every
canonical setting with safe defaults and blank secret values.

## Required production values

| Variable | Purpose | Update rule |
|---|---|---|
| `TELEGRAM_BOT_TOKEN` | BotFather token | Keep the current value; rotate only after a suspected leak |
| `DB_PATH` | Persistent SQLite file | Keep `/app/data/bot.db` on BotHost |
| `ENCRYPTION_KEY` | Encrypts seller API tokens | Never replace during an ordinary update |
| `OWNER_IDS` | Comma-separated owner Telegram IDs | Use the smallest possible owner set |

`ENCRYPTION_KEYS=NEW,OLD` is used only for a planned rotation. Start with both
keys, run `/rotate_encryption confirm`, verify every integration, then remove
the old key. A database backup is mandatory before rotation.

For cryptographic separation, r34 also accepts
`SELLER_ENCRYPTION_KEYS`, `MANAGER_ENCRYPTION_KEYS` and
`PROFILE_ENCRYPTION_KEYS`. Each falls back to `ENCRYPTION_KEYS`, so an ordinary
upgrade remains fully compatible. To split one scope, set it to
`NEW_SCOPE_KEY,OLD_SHARED_KEY`, run the rotation, verify that scope, and only
then remove the shared fallback from that scope.

## Staff roles

| Variable | Access |
|---|---|
| `OWNER_IDS` | All actions, including roles and key rotation |
| `SECURITY_IDS` | Users, blocking, roles, audit and health |
| `BILLING_IDS` | Payments, subscription decisions and renewals |
| `OPERATIONS_IDS` | Connections, broadcasts, integrations, health and metrics |
| `SUPPORT_IDS` | Read-only users, connections, payments and health |

Do not put one person into several groups unless their duties genuinely
require it. Every role change and critical decision is audited.

## Uzum request limits

- `UZUM_API_MIN_INTERVAL_SECONDS=1.0` applies per API-token fingerprint.
- `UZUM_API_MAX_CONCURRENT=8` caps total concurrent Seller API calls.
- `UZUM_API_429_RETRIES=3` and the delay settings honor `Retry-After`.
- `FBS_INITIAL_LOOKBACK_MINUTES=60` recovers fresh orders when the durable
  watcher state is initialized without announcing older orders.

Increase these values only after reviewing `/health`, `/product_metrics` and
Uzum 429 rates. Background work has lower priority than an explicit client
request.

Manager-cabinet traffic uses separate limits:

- `CABINET_API_MIN_INTERVAL_SECONDS=0.35` spaces requests that share the
  service-manager session;
- `CABINET_API_429_BASE_DELAY_SECONDS=10` and
  `CABINET_API_429_MAX_DELAY_SECONDS=60` apply a shared cooldown after 429;
- `CABINET_READ_CONCURRENCY=12` allows independent review and slot reads;
- `CABINET_WRITE_CONCURRENCY=1` serializes mutations such as review replies;
- the refresh-token lock covers only token rotation, not ordinary requests;
- every request is recorded without tokens in `cabinet_api_audit` and scoped
  to the exact shop.

## Historical FBO loss reconciliation

The loss register reconciles every uniquely matched SKU as:

```text
accepted by FBO invoices
- FBO sales
- current/archived/photo-studio stock
- current and withdrawn returns/defects
- recent buyer returns in transit
- already recorded compensation
= calculated loss
```

It fails closed: a truncated page set, failed invoice/return detail, incomplete
catalogue, invalid quantity or an unmatched outbound SKU prevents calculated
rows from entering claim documents. The current-stock-only balance remains a
separate investigation report.

Keep `LOSS_HISTORY_DETAIL_CONCURRENCY=4` below the global Uzum request limit.
Manager-session history reads retry transient failures up to
`LOSS_HISTORY_CABINET_RETRIES=3` times.
FBS and DBS orders are loaded with the official singular `status` filter and
the documented 50-row page limit; finance orders use bounded ungrouped pages.
Safe source diagnostics identify `invoices`, `returns`, `fbs:<scheme>:<status>`
or `finance` without logging response bodies or credentials.
The expensive immutable movement snapshot is cached for six hours with
`LOSS_HISTORY_CACHE_TTL_SECONDS=21600`; fresh product counters are reconciled
against that snapshot on every background scan. `LOSS_BUYER_RETURN_GRACE_DAYS`
defaults to 25 days. Page limits and page sizes are listed in `.env.example`;
raise a limit only after logs show the corresponding `history_page_limit`.

## Full manager access

`FBO_SERVICE_PHONE`, `FBO_CABINET_ACCESS_TOKEN` and
`FBO_CABINET_REFRESH_TOKEN` belong only in the protected deployment
environment. A client never sends a password, SMS code or session token.
The two bootstrap token variables are cleared from the running process after
their encrypted database copy is verified. Remove the plaintext variables from
the BotHost service itself after the first successful start.

Live booking remains off with:

```text
FBO_BOOKING_LIVE_ENABLED=0
FBO_BOOKING_LIVE_ACK=
```

Enabling it requires both `FBO_BOOKING_LIVE_ENABLED=1` and the exact,
deliberate acknowledgement:

```text
FBO_BOOKING_LIVE_ACK=R34-I-ACCEPT-LIVE-BOOKING-RISK
```

Do this only in a separately approved pilot. Review lookup and slot search do
not require live booking.

## Automatic review replies

Automatic publication is disabled by default. Configure the server:

```text
REVIEW_AUTO_REPLY_ENABLED=1
REVIEW_AUTO_REPLY_MAX_PER_CYCLE=10
```

Each paid seller then enables **🤖 Включить автоответы** separately for each
fully connected `API + manager` shop. Enabling the option records the current
review list as a baseline; existing reviews are never mass-answered. All new
ratings from 1 to 5 are covered, including reviews without text and high-rated
reviews that still contain a complaint.

Review text stays inside Seller.pro.uz. A local Russian/Uzbek rules engine
selects a reply by rating, language and topic; no external AI service or API
key is used. The result is rejected if it contains contact details,
unsupported promises or wording too similar to recent replies. A shop-wide
durable claim prevents two Telegram accounts from replying to the same
physical review. Disabling `REVIEW_AUTO_REPLY_ENABLED` stops all automatic
publications without changing per-shop preferences. A seller can instead use
**✍️ Отключить и отвечать самому** for one shop; manual reply tools remain
available and already published answers are not removed.

Replacing an existing FBO reservation with an earlier slot has an independent
r42 guard. It remains off unless live booking is already enabled and both
values are set deliberately:

```text
FBO_RESCHEDULE_ENABLED=1
FBO_RESCHEDULE_ACK=R42-I-ACCEPT-ONE-TIMESLOT-CHANGE
```

The urgent request cadence is configured separately:

```text
FBO_SLOT_CHECK_INTERVAL_SECONDS=30
FBO_SLOT_URGENT_INTERVAL_SECONDS=12
```

The urgent value is clamped to 10–30 seconds. A reschedule request preserves
the current reservation until Uzum accepts a replacement, stops after one
confirmed change, and never repeats an ambiguous write.

## Database and files

- `SQLITE_BUSY_TIMEOUT_MS=10000` is applied to every connection.
- `SQLITE_WAL=1` is recommended for BotHost.
- mount `/app/data` as the only writable persistent path;
- keep the container root filesystem read-only and `/tmp` as temporary
  `tmpfs`;
- reports and backups are created in private request directories with mode
  `0700`; files use mode `0600` and are removed after delivery.

## Health and release identity

- `HEALTH_WORKER_MAX_AGE_SECONDS=300` is the maximum heartbeat age;
- `HEALTH_REQUIRED_WORKERS` may narrow the required set only for an
  intentionally disabled deployment profile;
- `SOURCE_REVISION` must match `RELEASE_MANIFEST.json`;
- `RELEASE_ARTIFACT_SHA256` must match the delivered archive `.sha256`.

Docker health verifies SQLite integrity, migrations `3401`–`3405` and every
required worker heartbeat. `/health` additionally shows outbox/dead-letter,
Uzum queue depth, error rate and p95 timings. `/product_metrics` shows the
onboarding funnel, first value, trial-to-paid, retention, feature use,
notification outcomes and non-renewal reasons.

## Compatibility aliases

Legacy aliases listed in `config.schema.json` remain readable for old
deployments, but only canonical variables should be set in a new service.
Never set a canonical variable and its alias to different values. In
particular use `TELEGRAM_BOT_TOKEN`, `DB_PATH`, `OWNER_IDS` and
`FBO_SERVICE_PHONE`.

Old `ADMIN_IDS` and `MANAGER_IDS` remain compatibility aliases for the limited
`operations` role; they no longer grant billing, security or owner
permissions.

Validate configuration files without contacting Telegram or Uzum:

```bash
python qa/validate_config.py \
  --schema config.schema.json \
  --example .env.example
```
