# Seller.pro.uz R111

Production Telegram assistant for Uzum sellers: sales and profit, FBO/FBS
stock, review replies, reports, notifications, subscriptions and operational
control for multiple shops.

## R111 accepted-FBO loss truth

R111 separates two different facts that must never be presented as one number:

- **officially confirmed loss** comes only from a positive row in an Uzum
  `LEFT_OUT_REPORT` with explicit loss semantics, a strong SKU/barcode/article
  identity and a positive whole quantity;
- **calculated FBO movement gap** starts only from the invoice line actually
  accepted by Uzum (`quantityAccepted`), then subtracts the conservative FBO
  outbound upper bound, current physical FBO stock, seller returns, current
  buyer reverse movements and confirmed compensation.

The declared `quantityToStock` remains visible for diagnostics but is never
treated as warehouse custody. A missing or conflicting `quantityAccepted`
fails closed instead of fabricating either a loss or a zero. The movement gap
is preserved in the administrator diagnostic even when an official report is
available, but only the direct official layer may become a confirmed client
loss.

Uzum exports that incorrectly declare worksheet dimension `A1:A1` are read
after a bounded dimension repair. The semantic contract remains strict: a
stock or sales export with a generic `Количество` column is not reclassified as
a loss register. The Noorza stock and sales reports therefore remain useful
movement inputs, not proof of exact loss by themselves.

R111 remains fail closed:

- every marketplace result is classified as confirmed data, confirmed empty,
  incomplete, unavailable or stale; an API failure is never converted to a
  successful zero;
- paginated product, Finance, FBO and return reads must prove that all
  pages were loaded before their rows may update a snapshot or a report;
- loss alerts and loss reports use the same scoped `TruthSnapshot`; an
  invoice-only lower bound remains an administrator diagnostic and is not
  presented as a confirmed client loss;
- sales notifications, hourly digests, Telegram reports, Excel and PDF use the
  same normalized Finance rows and preserve unknown quantity, commission,
  logistics, payout and purchase cost as unavailable;
- loss, stock and FBO events enter a durable, leased outbox before a comparison
  baseline advances, preventing concurrent worker processes from sending the
  same event;
- multi-shop financial totals are hidden when any included shop is incomplete;
  confirmed revenue may still be shown independently;
- fresh-source reconciliation tests prove `2 + 3 = 5` loss units across the
  alert, report, Excel and PDF, and `100000 + 200000 + 300000 = 600000` sales
  across the hourly/Telegram/Excel/PDF surfaces.

The implementation and local QA are complete. Production trust still requires
the post-deploy live verification for shop 41000 in `BOT_HOST_UPDATE_R111.md`.

## Client experience

The permanent menu has four clear destinations:

- **💰 Продажи** — daily and period sales, orders, profit and analytics;
- **📦 Склад** — stock, supply forecast, losses, defects, claims and labels;
- **📊 Отчёты** — daily, PDF, Excel, yesterday and scheduled reports;
- **☰ Ещё** — reviews, urgent checks, supplies and slot search, finance,
  subscription, help and settings.

API-only connections see reviews as a locked entry inside **☰ Ещё**. Full
manager connections open the review queue there. The administrator button is
also nested inside **☰ Ещё** and is never shown to regular clients.

Core client flows work through buttons. Slash commands remain supported only
as compatibility shortcuts and for operational administration.

## r44 reliable lost-goods source (historical)

- a deprecated `quantityMissing = 0` value no longer proves that a shop has no
  lost goods and is never cached as an authoritative zero;
- when Seller OpenAPI has no positive loss counters, the bot checks the same
  read-only product endpoint used by the authenticated seller cabinet;
- active and archived cabinet products are scanned and merged by SKU without
  double counting;
- if neither source provides a positive counter, the bot preserves the last
  confirmed snapshot and clearly reports that current loss data is unavailable.

## r43 automatic access and local contextual review replies

- a full `API + manager` connection is approved automatically only after the
  personal Seller API key and the isolated service-manager session both see
  the same Shop ID;
- opted-in shops can publish review replies without per-review confirmation;
- each reply is generated from the review meaning, rating and product, in the
  buyer's Russian or Uzbek language;
- review text is processed locally and is never sent to an external AI
  service;
- recent replies are compared for near-duplicates instead of checking only an
  exact text match;
- unsafe promises, contact details and non-contextual output are rejected;
- one durable shop-wide claim prevents duplicate replies when the same shop is
  connected to more than one Telegram account;
- the first scan is always a baseline, so existing reviews are not mass-answered.

## r43 new-loss alerts and reliable loss reports

- the first complete loss scan is a quiet baseline; later increases generate
  one RU/UZ notification with the shop, SKU, delta and cumulative quantity;
- loss counters remain durable when Uzum temporarily omits a quantity field,
  preventing false resets and duplicate alerts;
- manual reports scan active, archived and defected product filters up to the
  configured page limit instead of stopping after roughly 1,300 cards;
- an absent deprecated `quantityMissing` field is reported as unavailable data,
  never as proof that the seller has no losses;
- the Excel register is generated only from counters actually returned by Uzum.

## r41 FBS order wording

- the FBS order button remains available and is explicitly named
  **🛒 Заказы FBS** / **🛒 FBS buyurtmalar**;
- an empty queue now says that there are no new FBS orders to assemble and
  never exposes the internal `CREATED` API code;
- returned order statuses are localized into client-facing RU/UZ wording;
- legacy **🛒 Заказы** / **🛒 Buyurtmalar** buttons remain handled for
  already-open Telegram keyboards.

## r40 active products under moderation

- an active, unblocked and non-archived SKU remains sellable while an edit to
  its product card is under moderation;
- moderation status no longer overrides the explicit live product/SKU state;
- blocked, permanently banned and archived products remain unavailable;
- the corrected rule is shared by stock screens, PDF/Excel reports, forecasts,
  inventory value and low-stock notifications.

## r39 stock availability

- current stock keeps three different values: physically stored, available to
  sell and unavailable to sell;
- blocked, archived, inactive and unconfirmed SKUs never count as sellable
  stock, inventory value or replenishment candidates;
- the stock screen, PDF, Excel, management report, forecasts, action center and
  low-stock alerts use the same conservative availability rules;
- a card becoming blocked triggers a stock-change notification even when its
  physical quantity has not changed;
- partial API failures are shown as “not checked” instead of zero, “nothing
  found” or “everything is fine”.

## r38 review content and language

- review notifications preserve separate advantages, disadvantages and comments;
- a complaint stored only under disadvantages no longer appears as an em dash;
- cabinet review requests now send the selected RU/UZ language per request, so
  product names match each Telegram user's interface language;
- seller replies are excluded from buyer-comment extraction.

## r37 FBS order watcher

- the background FBS order request now uses the documented safe page size of 50;
- pagination stops against the same limit, preventing repeated
  `illegal-argument-001` responses for every connected shop;
- a release regression test prevents the watcher from returning to size 100.

## r36 menu categories

- the connected RU and UZ home screens use the same four stable categories;
- reviews no longer occupy a permanent home-screen button;
- orders are reachable from the sales section;
- reports have their own home-screen category and are no longer duplicated
  inside **☰ Ещё**;
- all legacy button labels remain handled so already-open Telegram keyboards
  continue to work.

## r35 report reliability

- Cyrillic and Uzbek PDF fonts are bundled with the application, so reports
  no longer depend on fonts installed by the hosting platform;
- every generated PDF and Excel workbook is validated before Telegram
  receives it;
- the 30-day profit screen is a short chat summary plus a detailed PDF with
  the calculation bridge and all products;
- an unavailable optional loss section no longer aborts the full Excel
  report;
- duplicate text-button routes are rejected by the release tests.

## r34 safety and reliability

- every generated report uses a private request-scoped directory and is
  deleted after delivery;
- FBS cursors and notification outbox survive restarts; the first r34 run
  recovers only fresh orders inside a bounded lookback window;
- background workers are supervised, restarted with backoff and exposed in
  `/health`;
- Uzum requests share connection pools and a fair per-token priority
  scheduler with `Retry-After` handling;
- roles are separated into owner, security, billing, operations and support;
- critical payment actions require a second one-time confirmation; automatic
  manager connections and automatic review publications are written to an
  audit log;
- API tokens support a `NEW,OLD` rotation key ring and are never included in
  web payloads;
- Excel exports neutralize formula injection;
- broadcasts have separate RU and UZ bodies, a recipient preview, persistent
  progress, retry state and explicit confirmation;
- live FBO booking is disabled unless two independent safety switches are
  deliberately set.
- replacement of an existing FBO slot has a separate r42 acknowledgement,
  preserves the reserve until success and stops after one confirmed move.

The container uses an immutable base-image digest, a non-root user, an
allowlisted build context, a read-only root filesystem and hash-locked Python
dependencies.

## Install

For BotHost or an existing installation, follow
`BOT_HOST_UPDATE_R130.md`. Keep the existing database at `/app/data/bot.db`,
`ENCRYPTION_KEY`, Telegram token and seller connections unchanged.

For a clean local validation:

```bash
python -m pip install --require-hashes -r requirements.lock
python -m pip install pytest==9.1.1
python qa/validate_config.py --schema config.schema.json --example .env.example
python -m compileall -q .
PYTHONPATH=qa/stubs:qa:. python -m pytest qa -q
PYTHONPATH=. python qa/architecture_guard.py
PYTHONPATH=. python qa/production_schema_smoke.py
PYTHONPATH=. python qa/load_smoke.py
PYTHONPATH=qa/stubs:. python qa/import_smoke.py
PYTHONPATH=qa/stubs:. python qa/startup_smoke.py
python qa/packaged_import_smoke.py
python qa/verify_release_manifest.py
```

Start locally:

```bash
cp .env.example .env
# Fill the required secrets and owner ID.
python main.py
```

Container start:

```bash
docker compose up --build -d
```

Configuration is fully indexed in `config.schema.json` and explained in
`CONFIGURATION.md`. Never commit `.env`, databases, logs, receipts, backups or
seller credentials.

`RELEASE_MANIFEST.json` identifies the exact source tree and migrations.
Deploy from one private, tagged repository and set `SOURCE_REVISION` plus
`RELEASE_ARTIFACT_SHA256` in production so the database release record remains
traceable.
