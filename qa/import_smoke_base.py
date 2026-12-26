from __future__ import annotations

import asyncio
import builtins
import dis
import os
import sqlite3
import sys
import tempfile
from datetime import timedelta
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
STUBS = Path(__file__).resolve().parent / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

temporary = tempfile.TemporaryDirectory()
database_path = Path(temporary.name) / "smoke.db"
os.environ["TELEGRAM_BOT_TOKEN"] = "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
os.environ["ENCRYPTION_KEY"] = (
    "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA="
)
os.environ["DB_PATH"] = str(database_path)
os.environ["NEW_ORDER_NOTIFICATIONS"] = "0"
os.environ["SALE_NOTIFICATIONS"] = "0"
os.environ["FBO_CABINET_ACCESS_TOKEN"] = "qa-access-secret"
os.environ["FBO_CABINET_REFRESH_TOKEN"] = "qa-refresh-secret"
os.environ.pop("LOSS_DEFECT_CHECK_INTERVAL_SECONDS", None)

with sqlite3.connect(database_path) as legacy_connection:
    legacy_connection.execute(
        """
        CREATE TABLE fbo_acceptance_watch (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            invoice_key TEXT NOT NULL,
            invoice_id TEXT,
            invoice_number TEXT,
            status TEXT,
            planned_qty REAL NOT NULL DEFAULT 0,
            accepted_qty REAL NOT NULL DEFAULT 0,
            terminal INTEGER NOT NULL DEFAULT 0,
            first_seen TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            notified_at TEXT,
            PRIMARY KEY (telegram_id, shop_id, invoice_key)
        )
        """
    )
    legacy_connection.execute(
        """
        INSERT INTO fbo_acceptance_watch (
            telegram_id, shop_id, invoice_key, invoice_id, invoice_number,
            status, planned_qty, accepted_qty, terminal, first_seen,
            updated_at, notified_at
        ) VALUES (41999, 8999, 'id:legacy', 'legacy', 'LEGACY',
                  'ACCEPTED', 10, 10, 1, '2026-07-25T00:00:00+00:00',
                  '2026-07-25T00:00:00+00:00',
                  '2026-07-25T00:00:00+00:00')
        """
    )
    legacy_connection.execute(
        """
        CREATE TABLE fbo_slot_requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            invoice_id INTEGER NOT NULL,
            invoice_number TEXT NOT NULL,
            stock_id INTEGER NOT NULL,
            pool_source TEXT NOT NULL,
            date_from TEXT NOT NULL,
            date_to TEXT NOT NULL,
            time_from TEXT NOT NULL,
            time_to TEXT NOT NULL,
            mode TEXT NOT NULL,
            status TEXT NOT NULL,
            selected_slot_json TEXT,
            attempts INTEGER NOT NULL DEFAULT 0,
            consecutive_errors INTEGER NOT NULL DEFAULT 0,
            next_check_at TEXT,
            found_notified_at TEXT,
            booked_at TEXT,
            cancelled_at TEXT,
            last_error TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    legacy_connection.execute(
        """
        INSERT INTO fbo_slot_requests (
            telegram_id, shop_id, invoice_id, invoice_number,
            stock_id, pool_source, date_from, date_to,
            time_from, time_to, mode, status, created_at, updated_at
        ) VALUES (
            41999, 8999, 776, 'LEGACY-BOOKING',
            55, 'FBO', '2026-07-30', '2026-08-01',
            '08:00', '17:00', 'auto', 'booking',
            '2026-07-30T00:00:00+00:00',
            '2026-07-30T00:00:00+00:00'
        )
        """
    )
    legacy_connection.commit()

import main  # noqa: E402


assert (
    main.PREMIUM_RELEASE_VERSION
    == "2026.12.26-r143-verified"
)
assert main.FBS_ORDER_WATCH_PAGE_SIZE == 50
assert main.LOSS_DEFECT_CHECK_INTERVAL_SECONDS == 1800
assert callable(main._review_text_for_display)
assert not hasattr(main, "STAFF_UZUM_TOKEN")

# Import-only smoke tests do not enter ``main()``. Verify every direct global
# loaded by the startup coroutine is actually bound so an extracted helper
# cannot pass unit tests and then crash the production process with NameError.
startup_unresolved_globals = sorted(
    {
        instruction.argval
        for instruction in dis.get_instructions(main.main)
        if instruction.opname == "LOAD_GLOBAL"
        and instruction.argval not in main.main.__globals__
        and not hasattr(builtins, str(instruction.argval))
    }
)
assert startup_unresolved_globals == []
pdf_regular_font, pdf_bold_font = main._fbo_pdf_font_paths()
assert pdf_regular_font.is_file()
assert pdf_bold_font.is_file()


def _keyboard_labels(markup: object) -> list[str]:
    return [
        str(button.text)
        for row in getattr(markup, "keyboard", [])
        for button in row
    ]


_menu_dependencies = {
    "get_user_language": main.get_user_language,
    "is_admin": main.is_admin,
    "_user_has_uzum_connection": main._user_has_uzum_connection,
    "subscription_access_level": main.subscription_access_level,
    "default_connection_mode": main.default_connection_mode,
}
try:
    main.get_user_language = lambda _telegram_id: "ru"
    main.is_admin = lambda _telegram_id: False
    main._user_has_uzum_connection = lambda _telegram_id: True
    main.subscription_access_level = lambda _telegram_id: "paid"
    main.default_connection_mode = (
        lambda _telegram_id: main.CONNECTION_MODE_MANAGER
    )
    assert _keyboard_labels(main.main_menu_for_user(99001)) == [
        "💰 Продажи",
        "📦 Склад",
        "📊 Отчёты",
        "☰ Ещё",
    ]
    manager_more = _keyboard_labels(main.more_menu_for_user(99001))
    assert "⭐ Отзывы" in manager_more
    assert "📊 Отчёты" not in manager_more
    assert "👑 Админ" not in manager_more

    main.is_admin = lambda _telegram_id: True
    assert "👑 Админ" in _keyboard_labels(main.more_menu_for_user(99001))
    main.is_admin = lambda _telegram_id: False

    main.default_connection_mode = lambda _telegram_id: main.CONNECTION_MODE_API
    api_more = _keyboard_labels(main.more_menu_for_user(99001))
    assert "🔒 Отзывы" in api_more
    assert "⭐ Отзывы" not in api_more

    main.get_user_language = lambda _telegram_id: "uz"
    assert _keyboard_labels(main.main_menu_for_user(99001)) == [
        "💰 Savdo",
        "📦 Ombor",
        "📊 Hisobotlar",
        "☰ Yana",
    ]
finally:
    for _name, _value in _menu_dependencies.items():
        setattr(main, _name, _value)

with main.db.connect() as connection:
    fbo_columns = {
        row[1]
        for row in connection.execute(
            "PRAGMA table_info(fbo_acceptance_watch)"
        ).fetchall()
    }
    legacy_fbo_row = connection.execute(
        """
        SELECT invoice_number, notified_at
        FROM fbo_acceptance_watch
        WHERE telegram_id = 41999 AND shop_id = 8999
          AND invoice_key = 'id:legacy'
        """
    ).fetchone()
assert {"pending_notified_at", "next_totals_check_at"} <= fbo_columns
assert legacy_fbo_row["invoice_number"] == "LEGACY"
assert legacy_fbo_row["notified_at"] == "2026-07-25T00:00:00+00:00"
with main.db.connect() as connection:
    booking_tables = {
        row[0]
        for row in connection.execute(
            """
            SELECT name
            FROM sqlite_master
            WHERE type = 'table'
              AND name IN (
                  'fbo_cabinet_session',
                  'fbo_slot_requests',
                  'fbo_slot_audit'
              )
            """
        ).fetchall()
    }
    booking_columns = {
        row[1]
        for row in connection.execute(
            "PRAGMA table_info(fbo_slot_requests)"
        ).fetchall()
    }
    interrupted_booking = connection.execute(
        """
        SELECT status, last_error, write_attempts
        FROM fbo_slot_requests
        WHERE invoice_id = 776
        """
    ).fetchone()
assert booking_tables == {
    "fbo_cabinet_session",
    "fbo_slot_requests",
    "fbo_slot_audit",
}
assert {"original_slot_json", "write_attempts"} <= booking_columns
assert interrupted_booking["status"] == "verification_required"
assert interrupted_booking["last_error"] == "restart_during_write"
assert interrupted_booking["write_attempts"] == 0
main.init_cabinet_review_tables()
with main.db.connect() as connection:
    review_tables = {
        row[0]
        for row in connection.execute(
            """
            SELECT name
            FROM sqlite_master
            WHERE type = 'table'
              AND name IN (
                  'cabinet_review_scopes',
                  'cabinet_review_items'
              )
            """
        ).fetchall()
    }
assert review_tables == {
    "cabinet_review_scopes",
    "cabinet_review_items",
}
main.init_connection_mode_tables()
with main.db.connect() as connection:
    connection_tables = {
        row[0]
        for row in connection.execute(
            """
            SELECT name
            FROM sqlite_master
            WHERE type = 'table'
              AND name IN (
                  'shop_connection_modes',
                  'manager_connection_requests'
              )
            """
        ).fetchall()
    }
assert connection_tables == {
    "shop_connection_modes",
    "manager_connection_requests",
}
main.set_shop_connection_mode(
    41999,
    8999,
    main.CONNECTION_MODE_MANAGER,
    verified_by=41999,
)
assert main.manager_features_enabled_for_shop(41999, 8999) is True
main.set_shop_connection_mode(
    41999,
    8999,
    main.CONNECTION_MODE_API,
)
assert main.manager_features_enabled_for_shop(41999, 8999) is False
with main.db.connect() as connection:
    encrypted_session = connection.execute(
        """
        SELECT access_token_encrypted, refresh_token_encrypted
        FROM fbo_cabinet_session
        WHERE id = 1
        """
    ).fetchone()
assert encrypted_session is not None
assert "qa-access-secret" not in encrypted_session["access_token_encrypted"]
assert "qa-refresh-secret" not in encrypted_session["refresh_token_encrypted"]
assert main._load_fbo_cabinet_tokens() == (
    "qa-access-secret",
    "qa-refresh-secret",
)

slot_request, created = main.create_fbo_slot_request(
    telegram_id=41999,
    shop_id=8999,
    invoice_id=777,
    invoice_number="INV-777",
    stock_id=55,
    pool_source="FBO",
    date_from="2026-07-28",
    date_to="2026-07-30",
    time_from="08:00",
    time_to="17:00",
    mode="notify",
)
assert created is True
duplicate_request, duplicate_created = main.create_fbo_slot_request(
    telegram_id=41999,
    shop_id=8999,
    invoice_id=777,
    invoice_number="INV-777",
    stock_id=55,
    pool_source="FBO",
    date_from="2026-07-28",
    date_to="2026-07-30",
    time_from="08:00",
    time_to="17:00",
    mode="notify",
)
assert duplicate_created is False
assert duplicate_request["id"] == slot_request["id"]
assert main.cancel_fbo_slot_request(slot_request["id"], 41999) is True
assert main.get_fbo_slot_request(slot_request["id"])["status"] == "cancelled"

pending_user = 42001
pending_row = main.ensure_subscription(pending_user)
assert pending_row["trial_started_at"] is None
assert pending_row["trial_until"] is None
assert main.subscription_access_level(pending_user) == "pending"

first_demo = main.activate_demo_after_connection(
    pending_user,
    "seller-token-A",
    [{"id": 5001}],
)
assert first_demo["status"] == "active"
assert first_demo["started"] is True
first_until = main.get_subscription_row(pending_user)["trial_until"]
with main.db.connect() as connection:
    stored_fingerprint = connection.execute(
        "SELECT token_fingerprint FROM trial_redemption_tokens WHERE telegram_id = ?",
        (pending_user,),
    ).fetchone()[0]
assert stored_fingerprint != "seller-token-A"
assert len(stored_fingerprint) == 64

same_user_reconnect = main.activate_demo_after_connection(
    pending_user,
    "seller-token-B",
    [{"id": 5002}],
)
assert same_user_reconnect["status"] == "active"
assert same_user_reconnect["started"] is False
assert main.get_subscription_row(pending_user)["trial_until"] == first_until

same_token_user = 42002
main.ensure_subscription(same_token_user)
same_token = main.activate_demo_after_connection(
    same_token_user,
    "seller-token-A",
    [{"id": 6001}],
)
assert same_token["status"] == "already_used"
assert main.subscription_access_level(same_token_user) == "expired"

same_shop_user = 42003
main.ensure_subscription(same_shop_user)
same_shop = main.activate_demo_after_connection(
    same_shop_user,
    "seller-token-C",
    [{"id": 5001}],
)
assert same_shop["status"] == "already_used"

fresh_user = 42004
main.ensure_subscription(fresh_user)
fresh_demo = main.activate_demo_after_connection(
    fresh_user,
    "seller-token-D",
    [{"id": 7001}],
)
assert fresh_demo["status"] == "active"
assert fresh_demo["started"] is True

legacy_user = 42005
main.ensure_subscription(legacy_user)
legacy_started = main._dt_to_db(main._utc_now() - timedelta(days=1))
legacy_until = main._dt_to_db(main._utc_now() + timedelta(days=1))
with main.db.connect() as connection:
    connection.execute(
        """
        UPDATE subscriptions
        SET trial_started_at = ?, trial_until = ?
        WHERE telegram_id = ?
        """,
        (legacy_started, legacy_until, legacy_user),
    )
    connection.commit()
legacy_demo = main.activate_demo_after_connection(
    legacy_user,
    "legacy-token",
    [{"id": 8001}],
)
assert legacy_demo["started"] is False
legacy_row = main.get_subscription_row(legacy_user)
assert legacy_row["trial_started_at"] == legacy_started
assert legacy_row["trial_until"] == legacy_until

ru_client = main.UzumClient("token", language="ru")
uz_client = main.UzumClient("token", language="uz")
assert ru_client.headers["Accept-Language"] == "ru-RU"
assert uz_client.headers["Accept-Language"] == "uz-UZ"
assert main._watch_stock_cache_key(ru_client, 1) != main._watch_stock_cache_key(uz_client, 1)

main.init_language_tables()
shared_encrypted = main.cipher.encrypt("shared-watch-token")
with main.db.connect() as connection:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            telegram_id INTEGER PRIMARY KEY,
            username TEXT,
            first_name TEXT,
            default_shop_id INTEGER,
            uzum_token_encrypted TEXT,
            updated_at TEXT
        )
        """
    )
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS shops (
            telegram_id INTEGER NOT NULL,
            shop_id INTEGER NOT NULL,
            title TEXT,
            raw_json TEXT,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (telegram_id, shop_id)
        )
        """
    )
    for telegram_id in (43001, 43002):
        connection.execute(
            """
            INSERT INTO users
                (telegram_id, default_shop_id, uzum_token_encrypted, updated_at)
            VALUES (?, 9001, ?, ?)
            """,
            (telegram_id, shared_encrypted, main._dt_to_db(main._utc_now())),
        )
        connection.execute(
            """
            INSERT INTO shops (
                telegram_id, shop_id, title, raw_json, updated_at
            ) VALUES (?, 9001, 'QA shop', '{}', ?)
            """,
            (telegram_id, main._dt_to_db(main._utc_now())),
        )
    connection.commit()

historical_user = 42990
main.ensure_subscription(historical_user)
historical_started = main._dt_to_db(main._utc_now() - timedelta(days=4))
historical_until = main._dt_to_db(main._utc_now() - timedelta(days=1))
with main.db.connect() as connection:
    connection.execute(
        """
        INSERT INTO users
            (telegram_id, default_shop_id, uzum_token_encrypted, updated_at)
        VALUES (?, 8801, ?, ?)
        """,
        (
            historical_user,
            main.cipher.encrypt("historical-demo-token"),
            main._dt_to_db(main._utc_now()),
        ),
    )
    connection.execute(
        """
        INSERT INTO shops (
            telegram_id, shop_id, title, raw_json, updated_at
        ) VALUES (?, 8801, 'Historical shop', '{}', ?)
        """,
        (historical_user, main._dt_to_db(main._utc_now())),
    )
    connection.execute(
        """
        UPDATE subscriptions
        SET trial_started_at = ?, trial_until = ?
        WHERE telegram_id = ?
        """,
        (historical_started, historical_until, historical_user),
    )
    connection.commit()

with main.db.connect() as connection:
    historical_token_before_upgrade = connection.execute(
        """
        SELECT uzum_token_encrypted
        FROM users
        WHERE telegram_id = ?
        """,
        (historical_user,),
    ).fetchone()["uzum_token_encrypted"]
main._upsert_connected_shop(
    historical_user,
    {"id": 8801, "title": "Historical shop · full"},
)
with main.db.connect() as connection:
    upgraded_shop = connection.execute(
        """
        SELECT title, raw_json, updated_at
        FROM shops
        WHERE telegram_id = ? AND shop_id = 8801
        """,
        (historical_user,),
    ).fetchone()
    historical_token_after_upgrade = connection.execute(
        """
        SELECT uzum_token_encrypted
        FROM users
        WHERE telegram_id = ?
        """,
        (historical_user,),
    ).fetchone()["uzum_token_encrypted"]
assert upgraded_shop is not None
assert upgraded_shop["title"] == "Historical shop · full"
assert upgraded_shop["raw_json"] == "{}"
assert upgraded_shop["updated_at"]
assert historical_token_after_upgrade == historical_token_before_upgrade

backfill = main.backfill_demo_redemptions_from_existing_connections()
assert backfill["users"] >= 1
assert backfill["tokens"] >= 1
assert backfill["shops"] >= 1

historical_token_reuse_user = 42991
main.ensure_subscription(historical_token_reuse_user)
historical_token_reuse = main.activate_demo_after_connection(
    historical_token_reuse_user,
    "historical-demo-token",
    [{"id": 8802}],
)
assert historical_token_reuse["status"] == "already_used"

historical_shop_reuse_user = 42992
main.ensure_subscription(historical_shop_reuse_user)
historical_shop_reuse = main.activate_demo_after_connection(
    historical_shop_reuse_user,
    "new-token-for-historical-shop",
    [{"id": 8801}],
)
assert historical_shop_reuse["status"] == "already_used"

main.extend_subscription_days(43001, 30)
main.extend_subscription_days(43002, 30)
main.set_user_language(43001, "ru")
main.set_user_language(43002, "uz")
language_groups = main.connected_watch_groups()
assert {group["lang"] for group in language_groups} == {"ru", "uz"}
assert len(language_groups) == 2

shared_fingerprint = main.hashlib.sha256(
    b"shared-watch-token"
).hexdigest()
ru_access_group = {
    "watch_key": "qa-access-ru",
    "shop_id": 9001,
    "lang": "ru",
    "token_fingerprint": shared_fingerprint,
    "telegram_ids": [43001],
}
uz_access_group = {
    "watch_key": "qa-access-uz",
    "shop_id": 9002,
    "lang": "uz",
    "token_fingerprint": shared_fingerprint,
    "telegram_ids": [43002],
}
inactive_error = RuntimeError(
    "Uzum API error 403: {'error': 'Token inactive'}"
)
first_access_pause = main._watcher_access_pause(
    "Loss watcher",
    ru_access_group,
    inactive_error,
)
assert first_access_pause is not None
assert first_access_pause["scope_type"] == "token"
assert first_access_pause["new_incident"] is True
assert main._watcher_access_is_paused(
    "Supply watcher",
    uz_access_group,
) is True
duplicate_access_pause = main._watcher_access_pause(
    "Return watcher",
    uz_access_group,
    inactive_error,
)
assert duplicate_access_pause is not None
assert duplicate_access_pause["incident_id"] == first_access_pause["incident_id"]
assert duplicate_access_pause["new_incident"] is False
assert main._enqueue_access_issue_notifications(
    first_access_pause,
    ru_access_group,
) == 2
assert main._enqueue_access_issue_notifications(
    duplicate_access_pause,
    uz_access_group,
) == 0
with main.db.connect() as connection:
    notice_count = connection.execute(
        "SELECT COUNT(*) FROM notification_outbox WHERE event_type = 'access_issue'"
    ).fetchone()[0]
    connection.execute(
        """
        UPDATE uzum_access_pause
        SET next_retry_at = ?
        WHERE scope_type = 'token' AND token_fingerprint = ?
        """,
        (
            main._dt_to_db(main._utc_now() - timedelta(seconds=1)),
            shared_fingerprint,
        ),
    )
    connection.commit()
assert notice_count == 2
assert main._watcher_access_is_paused(
    "Supply watcher",
    uz_access_group,
) is False
assert main._watcher_access_is_paused(
    "Loss watcher",
    ru_access_group,
) is True
main._watcher_access_resume("Supply watcher", uz_access_group)
assert main._watcher_access_is_paused(
    "Loss watcher",
    ru_access_group,
) is False
with main.db.connect() as connection:
    pending_access_notices = connection.execute(
        """
        SELECT COUNT(*)
        FROM notification_outbox
        WHERE event_type = 'access_issue' AND status = 'pending'
        """
    ).fetchone()[0]
assert pending_access_notices == 0

shop_error = RuntimeError(
    "Uzum API error 403: {'error': 'Shop is not available'}"
)
shop_pause = main._watcher_access_pause(
    "Loss watcher",
    ru_access_group,
    shop_error,
)
assert shop_pause is not None
assert shop_pause["scope_type"] == "shop"
assert main._watcher_access_is_paused(
    "Return watcher",
    ru_access_group,
) is True
assert main._watcher_access_is_paused(
    "Return watcher",
    uz_access_group,
) is False
main._clear_verified_uzum_access(
    "shared-watch-token",
    [{"id": 9001}],
)
assert main._watcher_access_is_paused(
    "Loss watcher",
    ru_access_group,
) is False
assert "API-ключ Uzum больше не активен" in main.build_uzum_access_issue_message(
    "token_inactive",
    shop_id=9001,
    next_retry_at=main._dt_to_db(main._utc_now()),
    lang="ru",
)
assert "Uzum API-kaliti endi faol emas" in main.build_uzum_access_issue_message(
    "token_inactive",
    shop_id=9001,
    next_retry_at=main._dt_to_db(main._utc_now()),
    lang="uz",
)

loss_filter_calls = []
original_load_products = main.load_products


async def _loss_products_denied(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    loss_filter_calls.append(product_filter)
    raise RuntimeError(
        "Uzum API error 403: {'error': 'Token inactive'}"
    )


main.load_products = _loss_products_denied
try:
    denied_client = main.UzumClient("loss-filter-token")
    denied_rows, denied_filters = asyncio.run(
        main._load_all_time_loss_rows(
            denied_client,
            9901,
            force_refresh=True,
        )
    )
    denied_status = main._loss_report_scan_status(denied_client, 9901)
finally:
    main.load_products = original_load_products
assert loss_filter_calls == [main.LOSS_REPORT_FILTERS[0]]
assert denied_rows == []
assert main.LOSS_REPORT_FILTERS[0] in denied_filters
assert denied_status["loss_truth_snapshot"].status.value == "INCOMPLETE"


async def _loss_products_with_archived_missing(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    missing = 2 if product_filter == "ARCHIVE" else 0
    return [{
        "productId": 551,
        "title": "QA loss product",
        "skuList": [{
            "skuId": 552,
            "barcode": 1000000000552,
            "price": 100000,
            "commission": 10,
            "quantityMissing": missing,
            "quantityDefected": 0,
        }],
    }]


main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_with_archived_missing
try:
    loss_client = main.UzumClient("loss-data-token")
    loss_rows, unavailable = asyncio.run(
        main._load_all_time_loss_rows(
            loss_client,
            9902,
            force_refresh=True,
        )
    )
    loss_status = main._loss_report_scan_status(loss_client, 9902)
finally:
    main.load_products = original_load_products
assert not unavailable
assert len(loss_rows) == 1
assert loss_rows[0]["missing"] == 2
assert loss_status["missing_data_available"] is True


async def _loss_products_without_missing_field(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    return [{
        "productId": 561,
        "title": "QA deprecated field",
        "skuList": [{
            "skuId": 562,
            "quantityActive": 5,
            "quantityDefected": 0,
        }],
    }]


main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_without_missing_field
try:
    unavailable_client = main.UzumClient("loss-unavailable-token")
    unavailable_rows, _ = asyncio.run(
        main._load_all_time_loss_rows(
            unavailable_client,
            9903,
            force_refresh=True,
        )
    )
    unavailable_status = main._loss_report_scan_status(
        unavailable_client,
        9903,
    )
finally:
    main.load_products = original_load_products
assert unavailable_rows == []
assert unavailable_status["missing_data_available"] is False
assert unavailable_status["defected_data_available"] is True


async def _loss_products_with_complete_balance_gap(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    return [{
        "productId": 563,
        "title": "QA calculated FBO gap",
        "skuList": [{
            "skuId": 564,
            "barcode": "1000000000564",
            "price": 100000,
            "commission": 10,
            "quantityCreated": 10,
            "quantityActive": 7,
            "quantityAdditional": 0,
            "quantityOnPhotoStudio": 0,
            "quantityArchived": 0,
            "quantitySold": 1,
            "quantityReturned": 0,
            "quantityDefected": 0,
            "quantityPending": 0,
            "quantityMissing": 0,
        }],
    }]


main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_with_complete_balance_gap
candidate_user = 43992
main.set_shop_connection_mode(
    candidate_user,
    9911,
    main.CONNECTION_MODE_API,
)
try:
    candidate_client = main.UzumClient("loss-candidate-token")
    candidate_loss_rows, candidate_unavailable = asyncio.run(
        main._load_all_time_loss_rows(
            candidate_client,
            9911,
            telegram_id=candidate_user,
            force_refresh=True,
        )
    )
    candidate_status = main._loss_report_scan_status(
        candidate_client,
        9911,
        telegram_id=candidate_user,
    )
finally:
    main.load_products = original_load_products
assert candidate_loss_rows == []
assert candidate_unavailable == []
assert candidate_status["stock_balance_candidate_rows"] == 1
assert candidate_status["stock_balance_candidate_units"] == 2
candidate_sources = main.stock_balance_candidate_rows(candidate_status)
assert len(candidate_sources) == 1
assert candidate_sources[0]["gap"] == 2
candidate_report_rows, candidate_report_summary = (
    main.prepare_loss_candidate_rows(candidate_sources)
)
assert candidate_report_summary["known_estimated_value"] == 180000
assert candidate_report_rows[0]["estimated_compensation"] == 90000
claim_rows, _claim_summary = main.prepare_compensation_rows(
    candidate_sources,
    kind="loss",
)
assert claim_rows == []

complete_zero_calls = []
cabinet_loss_calls = []


async def _loss_products_with_deprecated_zeroes(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    complete_zero_calls.append(product_filter)
    return [{
        "productId": 571,
        "title": "QA zero loss product",
        "skuList": [{
            "skuId": 572,
            "quantityMissing": 0,
            "quantityDefected": 0,
        }],
    }]


async def _cabinet_products_with_archived_loss(
    cabinet,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    cabinet_loss_calls.append(product_filter)
    missing = 3 if product_filter == "ARCHIVED" else 0
    return [{
        "productId": 571,
        "title": "QA cabinet loss product",
        "skuList": [{
            "skuId": 572,
            "quantityMissing": missing,
            "quantityDefected": 0,
        }],
    }]


original_get_fbo_cabinet_client = main.get_fbo_cabinet_client
original_load_cabinet_loss_products = main.load_cabinet_loss_products
main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_with_deprecated_zeroes
main.get_fbo_cabinet_client = lambda: object()
main.load_cabinet_loss_products = _cabinet_products_with_archived_loss
try:
    zero_client = main.UzumClient("loss-zero-token")
    fallback_rows, unavailable = asyncio.run(
        main._load_all_time_loss_rows(
            zero_client,
            9905,
            force_refresh=True,
        )
    )
    cached_fallback_rows, _ = asyncio.run(
        main._load_all_time_loss_rows(zero_client, 9905)
    )
    fallback_status = main._loss_report_scan_status(zero_client, 9905)
finally:
    main.load_products = original_load_products
    main.get_fbo_cabinet_client = original_get_fbo_cabinet_client
    main.load_cabinet_loss_products = original_load_cabinet_loss_products
assert unavailable == []
assert complete_zero_calls == list(main.LOSS_REPORT_FILTERS)
assert cabinet_loss_calls == ["ALL", "ARCHIVED"]
assert len(fallback_rows) == 1
assert fallback_rows[0]["missing"] == 3
assert fallback_rows[0]["missing_source"] == "manager_cabinet"
assert cached_fallback_rows == fallback_rows
assert fallback_status["missing_data_available"] is True
assert fallback_status["missing_source"] == "manager_cabinet"


# An API-only shop must not be probed through the shared service-manager
# session. The independent Seller OpenAPI history scan may still run, while
# the client receives an actionable upgrade state for cabinet-only features.
scoped_loss_user = 43990
scoped_loss_shop = 9910
main.set_shop_connection_mode(
    scoped_loss_user,
    scoped_loss_shop,
    main.CONNECTION_MODE_API,
)
main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_with_deprecated_zeroes


def _unexpected_cabinet_client():
    raise AssertionError("API-only loss scan opened the manager cabinet")


main.get_fbo_cabinet_client = _unexpected_cabinet_client
try:
    scoped_client = main.UzumClient("loss-api-only-token")
    scoped_rows, scoped_unavailable = asyncio.run(
        main._load_all_time_loss_rows(
            scoped_client,
            scoped_loss_shop,
            telegram_id=scoped_loss_user,
            force_refresh=True,
        )
    )
    scoped_status = main._loss_report_scan_status(
        scoped_client,
        scoped_loss_shop,
        telegram_id=scoped_loss_user,
    )
finally:
    main.load_products = original_load_products
    main.get_fbo_cabinet_client = original_get_fbo_cabinet_client
assert scoped_rows == []
assert scoped_unavailable == ["HISTORY_INCOMPLETE"]
assert scoped_status["manager_connection_enabled"] is False
assert scoped_status["cabinet_access_required"] is True
assert scoped_status["cabinet_fallback_attempted"] is False
assert scoped_status["cabinet_fallback_error"] == "manager_connection_required"
assert scoped_status["history_attempted"] is True
assert scoped_status["history_authoritative"] is False


untrusted_zero_calls = []


async def _loss_products_with_untrusted_zeroes(
    client,
    shop_id,
    *,
    max_pages,
    page_size,
    product_filter,
):
    untrusted_zero_calls.append(product_filter)
    return [{
        "productId": 581,
        "title": "QA untrusted zero product",
        "skuList": [{
            "skuId": 582,
            "quantityMissing": 0,
            "quantityDefected": 0,
        }],
    }]


main._LOSS_REPORT_CACHE.clear()
main._LOSS_REPORT_STATUS.clear()
main.load_products = _loss_products_with_untrusted_zeroes
main.get_fbo_cabinet_client = lambda: None
try:
    untrusted_client = main.UzumClient("loss-untrusted-zero-token")
    untrusted_rows, _ = asyncio.run(
        main._load_all_time_loss_rows(
            untrusted_client,
            9906,
            force_refresh=True,
        )
    )
    repeated_untrusted_rows, _ = asyncio.run(
        main._load_all_time_loss_rows(untrusted_client, 9906)
    )
    untrusted_status = main._loss_report_scan_status(
        untrusted_client,
        9906,
    )
finally:
    main.load_products = original_load_products
    main.get_fbo_cabinet_client = original_get_fbo_cabinet_client
assert untrusted_rows == []
assert repeated_untrusted_rows == []
assert untrusted_zero_calls == list(main.LOSS_REPORT_FILTERS) * 2
assert untrusted_status["missing_field_present"] is True
assert untrusted_status["missing_data_available"] is False
untrusted_text = main._empty_loss_report_text(
    kind="loss",
    shop_id=9906,
    lang="ru",
    status=untrusted_status,
    unavailable_filters=[],
)
assert "Проверка пока не завершена" in untrusted_text
assert "повторит полную сверку" in untrusted_text
assert "потерь нет" not in untrusted_text.lower()
assert "quantityMissing" not in untrusted_text
assert "diagnostic_only" not in untrusted_text
assert "Excel" not in untrusted_text


loss_watch_user = 43991
loss_watch_shop = 9904
with main.db.connect() as connection:
    connection.execute(
        "INSERT INTO shops (telegram_id, shop_id, updated_at) VALUES (?, ?, ?)",
        (loss_watch_user, loss_watch_shop, main._dt_to_db(main._utc_now())),
    )

main.ensure_subscription(loss_watch_user)
main.ensure_product_settings(loss_watch_user)
main.set_user_language(loss_watch_user, "ru")
loss_watch_group = {
    "watch_key": "qa-loss-notification",
    "shop_id": loss_watch_shop,
    "lang": "ru",
    "token_fingerprint": main.hashlib.sha256(b"qa-loss-watch").hexdigest(),
    "uzum_token_encrypted": main.cipher.encrypt("qa-loss-watch"),
    "telegram_ids": [loss_watch_user],
}
loss_watch_quantity = {"value": 1}
loss_watch_messages = []


async def _loss_watch_rows(
    client,
    shop_id,
    *,
    telegram_id=None,
    force_refresh=False,
):
    assert force_refresh is True
    row = {
        "product_title": "QA watched loss",
        "sku_id": 99041,
        "barcode": 1000000099041,
        "missing": loss_watch_quantity["value"],
        "defected": 0,
        "price": 100000,
        "missing_source": "seller_openapi",
        "defected_source": "seller_openapi",
        "confirmed_loss": True,
        "claim_eligible": True,
    }
    fetched_at = main.integrity_utc_now_text()
    loss_truth = main.TruthSnapshot.build(
        kind="loss",
        shop_id=shop_id,
        status=main.DataStatus.SUCCESS_WITH_DATA,
        rows=[
            {
                "sku_key": "sku:99041",
                "quantity": loss_watch_quantity["value"],
                "confirmed_loss": True,
                "claim_eligible": True,
            }
        ],
        source_endpoint="/v1/product/shop/:shop_id",
        source_scope="manager=0",
        fetched_at=fetched_at,
    )
    damage_truth = main.TruthSnapshot.build(
        kind="damage",
        shop_id=shop_id,
        status=main.DataStatus.SUCCESS_EMPTY,
        rows=[],
        source_endpoint="/v1/product/shop/:shop_id",
        source_scope="manager=0",
        fetched_at=fetched_at,
    )
    main._LOSS_REPORT_STATUS[
        main._loss_report_cache_key(client, shop_id, telegram_id)
    ] = {
        "missing_data_available": True,
        "defected_data_available": True,
        "truncated_filters": [],
        "sku_rows_scanned": 1,
        "loss_truth_snapshot": loss_truth,
        "damage_truth_snapshot": damage_truth,
    }
    return ([row], [])


async def _capture_loss_watch_message(chat_id, text, **kwargs):
    loss_watch_messages.append((chat_id, text))


original_connected_watch_groups = main.connected_watch_groups
original_loss_loader = main._load_all_time_loss_rows
original_access_paused = main._watcher_access_is_paused
original_access_resume = main._watcher_access_resume
original_send_bot_message = main.send_bot_message
original_feature_access_allowed = main.feature_access_allowed
main.connected_watch_groups = lambda *fields, **kwargs: [loss_watch_group]
main._load_all_time_loss_rows = _loss_watch_rows
main._watcher_access_is_paused = lambda *args, **kwargs: False
main._watcher_access_resume = lambda *args, **kwargs: None
main.send_bot_message = _capture_loss_watch_message
main.feature_access_allowed = lambda *args, **kwargs: True
try:
    asyncio.run(main.check_loss_defect_once())
    assert loss_watch_messages == []
    loss_watch_quantity["value"] = 2
    asyncio.run(main.check_loss_defect_once())
    asyncio.run(main.check_loss_defect_once())
finally:
    main.connected_watch_groups = original_connected_watch_groups
    main._load_all_time_loss_rows = original_loss_loader
    main._watcher_access_is_paused = original_access_paused
    main._watcher_access_resume = original_access_resume
    main.send_bot_message = original_send_bot_message
    main.feature_access_allowed = original_feature_access_allowed
assert len(loss_watch_messages) == 1
assert loss_watch_messages[0][0] == loss_watch_user
assert "Новые потери" in loss_watch_messages[0][1]
assert "Потеряно: <b>+1</b>" in loss_watch_messages[0][1]

fbo_user = 44001
fbo_shop = 91001
with main.db.connect() as connection:
    connection.execute(
        "INSERT INTO shops (telegram_id, shop_id, updated_at) VALUES (?, ?, ?)",
        (fbo_user, fbo_shop, main._dt_to_db(main._utc_now())),
    )

main.mark_operational_watcher_initialized(
    fbo_user,
    fbo_shop,
    "fbo_acceptance",
)
fbo_group = {
    "watch_key": "qa-fbo-pending-totals",
    "shop_id": fbo_shop,
    "lang": "ru",
    "token_fingerprint": main.hashlib.sha256(
        b"qa-fbo-token"
    ).hexdigest(),
    "uzum_token_encrypted": main.cipher.encrypt("qa-fbo-token"),
    "telegram_ids": [fbo_user],
}
fbo_invoice = {
    "id": 3771539,
    "invoiceNumber": "QA-3771539",
    "status": "ACCEPTED",
    "totalToStock": 10,
    "totalAccepted": 0,
}
fbo_products = {
    "value": [
        {
            "productTitle": "QA FBO товар",
            "skuId": "QA-SKU",
            "quantityToStock": 10,
            "quantityAccepted": 0,
        }
    ]
}
fbo_invoices_visible = {"value": True}
fbo_product_calls = []


class _FboBot:
    def __init__(self) -> None:
        self.messages = []
        self.documents = []

    async def send_message(self, telegram_id, text, **kwargs):
        self.messages.append((telegram_id, text, kwargs))

    async def send_document(self, telegram_id, document, **kwargs):
        self.documents.append((telegram_id, document, kwargs))


async def _qa_load_fbo_invoices(client, shop_id, *, max_pages, page_size, allow_partial=False):
    assert shop_id == fbo_shop
    return (
        [dict(fbo_invoice)] if fbo_invoices_visible["value"] else [],
        [],
    )


async def _qa_request_fbo_invoices(client, shop_id, *, page, size):
    assert shop_id == fbo_shop
    return {"content": [dict(fbo_invoice)] if fbo_invoices_visible["value"] else []}


async def _qa_load_fbo_products(client, shop_id, invoice_id):
    assert shop_id == fbo_shop
    assert invoice_id == 3771539
    fbo_product_calls.append(invoice_id)
    return list(fbo_products["value"])


fbo_bot = _FboBot()
fbo_originals = {
    "bot": main.bot,
    "connected_watch_groups": main.connected_watch_groups,
    "_watcher_access_is_paused": main._watcher_access_is_paused,
    "_watcher_access_resume": main._watcher_access_resume,
    "_load_fbo_invoices": main._load_fbo_invoices,
    "_request_fbo_invoices": main._request_fbo_invoices,
    "_request_fbo_invoice_products": main._request_fbo_invoice_products,
    "get_user_language": main.get_user_language,
    "main_menu_for_user": main.main_menu_for_user,
    "feature_access_allowed": main.feature_access_allowed,
}
main.bot = fbo_bot
main.connected_watch_groups = lambda *args, **kwargs: [fbo_group]
main._watcher_access_is_paused = lambda *args, **kwargs: False
main._watcher_access_resume = lambda *args, **kwargs: None
main._load_fbo_invoices = _qa_load_fbo_invoices
main._request_fbo_invoices = _qa_request_fbo_invoices
main._request_fbo_invoice_products = _qa_load_fbo_products
main.get_user_language = lambda telegram_id: "ru"
main.main_menu_for_user = lambda telegram_id: None
main.feature_access_allowed = lambda *args, **kwargs: True
main._fbo_full_scan_at_by_group.clear()
try:
    asyncio.run(main.check_fbo_acceptance_once())
    first_pending_state = main.get_fbo_acceptance_watch_state(
        fbo_user,
        fbo_shop,
        "id:3771539",
    )
    assert first_pending_state["pending_notified_at"] is not None
    assert first_pending_state["notified_at"] is None
    assert first_pending_state["next_totals_check_at"] is not None
    assert len(fbo_bot.messages) == 1
    assert len(fbo_product_calls) == 1
    assert "итог уточняется" in fbo_bot.messages[0][1]

    asyncio.run(main.check_fbo_acceptance_once())
    assert len(fbo_bot.messages) == 1
    assert len(fbo_product_calls) == 1

    with main.db.connect() as connection:
        connection.execute(
            """
            UPDATE fbo_acceptance_watch
            SET next_totals_check_at = ?
            WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
            """,
            (
                main._dt_to_db(main._utc_now() - timedelta(seconds=1)),
                fbo_user,
                fbo_shop,
                "id:3771539",
            ),
        )
        connection.commit()
    fbo_invoices_visible["value"] = False
    asyncio.run(main.check_fbo_acceptance_once())
    assert len(fbo_bot.messages) == 1
    assert len(fbo_product_calls) == 2
    rechecked_pending_state = main.get_fbo_acceptance_watch_state(
        fbo_user,
        fbo_shop,
        "id:3771539",
    )
    assert main._dt_from_db(
        rechecked_pending_state["next_totals_check_at"]
    ) > main._utc_now()

    with main.db.connect() as connection:
        connection.execute(
            """
            UPDATE fbo_acceptance_watch
            SET next_totals_check_at = ?
            WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
            """,
            (
                main._dt_to_db(main._utc_now() - timedelta(seconds=1)),
                fbo_user,
                fbo_shop,
                "id:3771539",
            ),
        )
        connection.commit()
    fbo_products["value"] = [
        {
            "productTitle": "QA FBO товар",
            "skuId": "QA-SKU",
            "quantityToStock": 10,
            "quantityAccepted": 10,
        }
    ]
    asyncio.run(main.check_fbo_acceptance_once())
finally:
    for name, value in fbo_originals.items():
        setattr(main, name, value)

fbo_final_state = main.get_fbo_acceptance_watch_state(
    fbo_user,
    fbo_shop,
    "id:3771539",
)
assert len(fbo_bot.messages) == 2
assert len(fbo_product_calls) == 3
assert fbo_final_state["notified_at"] is not None
assert fbo_final_state["next_totals_check_at"] is None
assert "точный итог после обновления данных Uzum" in fbo_bot.messages[1][1]
unknown_summary = main.summarize_fbo_acceptance(
    fbo_invoice,
    [],
    shop_id=fbo_shop,
)
assert "Hech narsa qilish shart emas" in main.build_fbo_acceptance_notification(
    unknown_summary,
    lang="uz",
)

notice_now = main._utc_now()
with main.db.connect() as connection:
    connection.execute(
        """
        INSERT INTO users
            (telegram_id, default_shop_id, uzum_token_encrypted, updated_at)
        VALUES (?, 7001, ?, ?)
        """,
        (
            fresh_user,
            main.cipher.encrypt("seller-token-D"),
            main._dt_to_db(notice_now),
        ),
    )
    connection.execute(
        "UPDATE subscriptions SET trial_until = ? WHERE telegram_id = ?",
        (main._dt_to_db(notice_now + timedelta(hours=12)), fresh_user),
    )
    connection.commit()


class _NoticeBot:
    def __init__(self) -> None:
        self.messages = []

    async def send_message(self, telegram_id, text, **kwargs):
        self.messages.append((telegram_id, text, kwargs))


notice_bot = _NoticeBot()
main.bot = notice_bot
first_notice = asyncio.run(main.trial_lifecycle_once(now=notice_now))
second_notice = asyncio.run(main.trial_lifecycle_once(now=notice_now))
assert first_notice["day_before"] == 1
assert second_notice["day_before"] == 0
with main.db.connect() as connection:
    connection.execute(
        "UPDATE subscriptions SET trial_until = ? WHERE telegram_id = ?",
        (main._dt_to_db(notice_now - timedelta(minutes=1)), fresh_user),
    )
    connection.commit()
expiry_notice = asyncio.run(main.trial_lifecycle_once(now=notice_now))
duplicate_expiry = asyncio.run(main.trial_lifecycle_once(now=notice_now))
assert expiry_notice["expired"] == 1
assert duplicate_expiry["expired"] == 0
assert len(notice_bot.messages) == 2
assert main.claim_profile_complete(
    {
        "full_name": "Иванов Иван Иванович",
        "company": "ИП Иванов",
        "tax_id": "309376127",
        "bank_account": "20208000900000000001",
        "mfo": "00443",
    }
)
profile = {
    "full_name": "Иванов Иван Иванович",
    "company": "ИП Иванов",
    "tax_id": "309376127",
    "bank_account": "20208000900000000001",
    "mfo": "00443",
}
main.save_claim_profile(42, profile)
assert main.get_claim_profile(42) == profile
with sqlite3.connect(database_path) as connection:
    stored = connection.execute(
        "SELECT data_encrypted FROM claim_profiles WHERE telegram_id = 42"
    ).fetchone()[0]
assert "Иванов" not in stored
assert "20208000900000000001" not in stored

sales = main._format_premium_period_report(
    "Продажи за 30 дней",
    "30 kunlik savdo",
    123,
    {
        "orders": 2,
        "rows": 2,
        "units": 2,
        "cancelled": 0,
        "returns": 0,
        "revenue": 200000,
        "commission": 20000,
        "commission_rate": 0.1,
        "logistics": 10000,
        "logistics_rate": 0.05,
        "payout_total": 170000,
        "average_order": 100000,
        "top_products": [],
    },
    [{"id": 1}],
    {
        "revenue": 100000,
        "payout_total": 80000,
    },
    lang="ru",
)
assert "Это отчёт о продажах" in sales
assert "Себестоимость" in sales
assert "Чистая прибыль" not in sales

main.get_user_language = lambda telegram_id: "ru"
important = main._business_center_text(
    42,
    123,
    {
        "generated_at": None,
        "actions": [
            {
                "priority": "critical",
                "category_ru": "Потери склада",
                "title": "Название товара",
                "problem_ru": "Потеряно 1 шт.",
                "recommendation_ru": "Создать претензию.",
                "amount": 100000,
            }
        ],
    },
)
assert "Потенциально под риском" not in important
assert "Создать претензию" in important
actions = main._build_premium_actions(
    [],
    [
        {
            "title": "Критичный товар",
            "sku": "",
            "cost_per_unit": 100,
            "profit": -1,
            "margin": -1,
            "revenue": 1,
        },
        {
            "title": "Предупреждение",
            "sku": "",
            "cost_per_unit": 100,
            "profit": 1,
            "margin": 1,
            "revenue": 1000000,
        },
    ],
    {},
)
assert actions[0]["priority"] == "critical"
markup = main._business_center_markup(42, 123, actions)
assert len(markup.inline_keyboard) == 1
assert markup.inline_keyboard[0][0].text == "🔄 Проверить снова"
sales_menu_labels = _keyboard_labels(main.SALES_MENU_RU)
assert [len(row) for row in main.SALES_MENU_RU.keyboard] == [2, 2, 2, 2]
for required_label in (
    "📊 Сегодня",
    "📆 Вчера",
    "🛒 Заказы FBS",
    "💰 Прибыль 30 дней",
    "✨ Ещё по продажам",
    "🏠 Главное",
):
    assert required_label in sales_menu_labels

print("MAIN_IMPORT_SMOKE_OK")
