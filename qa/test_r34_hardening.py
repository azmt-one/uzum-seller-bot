from __future__ import annotations

import ast
import asyncio
import os
import sqlite3
import subprocess
import sys
import tempfile
import threading
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
STUBS = ROOT / "qa" / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

_MAIN_TEMPORARY = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN",
    "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
)
os.environ.setdefault("ENCRYPTION_KEY", "qa-r34-only")
os.environ.setdefault(
    "DB_PATH",
    str(Path(_MAIN_TEMPORARY.name) / "r34-hardening.db"),
)
os.environ.setdefault("FBO_BOOKING_LIVE_ENABLED", "0")

import main  # noqa: E402
from app.access_control import AccessControl  # noqa: E402
from app.artifacts import artifact_path, private_artifact_workspace  # noqa: E402
from app.metrics import ApiMetrics  # noqa: E402
from app.observability import BackgroundSupervisor  # noqa: E402
from app.release_r34 import (  # noqa: E402
    _migration_3406,
    apply_release_migrations,
    durable_fbs_snapshot,
)
from app.request_scheduler import PriorityRequestScheduler  # noqa: E402
from app.security import excel_safe_data, redact_sensitive  # noqa: E402


MAIN_SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")


def _last_function(name: str) -> ast.FunctionDef | ast.AsyncFunctionDef:
    tree = ast.parse(MAIN_SOURCE)
    matches = [
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        and node.name == name
    ]
    if not matches:
        raise AssertionError(f"function not found: {name}")
    return matches[-1]


class R34HardeningTests(unittest.TestCase):
    def test_r112_repairs_only_unrevoked_exact_manager_connection(self) -> None:
        connection = sqlite3.connect(":memory:")
        connection.row_factory = sqlite3.Row
        try:
            connection.execute(
                """
                CREATE TABLE shops (
                    telegram_id INTEGER NOT NULL,
                    shop_id INTEGER NOT NULL,
                    updated_at TEXT NOT NULL,
                    PRIMARY KEY (telegram_id, shop_id)
                )
                """
            )
            _migration_3406(connection)
            rows = (
                (11201, 113982, "2026-08-01T10:00:00+00:00"),
                (11202, 113982, "2026-08-01T10:00:00+00:00"),
                (11203, 113982, "2026-08-04T10:00:00+00:00"),
            )
            connection.executemany(
                "INSERT INTO shops (telegram_id, shop_id, updated_at) "
                "VALUES (?, ?, ?)",
                rows,
            )
            connection.executemany(
                """
                INSERT INTO staff_shop_connections (
                    telegram_id, shop_id, status, error, created_at, updated_at
                ) VALUES (?, ?, 'connected', NULL, ?, ?)
                """,
                [
                    (
                        telegram_id,
                        shop_id,
                        "2026-08-02T10:00:00+00:00",
                        "2026-08-02T10:00:00+00:00",
                    )
                    for telegram_id, shop_id, _updated_at in rows
                ],
            )
            connection.executemany(
                """
                INSERT INTO shop_connection_modes (
                    telegram_id, shop_id, mode, created_at, updated_at
                ) VALUES (?, ?, 'api', ?, ?)
                """,
                [
                    (
                        telegram_id,
                        shop_id,
                        "2026-08-03T10:00:00+00:00",
                        "2026-08-03T10:00:00+00:00",
                    )
                    for telegram_id, shop_id, _updated_at in rows
                ],
            )
            connection.execute(
                """
                INSERT INTO admin_audit_log (
                    actor_id, action, target_type, target_id,
                    details_json, created_at
                ) VALUES (?, 'manager_access.revoke_self', 'user', ?, '{}', ?)
                """,
                (11202, "11202", "2026-08-03T12:00:00+00:00"),
            )

            _migration_3406(connection)
            modes = {
                int(row["telegram_id"]): dict(row)
                for row in connection.execute(
                    """
                    SELECT telegram_id, mode, verified_at, verified_by
                    FROM shop_connection_modes
                    WHERE shop_id = 113982
                    """
                ).fetchall()
            }
        finally:
            connection.close()

        self.assertEqual(modes[11201]["mode"], "manager")
        self.assertEqual(
            modes[11201]["verified_at"],
            "2026-08-02T10:00:00+00:00",
        )
        self.assertEqual(int(modes[11201]["verified_by"]), 0)
        self.assertEqual(modes[11202]["mode"], "api")
        self.assertEqual(modes[11203]["mode"], "api")

    def test_full_manager_connection_auto_approves_after_both_checks(self) -> None:
        telegram_id = 934001
        shop_id = 934101
        calls: list[tuple[str, int, int | None]] = []
        answers: list[str] = []
        admin_notices: list[dict[str, object]] = []

        class FakeUser:
            id = telegram_id
            username = "auto-manager-test"
            first_name = "Auto"

        class FakeMessage:
            from_user = FakeUser()

        async def verify_openapi(_client: object, checked_shop_id: int) -> None:
            calls.append(("openapi", int(checked_shop_id), None))

        async def cabinet_visible(checked_shop_id: int) -> dict[str, object]:
            calls.append(("manager", int(checked_shop_id), None))
            return {"id": int(checked_shop_id), "title": "Auto shop"}

        async def finalize(
            checked_telegram_id: int,
            checked_shop_id: int,
            *,
            verified_by: int,
        ) -> dict[str, object]:
            calls.append(
                (
                    "finalize",
                    int(checked_shop_id),
                    int(verified_by),
                )
            )
            self.assertEqual(int(checked_telegram_id), telegram_id)
            return {
                "demo": {"status": "paid", "started": False},
                "base_access": "personal_api_plus_manager",
            }

        async def answer(_message: object, text: str, **_kwargs: object) -> None:
            answers.append(str(text))

        async def notify_admins(
            checked_telegram_id: int,
            **kwargs: object,
        ) -> None:
            admin_notices.append(
                {"telegram_id": int(checked_telegram_id), **kwargs}
            )

        with (
            patch.object(main, "STAFF_CONNECT_ENABLED", True),
            patch.object(main, "FBO_SERVICE_PHONE", "+998919977717"),
            patch.object(main, "upsert_from_message", return_value=telegram_id),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "get_fbo_cabinet_client", return_value=object()),
            patch.object(main, "subscription_access_level", return_value="paid"),
            patch.object(main, "_saved_user_token", return_value="personal-token"),
            patch.object(main, "UzumClient", return_value=object()),
            patch.object(main, "_verify_openapi_shop_access", verify_openapi),
            patch.object(main, "_cabinet_shop_visible", cabinet_visible),
            patch.object(main, "finalize_manager_connection", finalize),
            patch.object(main, "answer_message", answer),
            patch.object(main, "menu_for_message", return_value=None),
            patch.object(
                main,
                "notify_admins_connection_success",
                notify_admins,
            ),
        ):
            asyncio.run(
                main.connect_shop_by_staff(
                    FakeMessage(),
                    str(shop_id),
                )
            )

        approved = [
            row
            for row in main.list_manager_connection_requests("approved", 200)
            if int(row["telegram_id"]) == telegram_id
            and int(row["shop_id"]) == shop_id
        ]
        self.assertEqual(len(approved), 1)
        self.assertEqual(int(approved[0]["reviewed_by"]), 0)
        self.assertEqual(
            calls,
            [
                ("openapi", shop_id, None),
                ("manager", shop_id, None),
                ("finalize", shop_id, 0),
            ],
        )
        self.assertTrue(
            any("подтверждено автоматически" in text for text in answers)
        )
        self.assertEqual(len(admin_notices), 1)
        self.assertEqual(admin_notices[0]["telegram_id"], telegram_id)
        self.assertEqual(
            admin_notices[0]["connection_kind"],
            "manager_connected",
        )
        self.assertEqual(admin_notices[0]["default_shop_id"], shop_id)

    def test_verified_api_connection_notifies_admins(self) -> None:
        telegram_id = 934002
        shop_id = 934102
        notices: list[dict[str, object]] = []
        answers: list[str] = []
        events: list[str] = []
        saved = {"connected": False}

        class FakeUser:
            id = telegram_id
            username = "api-client"
            first_name = "API Client"

        class FakeMessage:
            from_user = FakeUser()
            chat = type("Chat", (), {"id": telegram_id, "type": "private"})()

            async def delete(self) -> None:
                events.append("deleted")

        class FakeState:
            async def get_data(self) -> dict[str, str]:
                return {"connection_target": "api"}

            async def clear(self) -> None:
                return None

        class FakeClient:
            async def get_shops(self) -> list[dict[str, object]]:
                return [{"id": shop_id, "title": "Verified API shop"}]

        async def notify_admins(
            checked_telegram_id: int,
            **kwargs: object,
        ) -> None:
            events.append("notified")
            notices.append({"telegram_id": checked_telegram_id, **kwargs})

        async def answer(_message: object, text: str, **_kwargs: object) -> None:
            answers.append(str(text))

        def save_connection(
            checked_telegram_id: int,
            _encrypted: str,
            _shops: list[dict[str, object]],
        ) -> int:
            self.assertEqual(checked_telegram_id, telegram_id)
            saved["connected"] = True
            return shop_id

        with (
            patch.object(main, "upsert_from_message", return_value=telegram_id),
            patch.object(main, "UzumClient", return_value=FakeClient()),
            patch.object(
                main.db,
                "has_uzum_connection",
                side_effect=lambda _telegram_id: saved["connected"],
                create=True,
            ),
            patch.object(
                main.db,
                "save_connection",
                side_effect=save_connection,
                create=True,
            ),
            patch.object(main, "get_user_language", return_value="ru"),
            patch.object(main, "activate_demo_after_connection", return_value={
                "status": "paid",
                "started": False,
            }),
            patch.object(main, "_clear_verified_uzum_access"),
            patch.object(main, "track_product_event"),
            patch.object(main, "notify_admins_connection_success", notify_admins),
            patch.object(main, "answer_message", answer),
            patch.object(main, "menu_for_message", return_value=None),
        ):
            asyncio.run(
                main.connect_token(
                    FakeMessage(),
                    "verified-api-token-longer-than-twenty",
                    FakeState(),
                )
            )

        self.assertTrue(saved["connected"])
        self.assertEqual(len(notices), 1)
        self.assertEqual(notices[0]["telegram_id"], telegram_id)
        self.assertEqual(notices[0]["connection_kind"], "api_connected")
        self.assertEqual(notices[0]["default_shop_id"], shop_id)
        self.assertFalse(bool(notices[0]["full_flow"]))
        self.assertEqual(events, ["deleted", "notified"])
        self.assertTrue(any("Магазин подключён" in text for text in answers))

    def test_replaced_api_key_suppresses_stale_access_warning(self) -> None:
        telegram_id = 934004
        shared_user_id = 934005
        shop_id = 72437
        old_token = "old-background-api-token"
        new_token = "new-verified-api-token"
        now_text = main._dt_to_db(main._utc_now()) or ""
        with main.db.connect() as connection:
            connection.execute(
                """
                CREATE TABLE IF NOT EXISTS users (
                    telegram_id INTEGER PRIMARY KEY,
                    username TEXT,
                    first_name TEXT,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    uzum_token_encrypted TEXT,
                    default_shop_id INTEGER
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
            connection.executemany(
                """
                INSERT INTO users (
                    telegram_id, username, first_name, created_at, updated_at,
                    uzum_token_encrypted, default_shop_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    uzum_token_encrypted = excluded.uzum_token_encrypted,
                    default_shop_id = excluded.default_shop_id,
                    updated_at = excluded.updated_at
                """,
                [
                    (
                        current_user_id,
                        f"stale-token-test-{current_user_id}",
                        "Stale",
                        now_text,
                        now_text,
                        main.cipher.encrypt(old_token),
                        shop_id,
                    )
                    for current_user_id in (telegram_id, shared_user_id)
                ],
            )
            connection.executemany(
                """
                INSERT OR REPLACE INTO shops (
                    telegram_id, shop_id, title, raw_json, updated_at
                ) VALUES (?, ?, ?, '{}', ?)
                """,
                [
                    (current_user_id, shop_id, "FELIZAT", now_text)
                    for current_user_id in (telegram_id, shared_user_id)
                ],
            )
            connection.commit()
        old_fingerprint = main.hashlib.sha256(
            old_token.encode("utf-8")
        ).hexdigest()
        group = {
            "watch_key": "qa-old-key-group",
            "shop_id": shop_id,
            "lang": "uz",
            "token_fingerprint": old_fingerprint,
            "telegram_ids": [telegram_id],
        }
        state = main._watcher_access_pause(
            "Sales watcher",
            group,
            RuntimeError(
                "Uzum API error 403: {'error': 'Shop is not available'}"
            ),
        )
        self.assertIsNotNone(state)
        assert state is not None
        self.assertEqual(
            main._access_incident_users(state, group),
            [telegram_id, shared_user_id],
        )
        self.assertEqual(
            main._enqueue_access_issue_notifications(state, group),
            2,
        )
        self.assertTrue(
            main._access_issue_notification_is_current(
                telegram_id,
                str(state["incident_id"]),
                shop_id,
            )
        )

        # The client saves a verified replacement while the old watcher and
        # its durable outbox notice are still in flight.
        with main.db.connect() as connection:
            connection.execute(
                """
                UPDATE users
                SET uzum_token_encrypted = ?, updated_at = ?
                WHERE telegram_id = ?
                """,
                (main.cipher.encrypt(new_token), now_text, telegram_id),
            )
            connection.commit()
        discarded = main._discard_replaced_token_access_notifications(
            telegram_id,
            new_token,
        )

        self.assertEqual(discarded, 1)
        self.assertEqual(
            main._access_incident_users(state, group),
            [shared_user_id],
        )
        self.assertFalse(
            main._access_issue_notification_is_current(
                telegram_id,
                str(state["incident_id"]),
                shop_id,
            )
        )
        self.assertTrue(
            main._access_issue_notification_is_current(
                shared_user_id,
                str(state["incident_id"]),
                shop_id,
            )
        )
        with main.db.connect() as connection:
            notice = connection.execute(
                """
                SELECT status, last_error
                FROM notification_outbox
                WHERE telegram_id = ? AND event_type = 'access_issue'
                  AND event_key = ?
                """,
                (telegram_id, str(state["incident_id"])),
            ).fetchone()
            shared_notice = connection.execute(
                """
                SELECT status
                FROM notification_outbox
                WHERE telegram_id = ? AND event_type = 'access_issue'
                  AND event_key = ?
                """,
                (shared_user_id, str(state["incident_id"])),
            ).fetchone()
        self.assertIsNotNone(notice)
        assert notice is not None
        self.assertEqual(str(notice["status"]), "dead")
        self.assertEqual(str(notice["last_error"]), "access_token_replaced")
        self.assertIsNotNone(shared_notice)
        assert shared_notice is not None
        self.assertEqual(str(shared_notice["status"]), "pending")
        with main.db.connect() as connection:
            connection.execute(
                "DELETE FROM notification_outbox WHERE telegram_id IN (?, ?)",
                (telegram_id, shared_user_id),
            )
            connection.execute(
                "DELETE FROM uzum_access_pause WHERE incident_id = ?",
                (str(state["incident_id"]),),
            )
            connection.execute(
                "DELETE FROM shops WHERE telegram_id IN (?, ?)",
                (telegram_id, shared_user_id),
            )
            connection.execute(
                "DELETE FROM users WHERE telegram_id IN (?, ?)",
                (telegram_id, shared_user_id),
            )
            connection.commit()

    def test_connection_notice_contains_client_shop_and_no_secrets(self) -> None:
        telegram_id = 934003
        delivered: list[tuple[int, str, str]] = []

        async def deliver(
            admin_id: int,
            text: str,
            *,
            event_key: str,
            **_kwargs: object,
        ) -> bool:
            delivered.append((admin_id, text, event_key))
            return True

        with (
            patch.object(main, "all_admin_ids", return_value={700001, 700002}),
            patch.object(
                main.db,
                "get_user",
                return_value={
                    "username": "seller_test",
                    "first_name": "Seller <Test>",
                },
                create=True,
            ),
            patch.object(
                main,
                "has_admin_permission",
                side_effect=lambda admin_id, permission: (
                    admin_id == 700001 and permission == "connections.view"
                ),
            ),
            patch.object(main, "subscription_access_level", return_value="trial"),
            patch.object(main, "ensure_subscription", return_value={
                "trial_until": "2026-08-07T12:00:00+00:00",
            }),
            patch.object(main, "get_user_language", return_value="uz"),
            patch.object(main, "send_critical_client_message", deliver),
        ):
            asyncio.run(
                main.notify_admins_connection_success(
                    telegram_id,
                    connection_kind="manager_connected",
                    shops=[{"id": 55123, "title": "Mama & Baby"}],
                    default_shop_id=55123,
                    event_key="connection:manager:77",
                )
            )

        self.assertEqual(len(delivered), 1)
        admin_id, text, event_key = delivered[0]
        self.assertEqual(admin_id, 700001)
        self.assertEqual(event_key, "admin:connection:manager:77")
        self.assertIn("Seller &lt;Test&gt;", text)
        self.assertIn("@seller_test", text)
        self.assertIn("Mama &amp; Baby", text)
        self.assertIn("<code>55123</code>", text)
        self.assertIn("Mijoz tili: <b>UZ</b>", text)
        self.assertNotIn("API-ключ:", text)
        self.assertNotIn("token", text.lower())

    def test_private_report_paths_never_collide_under_parallel_load(self) -> None:
        paths: list[str] = []
        modes: list[int] = []
        lock = threading.Lock()

        def create(index: int) -> None:
            with private_artifact_workspace(
                telegram_id=1000 + index,
                shop_id=5000 + (index % 3),
                purpose="daily",
            ) as workspace:
                target = artifact_path(workspace, "SellerPro_daily.xlsx")
                target.write_text(f"owner={index}", encoding="utf-8")
                with lock:
                    paths.append(str(target))
                    modes.append(target.stat().st_mode & 0o777)
                self.assertEqual(
                    target.read_text(encoding="utf-8"),
                    f"owner={index}",
                )

        with ThreadPoolExecutor(max_workers=20) as executor:
            list(executor.map(create, range(100)))

        self.assertEqual(len(paths), 100)
        self.assertEqual(len(set(paths)), 100)
        self.assertEqual(set(modes), {0o600})

    def test_excel_and_log_values_are_neutralized(self) -> None:
        payload = {
            "title": "=HYPERLINK(\"https://evil.invalid\",\"x\")",
            "sku": "+2+3",
            "nested": ["-1+1", "@SUM(A1:A2)", "normal"],
        }
        safe = excel_safe_data(payload)
        self.assertTrue(safe["title"].startswith("'="))
        self.assertTrue(safe["sku"].startswith("'+"))
        self.assertTrue(safe["nested"][0].startswith("'-"))
        self.assertTrue(safe["nested"][1].startswith("'@"))
        self.assertEqual(safe["nested"][2], "normal")
        redacted = redact_sensitive(
            "Authorization: Bearer abcdefghijklmnop token=secret-value"
        )
        self.assertNotIn("abcdefghijklmnop", redacted)
        self.assertNotIn("secret-value", redacted)

    def test_durable_fbs_cursor_survives_restart_and_deduplicates(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            database = Path(folder) / "events.db"

            def connect() -> sqlite3.Connection:
                connection = sqlite3.connect(database)
                connection.row_factory = sqlite3.Row
                return connection

            apply_release_migrations(connect)
            with connect() as connection:
                connection.execute(
                    """
                    CREATE TABLE notification_outbox (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        event_type TEXT NOT NULL,
                        telegram_id INTEGER NOT NULL,
                        shop_id INTEGER NOT NULL,
                        event_key TEXT NOT NULL,
                        payload_json TEXT NOT NULL,
                        status TEXT NOT NULL,
                        attempts INTEGER NOT NULL,
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL,
                        UNIQUE(event_type, telegram_id, shop_id, event_key)
                    )
                    """
                )
                connection.commit()

            key_for = lambda item: str(item["id"])
            baseline, initial = durable_fbs_snapshot(
                connect,
                telegram_id=11,
                shop_id=22,
                items=[{"id": "A"}],
                key_for=key_for,
            )
            self.assertFalse(baseline)
            self.assertEqual(initial, [])

            initialized, new_items = durable_fbs_snapshot(
                connect,
                telegram_id=11,
                shop_id=22,
                items=[{"id": "B"}, {"id": "A"}],
                key_for=key_for,
            )
            self.assertTrue(initialized)
            self.assertEqual(new_items, [{"id": "B"}])
            durable_fbs_snapshot(
                connect,
                telegram_id=11,
                shop_id=22,
                items=[{"id": "B"}, {"id": "A"}],
                key_for=key_for,
            )
            with connect() as connection:
                outbox_count = connection.execute(
                    "SELECT COUNT(*) FROM notification_outbox"
                ).fetchone()[0]
            self.assertEqual(outbox_count, 1)

    def test_first_fbs_scan_recovers_only_fresh_orders(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            database = Path(folder) / "lookback.db"

            def connect() -> sqlite3.Connection:
                connection = sqlite3.connect(database)
                connection.row_factory = sqlite3.Row
                return connection

            apply_release_migrations(connect)
            with connect() as connection:
                connection.execute(
                    """
                    CREATE TABLE notification_outbox (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        event_type TEXT NOT NULL,
                        telegram_id INTEGER NOT NULL,
                        shop_id INTEGER NOT NULL,
                        event_key TEXT NOT NULL,
                        payload_json TEXT NOT NULL,
                        status TEXT NOT NULL,
                        attempts INTEGER NOT NULL,
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL,
                        UNIQUE(event_type, telegram_id, shop_id, event_key)
                    )
                    """
                )
                connection.commit()
            current = datetime(2026, 7, 28, 10, tzinfo=timezone.utc)
            initialized, recovered = durable_fbs_snapshot(
                connect,
                telegram_id=1,
                shop_id=2,
                items=[
                    {"id": "fresh", "at": current - timedelta(minutes=5)},
                    {"id": "old", "at": current - timedelta(days=2)},
                    {"id": "unknown", "at": None},
                ],
                key_for=lambda item: str(item["id"]),
                event_time_for=lambda item: item.get("at"),
                initial_lookback_seconds=3600,
                now=current,
            )
            self.assertFalse(initialized)
            self.assertEqual([item["id"] for item in recovered], ["fresh"])
            with connect() as connection:
                keys = [
                    row[0]
                    for row in connection.execute(
                        "SELECT event_key FROM notification_outbox"
                    ).fetchall()
                ]
            self.assertEqual(keys, ["fresh"])

    def test_roles_are_least_privilege_and_audited(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            database = Path(folder) / "roles.db"

            def connect() -> sqlite3.Connection:
                connection = sqlite3.connect(database)
                connection.row_factory = sqlite3.Row
                return connection

            with patch.dict(
                os.environ,
                {
                    "OWNER_IDS": "900001",
                    "OPERATIONS_IDS": "900002",
                    "BILLING_IDS": "900003",
                    "SECURITY_IDS": "",
                    "SUPPORT_IDS": "",
                    "MANAGER_IDS": "",
                    "ADMIN_IDS": "",
                },
                clear=False,
            ):
                access = AccessControl(connect)
                self.assertTrue(access.has(900001, "roles.manage"))
                self.assertTrue(access.has(900002, "broadcast.manage"))
                self.assertFalse(access.has(900002, "payments.decide"))
                self.assertTrue(access.has(900003, "payments.decide"))
                self.assertFalse(access.has(900003, "broadcast.manage"))
                access.set_role(
                    actor_id=900001,
                    telegram_id=900004,
                    role="support",
                    enabled=True,
                )
                self.assertTrue(access.has(900004, "connections.view"))
            with connect() as connection:
                audit_count = connection.execute(
                    "SELECT COUNT(*) FROM admin_audit_log"
                ).fetchone()[0]
            self.assertEqual(audit_count, 1)

    def test_manager_revoke_preserves_api_mode_and_erases_review_copy(self) -> None:
        telegram_id = 880034
        shop_id = 990034
        main.init_cabinet_review_tables()
        main.set_shop_connection_mode(
            telegram_id,
            shop_id,
            main.CONNECTION_MODE_MANAGER,
            verified_by=telegram_id,
        )
        main._upsert_cabinet_review_record(
            telegram_id,
            shop_id,
            {
                "reviewId": "revoke-test",
                "rating": 1,
                "comment": "Проверка удаления",
            },
            seller_id="1",
            source_path="/seller/product-reviews",
            mark_seen=True,
        )
        revoked = main.revoke_manager_access_for_user(telegram_id)
        self.assertEqual(revoked, [shop_id])
        self.assertEqual(
            main.get_shop_connection_mode(telegram_id, shop_id),
            main.CONNECTION_MODE_API,
        )
        with main.db.connect() as connection:
            review_count = connection.execute(
                """
                SELECT COUNT(*) FROM cabinet_review_items
                WHERE telegram_id = ? AND shop_id = ?
                """,
                (telegram_id, shop_id),
            ).fetchone()[0]
        self.assertEqual(review_count, 0)

    def test_scheduler_allows_foreground_to_overtake_waiting_worker(self) -> None:
        async def scenario() -> list[str]:
            scheduler = PriorityRequestScheduler(
                min_interval=0.04,
                max_concurrent=2,
            )
            await scheduler.wait("token", priority=0)
            completed: list[str] = []

            async def wait_for(name: str, priority: int) -> None:
                await scheduler.wait("token", priority=priority)
                completed.append(name)

            low = asyncio.create_task(wait_for("worker", 20))
            await asyncio.sleep(0.005)
            high = asyncio.create_task(wait_for("client", 0))
            await asyncio.gather(low, high)
            return completed

        self.assertEqual(asyncio.run(scenario()), ["client", "worker"])

    def test_uzum_rate_limit_honors_retry_after_and_records_metrics(self) -> None:
        class RateLimitError(RuntimeError):
            status = 429
            retry_after = 0.01

        class Client:
            headers = {"Authorization": "qa-rate-limit-token"}

            def __init__(self) -> None:
                self.calls = 0

            async def _request_transport(self, *args, **kwargs):
                self.calls += 1
                if self.calls == 1:
                    raise RateLimitError("Uzum API error 429")
                return {"ok": True}

        async def scenario() -> tuple[dict[str, object], int]:
            client = Client()
            scheduler = PriorityRequestScheduler(
                min_interval=0,
                max_concurrent=2,
            )
            metrics = ApiMetrics(max_samples=100)
            with (
                patch.object(main, "_UZUM_API_SCHEDULER", scheduler),
                patch.object(main, "_UZUM_API_METRICS", metrics),
                patch.object(main, "UZUM_API_429_RETRIES", 1),
                patch.object(main, "UZUM_API_429_BASE_DELAY_SECONDS", 0.01),
                patch.object(main, "UZUM_API_429_MAX_DELAY_SECONDS", 0.05),
                patch.object(main.random, "uniform", return_value=0),
            ):
                result = await main._rate_limited_uzum_request(
                    client,
                    "GET",
                    "/v1/shops",
                )
            self.assertEqual(result, {"ok": True})
            return metrics.snapshot(window_seconds=3600), client.calls

        metrics, calls = asyncio.run(scenario())
        self.assertEqual(calls, 2)
        self.assertEqual(metrics["count"], 2)
        self.assertEqual(metrics["statuses"], {429: 1, 200: 1})

    def test_supervisor_restarts_failed_worker(self) -> None:
        async def scenario() -> tuple[int, list[str]]:
            calls = 0
            healthy = asyncio.Event()
            states: list[str] = []

            async def worker() -> None:
                nonlocal calls
                calls += 1
                if calls == 1:
                    raise RuntimeError("temporary")
                healthy.set()
                await asyncio.Event().wait()

            supervisor = BackgroundSupervisor(
                state_callback=lambda _name, state, _details: states.append(state),
                min_backoff=0.01,
                max_backoff=0.02,
            )
            supervisor.start("qa-worker", worker)
            await asyncio.wait_for(healthy.wait(), timeout=1)
            await supervisor.shutdown()
            return calls, states

        calls, states = asyncio.run(scenario())
        self.assertGreaterEqual(calls, 2)
        self.assertIn("failed", states)
        self.assertIn("stopped", states)

    def test_critical_client_message_survives_transient_telegram_failure(self) -> None:
        class DeliveryBot:
            def __init__(self, *, fail: bool) -> None:
                self.fail = fail
                self.messages: list[tuple[int, str]] = []

            async def send_message(
                self,
                chat_id: int,
                text: str,
                *args,
                **kwargs,
            ) -> None:
                if self.fail:
                    raise RuntimeError("temporary Telegram outage")
                self.messages.append((int(chat_id), str(text)))

        telegram_id = 880341
        event_key = "qa-critical-r34"
        text = "✅ Подключение подтверждено"
        main.init_release_watch_tables()
        with main.db.connect() as connection:
            connection.execute("DELETE FROM notification_outbox")
            connection.commit()
        original_bot = main.bot
        try:
            main.bot = DeliveryBot(fail=True)
            first = asyncio.run(
                main.send_critical_client_message(
                    telegram_id,
                    text,
                    event_key=event_key,
                )
            )
            duplicate = asyncio.run(
                main.send_critical_client_message(
                    telegram_id,
                    text,
                    event_key=event_key,
                )
            )
            self.assertTrue(first)
            self.assertTrue(duplicate)
            with main.db.connect() as connection:
                rows = connection.execute(
                    """
                    SELECT status, payload_json
                    FROM notification_outbox
                    WHERE event_type = 'system_message'
                      AND telegram_id = ?
                      AND event_key = ?
                    """,
                    (telegram_id, event_key),
                ).fetchall()
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["status"], "pending")

            success_bot = DeliveryBot(fail=False)
            main.bot = success_bot
            asyncio.run(main._deliver_pending_notifications())
            self.assertEqual(success_bot.messages, [(telegram_id, text)])
            with main.db.connect() as connection:
                status = connection.execute(
                    """
                    SELECT status
                    FROM notification_outbox
                    WHERE event_type = 'system_message'
                      AND telegram_id = ?
                      AND event_key = ?
                    """,
                    (telegram_id, event_key),
                ).fetchone()[0]
            self.assertEqual(status, "sent")
        finally:
            main.bot = original_bot

    def test_one_outbox_failure_does_not_strand_next_claimed_row(self) -> None:
        class PartialFailureBot:
            def __init__(self, failed_user: int) -> None:
                self.failed_user = failed_user
                self.messages: list[tuple[int, str]] = []

            async def send_message(
                self,
                chat_id: int,
                text: str,
                *args,
                **kwargs,
            ) -> None:
                if int(chat_id) == self.failed_user:
                    raise RuntimeError("one malformed delivery")
                self.messages.append((int(chat_id), str(text)))

        first_user = 880342
        second_user = 880343
        main.init_release_watch_tables()
        with main.db.connect() as connection:
            connection.execute("DELETE FROM notification_outbox")
            connection.commit()

        def cleanup_notification_rows() -> None:
            with main.db.connect() as connection:
                connection.execute(
                    "DELETE FROM notification_outbox WHERE telegram_id IN (?, ?)",
                    (first_user, second_user),
                )
                connection.commit()

        self.addCleanup(cleanup_notification_rows)
        self.assertTrue(
            main._enqueue_system_message(first_user, "qa-batch-first", "first")
        )
        self.assertTrue(
            main._enqueue_system_message(second_user, "qa-batch-second", "second")
        )

        original_bot = main.bot
        try:
            delivery_bot = PartialFailureBot(first_user)
            main.bot = delivery_bot
            asyncio.run(main._deliver_pending_notifications())
        finally:
            main.bot = original_bot

        self.assertEqual(delivery_bot.messages, [(second_user, "second")])
        with main.db.connect() as connection:
            rows = connection.execute(
                """
                SELECT telegram_id, status, attempts
                FROM notification_outbox
                ORDER BY id
                """
            ).fetchall()
        self.assertEqual(
            [tuple(row) for row in rows],
            [
                (first_user, "pending", 1),
                (second_user, "sent", 0),
            ],
        )

    def test_real_token_cipher_supports_rotation_and_legacy_ciphertext(self) -> None:
        script = """
from cryptography.fernet import Fernet
from db import TokenCipher
k_new = Fernet.generate_key().decode()
k_old = Fernet.generate_key().decode()
old = TokenCipher(k_old)
legacy = old.encrypt("seller-secret")
rotating = TokenCipher(k_new + "," + k_old)
assert rotating.decrypt(legacy) == "seller-secret"
fresh = rotating.encrypt("seller-secret")
assert fresh.startswith("k1:")
assert rotating.decrypt(fresh) == "seller-secret"
print("ok")
"""
        environment = dict(os.environ)
        environment["PYTHONPATH"] = str(ROOT)
        result = subprocess.run(
            [sys.executable, "-c", script],
            cwd=ROOT,
            env=environment,
            check=True,
            capture_output=True,
            text=True,
        )
        self.assertEqual(result.stdout.strip(), "ok")

    def test_health_and_manager_approval_handlers_are_not_interleaved(self) -> None:
        health = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("admin_health"),
        ) or ""
        self.assertNotIn("request_id", health)
        self.assertNotIn("demo_activation", health)
        approval = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("manager_connection_admin_callback"),
        ) or ""
        self.assertIn('action="connection.approved"', approval)
        self.assertIn("mark_trial_notice_sent", approval)

    def test_web_bridge_excludes_secrets_and_uses_expiring_nonce(self) -> None:
        payload = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_web_payload_for"),
        ) or ""
        signed_url = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_web_signed_url"),
        ) or ""
        self.assertNotIn("uzum_token_encrypted", payload)
        self.assertNotIn("unit_costs", payload)
        self.assertIn('"exp"', signed_url)
        self.assertIn('"nonce"', signed_url)
        self.assertIn("create_web_nonce", signed_url)

    def test_container_is_non_root_allowlisted_and_secret_safe(self) -> None:
        dockerfile = (ROOT / "Dockerfile").read_text(encoding="utf-8")
        dockerignore = (ROOT / ".dockerignore").read_text(encoding="utf-8")
        compose = (ROOT / "docker-compose.yml").read_text(encoding="utf-8")
        self.assertIn("@sha256:", dockerfile)
        self.assertIn("USER 10001:10001", dockerfile)
        self.assertNotIn("COPY . .", dockerfile)
        self.assertIn("--require-hashes", dockerfile)
        self.assertIn("HEALTHCHECK", dockerfile)
        for protected in (".env", "data", "*.db", "*.log"):
            self.assertIn(protected, dockerignore)
        self.assertIn("read_only: true", compose)
        self.assertIn("no-new-privileges:true", compose)
        self.assertIn("cap_drop:", compose)

    def test_live_booking_requires_two_independent_flags(self) -> None:
        self.assertIn("FBO_BOOKING_LIVE_ACK", MAIN_SOURCE)
        self.assertIn("R34-I-ACCEPT-LIVE-BOOKING-RISK", MAIN_SOURCE)
        self.assertFalse(main.FBO_BOOKING_LIVE_ENABLED)

    def test_broadcast_is_previewed_persistent_and_confirmed(self) -> None:
        source = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("admin_broadcast"),
        ) or ""
        confirm = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_confirm_broadcast_campaign"),
        ) or ""
        worker = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("broadcast_campaign_worker_loop"),
        ) or ""
        self.assertIn("_begin_broadcast", source)
        self.assertIn("broadcast_recipients", confirm)
        self.assertIn("status = 'confirmed'", confirm)
        self.assertIn("_process_broadcast_campaign", worker)
        create = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_create_broadcast_campaign"),
        ) or ""
        process = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_process_broadcast_campaign"),
        ) or ""
        self.assertIn("body_ru", create)
        self.assertIn("body_uz", create)
        self.assertIn('target_language == "uz"', process)

    def test_api_broadcast_cta_reuses_existing_connection_flow(self) -> None:
        helper = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_broadcast_api_button_markup"),
        ) or ""
        process = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("_process_broadcast_campaign"),
        ) or ""

        self.assertIn('callback_data="conn:api"', helper)
        self.assertIn("🔗 Подключить API", helper)
        self.assertIn("🔗 API’ni ulash", helper)
        self.assertIn("_broadcast_body_for_delivery", process)
        self.assertIn("action_markup", process)

        ru_markup = main._broadcast_api_button_markup(
            "ru",
            "Текст рассылки\n\n🔗 Подключить API",
        )
        self.assertIsNotNone(ru_markup)
        ru_button = ru_markup.inline_keyboard[0][0]
        self.assertEqual(ru_button.callback_data, "conn:api")
        self.assertEqual(ru_button.text, "🔗 Подключить API")
        self.assertNotIn(
            "🔗 Подключить API",
            main._broadcast_body_for_delivery("Текст\n🔗 Подключить API"),
        )

        uz_markup = main._broadcast_api_button_markup(
            "uz",
            "Eslatma\n\n🔗 API’ni ulash",
        )
        self.assertIsNotNone(uz_markup)
        uz_button = uz_markup.inline_keyboard[0][0]
        self.assertEqual(uz_button.callback_data, "conn:api")
        self.assertEqual(uz_button.text, "🔗 API’ni ulash")
        self.assertIsNotNone(
            main._broadcast_api_button_markup("uz", "🔗 APIʼni ulash")
        )
        self.assertIsNone(
            main._broadcast_api_button_markup(
                "ru",
                "Нажмите 🔗 Подключить API, чтобы продолжить",
            )
        )
        self.assertIsNone(main._broadcast_api_button_markup("ru", "Обычная рассылка"))

        with patch.object(main, "_broadcast_candidates", return_value=[]):
            preview = main._broadcast_preview_text(
                {
                    "body_ru": "Текст\n🔗 Подключить API",
                    "body_uz": "Matn\n🔗 API’ni ulash",
                    "audience": "all",
                    "language": "all",
                }
            )
        self.assertIn("Кнопка подключения API: RU ✅ · UZ ✅", preview)

    def test_top_level_definitions_are_not_shadowed(self) -> None:
        tree = ast.parse(MAIN_SOURCE)
        seen: set[str] = set()
        duplicates: set[str] = set()
        for node in tree.body:
            if isinstance(
                node,
                (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef),
            ):
                if node.name in seen:
                    duplicates.add(node.name)
                seen.add(node.name)
        self.assertEqual(duplicates, set())

    def test_client_paths_do_not_expose_raw_api_payloads(self) -> None:
        for name in (
            "_format_sales_details",
            "fbo_invoices",
            "fbo_invoice_products",
        ):
            source = ast.get_source_segment(
                MAIN_SOURCE,
                _last_function(name),
            ) or ""
            self.assertNotIn("compact_json_preview", source)
        debug = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("debug_product"),
        ) or ""
        self.assertIn("owner_only", debug)
        self.assertIn("redact_sensitive", debug)

    def test_review_templates_make_no_unverifiable_promises(self) -> None:
        negative = "\n".join(
            main._review_reply_suggestions(
                {"rating": 1, "comment": "плохое качество"},
                "ru",
            )
        ).lower()
        for forbidden in (
            "проверим",
            "усилим контроль",
            "обязательно учтём",
            "постараемся",
        ):
            self.assertNotIn(forbidden, negative)

    def test_today_dashboard_shows_known_profit_and_no_duplicate_summary_button(
        self,
    ) -> None:
        telegram_id = 880342
        shop_id = 990342
        original_default_shop = getattr(
            main.db,
            "get_default_shop_id",
            None,
        )
        original_language = main.get_user_language
        main.db.get_default_shop_id = lambda _telegram_id: shop_id
        main.get_user_language = lambda _telegram_id: "ru"
        try:
            main.init_cabinet_review_tables()
            main._save_dashboard_sales_cache(
                telegram_id,
                shop_id,
                [
                    {
                        "orderId": "QA-1",
                        "date": datetime.now(main.UZT).isoformat(),
                        "status": "DELIVERED",
                        "quantity": 2,
                        "sellerPrice": 100_000,
                        "sellerProfit": 160_000,
                        "purchasePrice": 60_000,
                        "skuId": "QA-SKU",
                        "productTitle": "QA Product",
                    }
                ],
            )
            text = main._today_dashboard_text(telegram_id)
        finally:
            if original_default_shop is None:
                delattr(main.db, "get_default_shop_id")
            else:
                main.db.get_default_shop_id = original_default_shop
            main.get_user_language = original_language
        self.assertIn("📈 Прибыль:", text)
        self.assertIn("40 000", text)
        sales_more_labels = {
            button.text
            for row in main.SALES_MORE_MENU_RU.keyboard
            for button in row
        }
        self.assertNotIn("📊 Бизнес-сводка", sales_more_labels)

    def test_long_operation_has_real_cancel_task(self) -> None:
        tree = ast.parse(MAIN_SOURCE)
        middleware_node = next(
            node
            for node in tree.body
            if isinstance(node, ast.ClassDef)
            and node.name == "UserConcurrencyMiddleware"
        )
        middleware = ast.get_source_segment(
            MAIN_SOURCE,
            middleware_node,
        ) or ""
        cancel = ast.get_source_segment(
            MAIN_SOURCE,
            _last_function("cancel_active_user_operation"),
        ) or ""
        self.assertIn("_ACTIVE_USER_TASKS", middleware)
        self.assertIn("task.cancel()", cancel)

    def test_config_and_release_context_validators_pass(self) -> None:
        environment = dict(os.environ)
        commands = (
            [
                sys.executable,
                "qa/validate_config.py",
                "--schema",
                "config.schema.json",
                "--example",
                ".env.example",
            ],
            [sys.executable, "qa/inspect_release_context.py"],
        )
        for command in commands:
            subprocess.run(
                command,
                cwd=ROOT,
                env=environment,
                check=True,
                capture_output=True,
                text=True,
            )


if __name__ == "__main__":
    unittest.main(verbosity=2)
