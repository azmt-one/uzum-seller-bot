from __future__ import annotations

import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace

from loss_history import r93_outbox_claim as outbox


class _Db:
    def __init__(self, path: Path) -> None:
        self.path = str(path)

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path, timeout=5)
        connection.row_factory = sqlite3.Row
        return connection


def _dt_to_db(value: datetime | None) -> str | None:
    return value.isoformat() if value is not None else None


class R93OutboxClaimTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / "outbox.db"
        self.db = _Db(self.path)
        self.now = datetime(2026, 8, 20, 10, 0, tzinfo=timezone.utc)
        self.module = SimpleNamespace(
            db=self.db,
            _utc_now=lambda: self.now,
            _dt_to_db=_dt_to_db,
        )
        with self.db.connect() as connection:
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
                    attempts INTEGER NOT NULL DEFAULT 0,
                    next_attempt_at TEXT,
                    last_error TEXT,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            connection.commit()

    def tearDown(self) -> None:
        self.temp.cleanup()

    def _insert(
        self,
        event_key: str,
        *,
        status: str = "pending",
        updated_at: datetime | None = None,
        telegram_id: int = 1001,
    ) -> int:
        timestamp = _dt_to_db(updated_at or self.now) or ""
        with self.db.connect() as connection:
            cursor = connection.execute(
                """
                INSERT INTO notification_outbox (
                    event_type, telegram_id, shop_id, event_key, payload_json,
                    status, attempts, created_at, updated_at
                ) VALUES ('sale', ?, 41000, ?, '{}', ?, 0, ?, ?)
                """,
                (int(telegram_id), event_key, status, timestamp, timestamp),
            )
            connection.commit()
            return int(cursor.lastrowid)

    def _row(self, notification_id: int) -> sqlite3.Row:
        with self.db.connect() as connection:
            row = connection.execute(
                "SELECT * FROM notification_outbox WHERE id = ?",
                (notification_id,),
            ).fetchone()
        assert row is not None
        return row

    def _status(self, notification_id: int) -> str:
        return str(self._row(notification_id)["status"])

    def test_second_process_cannot_claim_row_already_processing(self) -> None:
        first_id = self._insert("order:1")
        second_id = self._insert("order:2")

        first = outbox.claim_pending_notifications(self.module, 1)
        second = outbox.claim_pending_notifications(self.module, 1)

        self.assertEqual([row["id"] for row in first], [first_id])
        self.assertEqual([row["id"] for row in second], [second_id])
        self.assertEqual(self._status(first_id), "processing")
        self.assertEqual(self._status(second_id), "processing")

    def test_stale_processing_claim_is_recovered_after_lease(self) -> None:
        stale = self.now - timedelta(seconds=outbox.PROCESSING_LEASE_SECONDS + 1)
        notification_id = self._insert(
            "stale:1",
            status="processing",
            updated_at=stale,
        )

        claimed = outbox.claim_pending_notifications(self.module, 10)

        self.assertEqual([row["id"] for row in claimed], [notification_id])
        self.assertEqual(self._status(notification_id), "processing")

    def test_fresh_processing_claim_is_not_stolen(self) -> None:
        processing_id = self._insert("fresh:1", status="processing")
        pending_id = self._insert("pending:1", status="pending")

        claimed = outbox.claim_pending_notifications(self.module, 10)

        self.assertEqual([row["id"] for row in claimed], [pending_id])
        self.assertEqual(self._status(processing_id), "processing")

    def test_blocked_user_processing_rows_are_finalized_dead(self) -> None:
        blocked_processing = self._insert(
            "blocked:processing",
            status="processing",
            telegram_id=2002,
        )
        other_processing = self._insert(
            "other:processing",
            status="processing",
            telegram_id=3003,
        )
        pending_same_user = self._insert(
            "blocked:pending",
            status="pending",
            telegram_id=2002,
        )

        changed = outbox.finalize_blocked_processing(self.module, 2002)

        self.assertEqual(changed, 1)
        blocked_row = self._row(blocked_processing)
        self.assertEqual(blocked_row["status"], "dead")
        self.assertIsNone(blocked_row["next_attempt_at"])
        self.assertEqual(
            blocked_row["last_error"],
            "telegram_delivery_blocked_processing",
        )
        self.assertEqual(self._status(other_processing), "processing")
        # The original main.py blocker owns pending-row cleanup; this helper is
        # deliberately scoped only to the new processing state.
        self.assertEqual(self._status(pending_same_user), "pending")


if __name__ == "__main__":
    unittest.main()
