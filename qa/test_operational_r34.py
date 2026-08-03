from __future__ import annotations

import os
import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest.mock import patch

from app.analytics import product_metrics_snapshot, record_event
from app.healthcheck import DEFAULT_REQUIRED_WORKERS, main as healthcheck_main
from app.observability import persist_worker_state
from app.release_r34 import (
    apply_release_migrations,
    consume_web_nonce,
    create_web_nonce,
    loss_event_revision_key,
)


class OperationalR34Tests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory(
            prefix="sellerpro_health_test_"
        )
        self.database_path = Path(self.temporary.name) / "health.db"

        def connect() -> sqlite3.Connection:
            connection = sqlite3.connect(self.database_path)
            connection.row_factory = sqlite3.Row
            return connection

        self.connect = connect
        apply_release_migrations(self.connect)

    def tearDown(self) -> None:
        self.temporary.cleanup()

    def _record_all_healthy(self) -> None:
        for worker_name in DEFAULT_REQUIRED_WORKERS:
            persist_worker_state(
                self.connect,
                worker_name,
                "healthy",
                {"restarts": 0},
            )

    def _health(self) -> int:
        with patch.dict(
            os.environ,
            {
                "DB_PATH": str(self.database_path),
                "HEALTH_REQUIRED_WORKERS": ",".join(
                    sorted(DEFAULT_REQUIRED_WORKERS)
                ),
                "HEALTH_WORKER_MAX_AGE_SECONDS": "300",
            },
            clear=False,
        ):
            return healthcheck_main()

    def test_healthcheck_accepts_complete_fresh_worker_state(self) -> None:
        self._record_all_healthy()
        self.assertEqual(self._health(), 0)

    def test_healthcheck_rejects_missing_failed_and_stale_workers(self) -> None:
        self._record_all_healthy()
        with self.connect() as connection:
            connection.execute(
                "DELETE FROM worker_health WHERE worker_name = 'reviews_watch'"
            )
            connection.commit()
        self.assertEqual(self._health(), 1)

        persist_worker_state(
            self.connect,
            "reviews_watch",
            "failed",
            {"error": "qa failure"},
        )
        self.assertEqual(self._health(), 1)

        persist_worker_state(
            self.connect,
            "reviews_watch",
            "healthy",
            {},
        )
        stale = (
            datetime.now(timezone.utc) - timedelta(hours=1)
        ).isoformat(timespec="seconds")
        with self.connect() as connection:
            connection.execute(
                """
                UPDATE worker_health
                SET updated_at = ?
                WHERE worker_name = 'reviews_watch'
                """,
                (stale,),
            )
            connection.commit()
        self.assertEqual(self._health(), 1)

    def test_healthcheck_rejects_incomplete_migration_history(self) -> None:
        self._record_all_healthy()
        with self.connect() as connection:
            connection.execute(
                "DELETE FROM schema_migrations WHERE version = 3405"
            )
            connection.commit()
        self.assertEqual(self._health(), 1)

    def test_product_funnel_records_first_value_and_trial_to_paid(self) -> None:
        telegram_id = 740034
        for event_name in (
            "bot.started",
            "language.selected",
            "connection_method.selected",
            "shop.api_connected",
            "trial.started",
        ):
            record_event(
                self.connect,
                telegram_id=telegram_id,
                shop_id=113982,
                event_name=event_name,
            )
        record_event(
            self.connect,
            telegram_id=telegram_id,
            shop_id=113982,
            event_name="dashboard.today.opened",
            properties={"access_level": "trial"},
            first_value=True,
        )
        record_event(
            self.connect,
            telegram_id=telegram_id,
            event_name="subscription.payment_approved",
        )

        metrics = product_metrics_snapshot(self.connect)
        self.assertEqual(metrics["events"]["shop.api_connected"], 1)
        self.assertEqual(metrics["first_value_users"], 1)
        self.assertEqual(metrics["trial_users"], 1)
        self.assertEqual(metrics["trial_to_paid_users"], 1)
        self.assertEqual(
            metrics["features_by_access"][
                "dashboard.today.opened:trial"
            ],
            1,
        )

    def test_web_nonce_is_scoped_expiring_and_one_time(self) -> None:
        nonce = create_web_nonce(
            self.connect,
            telegram_id=550034,
            ttl_seconds=60,
        )
        self.assertFalse(
            consume_web_nonce(
                self.connect,
                telegram_id=550035,
                nonce=nonce,
            )
        )
        self.assertTrue(
            consume_web_nonce(
                self.connect,
                telegram_id=550034,
                nonce=nonce,
            )
        )
        self.assertFalse(
            consume_web_nonce(
                self.connect,
                telegram_id=550034,
                nonce=nonce,
            )
        )

        expired = create_web_nonce(
            self.connect,
            telegram_id=550034,
            ttl_seconds=60,
        )
        with self.connect() as connection:
            connection.execute(
                """
                UPDATE web_bridge_nonces
                SET expires_at = ?
                WHERE telegram_id = ? AND consumed_at IS NULL
                """,
                (
                    (
                        datetime.now(timezone.utc) - timedelta(minutes=1)
                    ).isoformat(timespec="seconds"),
                    550034,
                ),
            )
            connection.commit()
        self.assertFalse(
            consume_web_nonce(
                self.connect,
                telegram_id=550034,
                nonce=expired,
            )
        )

    def test_loss_revision_detects_return_to_previous_quantity(self) -> None:
        arguments = {
            "telegram_id": 660034,
            "shop_id": 113982,
            "sku_key": "SKU-34",
        }
        first = loss_event_revision_key(
            self.connect,
            **arguments,
            missing_qty=2,
            defected_qty=0,
        )
        unchanged = loss_event_revision_key(
            self.connect,
            **arguments,
            missing_qty=2,
            defected_qty=0,
        )
        reduced = loss_event_revision_key(
            self.connect,
            **arguments,
            missing_qty=0,
            defected_qty=0,
        )
        repeated = loss_event_revision_key(
            self.connect,
            **arguments,
            missing_qty=2,
            defected_qty=0,
        )
        self.assertIsNotNone(first)
        self.assertIsNone(unchanged)
        self.assertIsNone(reduced)
        self.assertIsNotNone(repeated)
        self.assertNotEqual(first, repeated)


if __name__ == "__main__":
    unittest.main(verbosity=2)
