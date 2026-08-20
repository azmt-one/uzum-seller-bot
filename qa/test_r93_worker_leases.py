from __future__ import annotations

import sqlite3
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace

from loss_history import r93_worker_leases as leases


class _Db:
    def __init__(self, path: Path) -> None:
        self.path = str(path)

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path, timeout=5)
        connection.row_factory = sqlite3.Row
        return connection


class R93WorkerLeaseTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / "worker.db"
        self.now = datetime(2026, 8, 20, 10, 0, tzinfo=timezone.utc)
        self.module = SimpleNamespace(
            db=_Db(self.path),
            _utc_now=lambda: self.now,
        )
        leases.ensure_worker_lease_table(self.module)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_second_process_cannot_acquire_live_worker(self) -> None:
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "loss_defect_watch",
                owner_token="process-a",
                lease_seconds=120,
            )
        )
        self.assertFalse(
            leases.acquire_worker_lease(
                self.module,
                "loss_defect_watch",
                owner_token="process-b",
                lease_seconds=120,
            )
        )

    def test_different_workers_can_have_different_leaders(self) -> None:
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "loss_defect_watch",
                owner_token="process-a",
            )
        )
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "sales_watch",
                owner_token="process-b",
            )
        )

    def test_expired_lease_can_be_taken_over(self) -> None:
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "out_of_stock_watch",
                owner_token="process-a",
                lease_seconds=60,
            )
        )
        self.now = self.now + timedelta(seconds=61)
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "out_of_stock_watch",
                owner_token="process-b",
                lease_seconds=60,
            )
        )
        self.assertFalse(
            leases.renew_worker_lease(
                self.module,
                "out_of_stock_watch",
                owner_token="process-a",
            )
        )
        self.assertTrue(
            leases.renew_worker_lease(
                self.module,
                "out_of_stock_watch",
                owner_token="process-b",
            )
        )

    def test_owner_can_release_without_touching_other_worker(self) -> None:
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "daily_report",
                owner_token="process-a",
            )
        )
        self.assertTrue(
            leases.acquire_worker_lease(
                self.module,
                "sales_watch",
                owner_token="process-b",
            )
        )
        self.assertTrue(
            leases.release_worker_lease(
                self.module,
                "daily_report",
                owner_token="process-a",
            )
        )
        self.assertFalse(
            leases.release_worker_lease(
                self.module,
                "sales_watch",
                owner_token="process-a",
            )
        )
        self.assertFalse(
            leases.acquire_worker_lease(
                self.module,
                "sales_watch",
                owner_token="process-a",
            )
        )


if __name__ == "__main__":
    unittest.main()
