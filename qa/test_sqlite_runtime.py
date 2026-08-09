from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from db import Database


class SqliteRuntimeHardeningTests(unittest.TestCase):
    def test_invalid_busy_timeout_falls_back_safely(self) -> None:
        with tempfile.TemporaryDirectory(prefix="sellerpro_sqlite_timeout_") as folder:
            with patch.dict(
                os.environ,
                {
                    "SQLITE_BUSY_TIMEOUT_MS": "not-a-number",
                    "SQLITE_WAL": "0",
                },
                clear=False,
            ):
                database = Database(str(Path(folder) / "bot.db"))
                with database.connect() as connection:
                    timeout = int(connection.execute("PRAGMA busy_timeout").fetchone()[0])
                self.assertEqual(timeout, 10_000)

    def test_busy_timeout_is_bounded(self) -> None:
        with tempfile.TemporaryDirectory(prefix="sellerpro_sqlite_bounds_") as folder:
            path = str(Path(folder) / "bot.db")
            with patch.dict(
                os.environ,
                {"SQLITE_BUSY_TIMEOUT_MS": "10", "SQLITE_WAL": "0"},
                clear=False,
            ):
                database = Database(path)
                with database.connect() as connection:
                    minimum = int(connection.execute("PRAGMA busy_timeout").fetchone()[0])
                self.assertEqual(minimum, 1_000)

            with patch.dict(
                os.environ,
                {"SQLITE_BUSY_TIMEOUT_MS": "999999", "SQLITE_WAL": "0"},
                clear=False,
            ):
                with database.connect() as connection:
                    maximum = int(connection.execute("PRAGMA busy_timeout").fetchone()[0])
                self.assertEqual(maximum, 60_000)

    def test_wal_setting_is_actually_applied(self) -> None:
        with tempfile.TemporaryDirectory(prefix="sellerpro_sqlite_wal_") as folder:
            with patch.dict(os.environ, {"SQLITE_WAL": "1"}, clear=False):
                database = Database(str(Path(folder) / "bot.db"))
                with database.connect() as connection:
                    mode = str(connection.execute("PRAGMA journal_mode").fetchone()[0])
                self.assertEqual(mode.lower(), "wal")

    def test_wal_can_be_explicitly_disabled(self) -> None:
        with tempfile.TemporaryDirectory(prefix="sellerpro_sqlite_delete_") as folder:
            with patch.dict(os.environ, {"SQLITE_WAL": "0"}, clear=False):
                database = Database(str(Path(folder) / "bot.db"))
                with database.connect() as connection:
                    mode = str(connection.execute("PRAGMA journal_mode").fetchone()[0])
                self.assertNotEqual(mode.lower(), "wal")


if __name__ == "__main__":
    unittest.main()
