from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from db import Database


class DatabaseConnectionIntegrityTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory(prefix="sellerpro_db_integrity_")
        self.db = Database(str(Path(self.tempdir.name) / "bot.db"))

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def test_unknown_user_cannot_create_orphan_shops(self) -> None:
        with self.assertRaises(ValueError):
            self.db.save_connection(
                999,
                "encrypted-token",
                [{"id": 113982, "title": "Orphan"}],
            )

        with self.db.connect() as connection:
            user_count = connection.execute(
                "SELECT COUNT(*) FROM users WHERE telegram_id = 999"
            ).fetchone()[0]
            shop_count = connection.execute(
                "SELECT COUNT(*) FROM shops WHERE telegram_id = 999"
            ).fetchone()[0]
        self.assertEqual(user_count, 0)
        self.assertEqual(shop_count, 0)

    def test_duplicate_upstream_shop_rows_are_collapsed(self) -> None:
        self.db.upsert_user(101, username="seller")
        default_shop_id = self.db.save_connection(
            101,
            "encrypted-token",
            [
                {"id": 113982, "title": "Primary"},
                {"id": 113982, "title": "Duplicate"},
                {"id": 41000, "title": "Second"},
            ],
        )

        self.assertEqual(default_shop_id, 113982)
        rows = self.db.list_shops(101)
        self.assertEqual(
            [(int(row["shop_id"]), str(row["title"])) for row in rows],
            [(41000, "Second"), (113982, "Primary")],
        )
        self.assertEqual(self.db.get_encrypted_token(101), "encrypted-token")
        self.assertEqual(self.db.get_default_shop_id(101), 113982)

    def test_user_cannot_select_another_users_shop(self) -> None:
        self.db.upsert_user(101, username="first")
        self.db.upsert_user(202, username="second")
        self.db.save_connection(101, "token-a", [{"id": 111, "title": "A"}])
        self.db.save_connection(202, "token-b", [{"id": 222, "title": "B"}])

        self.assertFalse(self.db.set_default_shop_id(101, 222))
        self.assertEqual(self.db.get_default_shop_id(101), 111)


if __name__ == "__main__":
    unittest.main()
