from __future__ import annotations

import sqlite3
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from loss_history import r93_cost_cache_truth as cost_truth


class _Db:
    def __init__(self, path: Path) -> None:
        self.path = str(path)

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        return connection


def _normalize(value):
    return str(value or "").strip().casefold()


class R93CostCacheTruthTests(unittest.TestCase):
    def test_title_and_legacy_hash_aliases_are_removed(self) -> None:
        source = {
            "77001": {"cost": 50_000},
            "blue / xl": {"cost": 50_000},
            "hash:legacy": {"cost": 50_000},
            "4600000000001": {"cost": 50_000},
        }
        allowed = {"77001", "4600000000001"}
        filtered = cost_truth.filter_cost_map_by_stable_aliases(source, allowed)
        self.assertEqual(set(filtered), allowed)
        self.assertNotIn("blue / xl", filtered)
        self.assertNotIn("hash:legacy", filtered)

    def test_db_aliases_use_only_stable_identity_columns(self) -> None:
        aliases = cost_truth.stable_cost_aliases_from_db(
            [
                {
                    "sku_id": "77001",
                    "barcode": "04600000000001",
                    "seller_item_code": "ART-XL",
                    "sku_title": "Blue / XL",
                }
            ],
            _normalize,
        )
        self.assertEqual(
            aliases,
            {"77001", "04600000000001", "art-xl"},
        )
        self.assertNotIn("blue / xl", aliases)

    def test_old_cached_title_cannot_authorize_cost_after_reader_guard(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            db = _Db(Path(directory) / "bot.db")
            with db.connect() as connection:
                connection.execute(
                    """
                    CREATE TABLE uzum_sku_financials (
                        telegram_id INTEGER NOT NULL,
                        shop_id INTEGER NOT NULL,
                        sku_id TEXT,
                        barcode TEXT,
                        seller_item_code TEXT,
                        purchase_price REAL
                    )
                    """
                )
                connection.execute(
                    """
                    INSERT INTO uzum_sku_financials (
                        telegram_id, shop_id, sku_id, barcode,
                        seller_item_code, purchase_price
                    ) VALUES (1001, 41000, '77001', '04600000000001', 'ART-XL', 50000)
                    """
                )
                connection.commit()

            module = SimpleNamespace(db=db, _unit_sku_key=_normalize)

            def old_reader(telegram_id, shop_id):
                return {
                    "77001": {"cost": 50_000, "source": "uzum"},
                    "04600000000001": {"cost": 50_000, "source": "uzum"},
                    "art-xl": {"cost": 50_000, "source": "uzum"},
                    "blue / xl": {"cost": 50_000, "source": "uzum"},
                }

            result = cost_truth.safe_get_unit_cost_map(
                module,
                old_reader,
                1001,
                41000,
            )

        self.assertEqual(
            set(result),
            {"77001", "04600000000001", "art-xl"},
        )
        self.assertNotIn("blue / xl", result)

    def test_cache_row_without_stable_identity_exposes_no_cost(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            db = _Db(Path(directory) / "bot.db")
            with db.connect() as connection:
                connection.execute(
                    """
                    CREATE TABLE uzum_sku_financials (
                        telegram_id INTEGER NOT NULL,
                        shop_id INTEGER NOT NULL,
                        sku_id TEXT,
                        barcode TEXT,
                        seller_item_code TEXT,
                        purchase_price REAL
                    )
                    """
                )
                connection.execute(
                    """
                    INSERT INTO uzum_sku_financials VALUES (1001, 41000, '', '', '', 65000)
                    """
                )
                connection.commit()
            module = SimpleNamespace(db=db, _unit_sku_key=_normalize)
            result = cost_truth.safe_get_unit_cost_map(
                module,
                lambda *_: {"blue / xl": {"cost": 65_000}},
                1001,
                41000,
            )
        self.assertEqual(result, {})


if __name__ == "__main__":
    unittest.main()
