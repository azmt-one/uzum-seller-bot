from __future__ import annotations

import unittest
from dataclasses import dataclass
from unittest.mock import AsyncMock, patch

from loss_history import r75_flow_reconciliation as r75
from loss_history import r96_manager_fbs_contract as r96
from loss_history import r100_conservative_dbs_independent as r100


@dataclass(frozen=True)
class FakeSnapshot:
    returns: tuple[dict, ...] = ()
    fbs_orders: tuple[dict, ...] = ()
    finance_orders: tuple[dict, ...] = ()
    complete: bool = True
    status: dict | None = None


class FakeClient:
    history_source_kind = "manager_cabinet"
    language = "ru"


class FakeLegacy:
    @staticmethod
    def _first(row, *names):
        for name in names:
            if name in row:
                return row[name]
        return None

    @staticmethod
    def _status_code(value):
        return str(value or "").strip().upper()


class R100ConservativeDbsIndependentTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        self.original_schemes = r96.DOCUMENTED_SCHEMES
        self.original_loader = r96.load_manager_auxiliary_snapshot
        self.original_policy = r96.POLICY_VERSION
        self.original_mode = r96.SOURCE_MODE

    def tearDown(self) -> None:
        r96.DOCUMENTED_SCHEMES = self.original_schemes
        r96.load_manager_auxiliary_snapshot = self.original_loader
        r96.POLICY_VERSION = self.original_policy
        r96.SOURCE_MODE = self.original_mode
        r96.install_manager_fbs_contract()
        r75.clear_cache()

    def test_bulk_iteration_has_no_fbs_or_dbs(self) -> None:
        with patch.object(r100._r99, "install_fbo_only_order_scope"), patch.object(
            r100._r75, "clear_cache"
        ):
            r100.install_conservative_dbs_independent()

        self.assertEqual(tuple(r96.DOCUMENTED_SCHEMES), ())
        self.assertIn("FBS", r96.DOCUMENTED_SCHEMES)
        self.assertIn("DBS", r96.DOCUMENTED_SCHEMES)
        self.assertEqual(r100.BULK_SCHEMES, ())

    def test_known_fbs_and_dbs_finance_rows_are_ignored(self) -> None:
        rows, explicit_fbo, ignored_non_fbo, unknown = r100._fbo_safe_finance_rows(
            FakeLegacy(),
            [
                {"id": 1, "scheme": "FBO"},
                {"id": 2, "scheme": "FBS"},
                {"id": 3, "fulfillmentScheme": "DBS"},
                {"id": 4},
            ],
        )
        self.assertEqual([row["id"] for row in rows], [1, 4])
        self.assertEqual(explicit_fbo, 1)
        self.assertEqual(ignored_non_fbo, 2)
        self.assertEqual(unknown, 1)

    async def test_aux_snapshot_contains_no_fbs_dbs_orders_and_is_lower_bound(self) -> None:
        source = FakeSnapshot(
            fbs_orders=(
                {"id": 1, "scheme": "FBS", "status": "COMPLETED"},
                {"id": 2, "scheme": "DBS", "status": "COMPLETED"},
            ),
            finance_orders=(
                {"id": 11, "scheme": "FBO"},
                {"id": 12, "scheme": "FBS"},
                {"id": 13, "scheme": "DBS"},
                {"id": 14},
            ),
            status={"history_aux_truncated": False},
        )
        fake_loader = AsyncMock(return_value=(source, False))
        client = FakeClient()

        with patch.object(
            r100,
            "_ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT",
            new=fake_loader,
        ), patch.object(r75, "_cache_key", return_value=("scope", 41000, "ru")):
            snapshot, cache_hit = await r100.load_manager_auxiliary_snapshot(
                r75,
                FakeLegacy(),
                client,
                41000,
            )

        self.assertFalse(cache_hit)
        self.assertFalse(snapshot.complete)
        self.assertEqual(snapshot.fbs_orders, ())
        self.assertEqual([row["id"] for row in snapshot.finance_orders], [11, 14])
        self.assertTrue(snapshot.status["history_fbo_only_loss_scope"])
        self.assertEqual(snapshot.status["history_non_fbo_bulk_schemes"], [])
        self.assertFalse(snapshot.status["history_fbs_bulk_required"])
        self.assertFalse(snapshot.status["history_dbs_bulk_required"])
        self.assertEqual(snapshot.status["history_fbs_dbs_order_requests"], 0)
        self.assertFalse(snapshot.status["history_fbs_dbs_single_order_resolution"])
        self.assertEqual(snapshot.status["history_finance_non_fbo_ignored_rows"], 2)
        self.assertTrue(snapshot.status["history_conservative_sales_lower_bound"])
        self.assertFalse(snapshot.status["history_zero_authoritative"])
        self.assertTrue(snapshot.status["history_aux_truncated"])

    def test_policy_never_calls_non_fbo_order_resolution(self) -> None:
        source = open(r100.__file__, "r", encoding="utf-8").read()
        self.assertNotIn("r98_dbs_status_scope", source)
        self.assertNotIn("/seller/fbs/order/", source)
        self.assertNotIn("get_fbs_orders(", source)
        self.assertNotIn("import uzum_cabinet", source)
        self.assertNotIn("UzumCabinetClient", source)
        self.assertIn("Shared cabinet code", source)


if __name__ == "__main__":
    unittest.main()
