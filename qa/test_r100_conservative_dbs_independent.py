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

    def test_bulk_iteration_is_fbs_only_but_point_validation_still_allows_dbs(self) -> None:
        with patch.object(r100._r99, "install_fbo_only_order_scope"), patch.object(
            r100._r75, "clear_cache"
        ):
            r100.install_conservative_dbs_independent()

        self.assertEqual(tuple(r96.DOCUMENTED_SCHEMES), ("FBS",))
        self.assertIn("FBS", r96.DOCUMENTED_SCHEMES)
        self.assertIn("DBS", r96.DOCUMENTED_SCHEMES)
        self.assertEqual(r100.BULK_SCHEMES, ("FBS",))

    async def test_complete_aux_snapshot_is_downgraded_to_lower_bound(self) -> None:
        source = FakeSnapshot(
            fbs_orders=({"id": 1, "scheme": "FBS", "status": "COMPLETED"},),
            finance_orders=({"id": 2},),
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
                object(),
                client,
                41000,
            )

        self.assertFalse(cache_hit)
        self.assertFalse(snapshot.complete)
        self.assertTrue(snapshot.status["history_conservative_sales_lower_bound"])
        self.assertFalse(snapshot.status["history_dbs_bulk_required"])
        self.assertFalse(snapshot.status["history_zero_authoritative"])
        self.assertTrue(snapshot.status["history_aux_truncated"])

    def test_policy_never_imports_or_changes_shared_cabinet(self) -> None:
        source = open(r100.__file__, "r", encoding="utf-8").read()
        self.assertNotIn("import uzum_cabinet", source)
        self.assertNotIn("UzumCabinetClient", source)
        self.assertIn("Shared cabinet code", source)


if __name__ == "__main__":
    unittest.main()
