from __future__ import annotations

import unittest
from pathlib import Path
from unittest.mock import AsyncMock, patch

from loss_history import r75_flow_reconciliation as r75
from loss_history import r79_hybrid_invoice_source as r79
from loss_history import r96_manager_fbs_contract as r96
from loss_history import r100_conservative_dbs_independent as r101


class FakeLegacy:
    HISTORY_RETURN_PAGE_SIZE = 20
    HISTORY_MAX_PAGES = 10
    HISTORY_FINANCE_PAGE_SIZE = 20
    HISTORY_FINANCE_MAX_PAGES = 10
    HISTORY_DETAIL_CONCURRENCY = 2
    RETURN_TYPES = {"RETURN", "WITHDRAWAL"}

    @staticmethod
    def _first(row, *names):
        for name in names:
            if name in row:
                return row[name]
        return None

    @staticmethod
    def _status_code(value):
        return str(value or "").strip().upper()

    @staticmethod
    def _is_canceled(_row):
        return False

    async def _load_pages(self, loader, *, page_size, max_pages):
        del max_pages
        payload = await loader(page=0, size=page_size)
        return list(payload), False, 1

    async def _load_source(self, _name, loader):
        return await loader()

    async def _load_details(
        self,
        headers,
        detail_loader,
        *,
        id_names,
        semaphore,
    ):
        del detail_loader, id_names, semaphore
        self.assert_no_return_details = not bool(headers)
        return [], 0


class FakeClient:
    history_source_kind = "manager_cabinet"
    language = "ru"

    def __init__(self) -> None:
        self.fbs_calls = 0
        self.single_fbs_calls = 0

    async def get_seller_returns(self, shop_id, *, page, size):
        del shop_id, page, size
        return []

    async def get_finance_orders(self, *, shop_id, page, size, group):
        del shop_id, page, size, group
        return [
            {"id": 11, "scheme": "FBO"},
            {"id": 12, "scheme": "FBS"},
            {"id": 13, "fulfillmentScheme": "DBS"},
            {"id": 14},
        ]

    async def get_return(self, shop_id, return_id):
        del shop_id, return_id
        raise AssertionError("return detail must not be requested for empty returns")

    async def get_fbs_orders(self, *args, **kwargs):
        del args, kwargs
        self.fbs_calls += 1
        raise AssertionError("FBS/DBS order list must never be called by R101 losses")

    async def request(self, method, path, **kwargs):
        del method, kwargs
        if "/seller/fbs/" in path:
            self.single_fbs_calls += 1
            raise AssertionError("FBS/DBS single-order endpoint must never be called")
        return {}


class R101FboOnlyAllLossRoutesTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        self.original_manager_hook = r79._load_manager_auxiliary_snapshot
        self.original_seller_hook = r75.load_auxiliary_snapshot
        self.original_merge_hook = r79.merge_flow_report
        self.original_schemes = r96.DOCUMENTED_SCHEMES

    def tearDown(self) -> None:
        r79._load_manager_auxiliary_snapshot = self.original_manager_hook
        r75.load_auxiliary_snapshot = self.original_seller_hook
        r79.merge_flow_report = self.original_merge_hook
        r96.DOCUMENTED_SCHEMES = self.original_schemes
        r75.clear_cache()

    def test_install_changes_only_loss_history_hooks(self) -> None:
        schemes_before = r96.DOCUMENTED_SCHEMES
        with patch.object(r101._r75, "clear_cache") as clear_cache:
            r101.install_conservative_dbs_independent()

        self.assertIs(
            r79._load_manager_auxiliary_snapshot,
            r101.load_manager_auxiliary_snapshot,
        )
        self.assertIs(r75.load_auxiliary_snapshot, r101.load_seller_auxiliary_snapshot)
        self.assertIs(r79.merge_flow_report, r101.merge_flow_report)
        self.assertIs(r96.DOCUMENTED_SCHEMES, schemes_before)
        self.assertIn("FBS", r96.DOCUMENTED_SCHEMES)
        self.assertIn("DBS", r96.DOCUMENTED_SCHEMES)
        self.assertEqual(r101.BULK_SCHEMES, ())
        self.assertEqual(r101.POLICY_VERSION, 101)
        clear_cache.assert_called_once_with()

    def test_known_fbs_and_dbs_finance_rows_are_ignored(self) -> None:
        rows, explicit_fbo, ignored_non_fbo, unknown = r101._fbo_safe_finance_rows(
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

    async def test_manager_loader_never_requests_fbs_or_dbs_orders(self) -> None:
        legacy = FakeLegacy()
        client = FakeClient()

        snapshot, cache_hit = await r101.load_manager_auxiliary_snapshot(
            r75,
            legacy,
            client,
            41000,
        )

        self.assertFalse(cache_hit)
        self.assertFalse(snapshot.complete)
        self.assertEqual(snapshot.fbs_orders, ())
        self.assertEqual([row["id"] for row in snapshot.finance_orders], [11, 14])
        self.assertEqual(client.fbs_calls, 0)
        self.assertEqual(client.single_fbs_calls, 0)
        self.assertTrue(snapshot.status["history_fbo_only_loss_scope"])
        self.assertTrue(snapshot.status["history_fbo_only_all_loss_routes"])
        self.assertEqual(snapshot.status["history_non_fbo_bulk_schemes"], [])
        self.assertFalse(snapshot.status["history_fbs_bulk_required"])
        self.assertFalse(snapshot.status["history_dbs_bulk_required"])
        self.assertEqual(snapshot.status["history_fbs_dbs_order_requests"], 0)
        self.assertFalse(snapshot.status["history_fbs_dbs_single_order_resolution"])
        self.assertEqual(snapshot.status["history_finance_non_fbo_ignored_rows"], 2)
        self.assertEqual(snapshot.status["history_finance_explicit_fbo_rows"], 1)
        self.assertEqual(snapshot.status["history_finance_unknown_scheme_rows"], 1)
        self.assertTrue(snapshot.status["history_conservative_sales_lower_bound"])
        self.assertFalse(snapshot.status["history_zero_authoritative"])
        self.assertTrue(snapshot.status["history_aux_truncated"])
        self.assertEqual(snapshot.status["history_fbs_pages"], 0)
        self.assertEqual(snapshot.status["history_fbs_orders"], 0)

    async def test_seller_loader_uses_same_zero_non_fbo_request_policy(self) -> None:
        legacy = FakeLegacy()
        client = FakeClient()
        client.history_source_kind = "seller_openapi"

        snapshot, _cache_hit = await r101.load_seller_auxiliary_snapshot(
            legacy,
            client,
            67110,
        )

        self.assertEqual(snapshot.fbs_orders, ())
        self.assertEqual(client.fbs_calls, 0)
        self.assertEqual(client.single_fbs_calls, 0)
        self.assertTrue(snapshot.status["history_fbo_only_all_loss_routes"])
        self.assertEqual(snapshot.status["history_fbs_dbs_order_requests"], 0)

    async def test_incomplete_history_cannot_become_success_empty(self) -> None:
        scan_status = {
            "history_attempted": True,
            "history_available": False,
            "history_authoritative": False,
            "history_zero_authoritative": False,
            "history_error": "r80_invoice_lines_unavailable",
            "history_candidate_rows": 0,
            "history_candidate_units": 0,
            "missing_data_available": False,
        }
        original = AsyncMock(return_value=[])
        args = [None] * 14
        args[9] = 67110
        args[11] = scan_status

        with patch.object(r101, "_ORIGINAL_R79_MERGE_FLOW_REPORT", new=original):
            remaining = await r101.merge_flow_report(*args)

        self.assertIn(r101.HISTORY_INCOMPLETE_FILTER, remaining)
        self.assertTrue(scan_status["history_incomplete_blocks_zero"])
        self.assertTrue(scan_status["history_r101_fail_closed"])
        self.assertFalse(scan_status["history_zero_authoritative"])

    async def test_positive_history_is_not_blocked(self) -> None:
        scan_status = {
            "history_attempted": True,
            "history_available": True,
            "history_authoritative": False,
            "history_zero_authoritative": False,
            "history_candidate_rows": 2,
            "history_candidate_units": 3,
            "missing_data_available": True,
        }
        original = AsyncMock(return_value=[])
        args = [None] * 14
        args[9] = 41000
        args[11] = scan_status

        with patch.object(r101, "_ORIGINAL_R79_MERGE_FLOW_REPORT", new=original):
            remaining = await r101.merge_flow_report(*args)

        self.assertNotIn(r101.HISTORY_INCOMPLETE_FILTER, remaining)
        self.assertNotIn("history_incomplete_blocks_zero", scan_status)

    def test_policy_never_imports_non_loss_order_layers(self) -> None:
        source = Path(r101.__file__).read_text(encoding="utf-8")
        self.assertNotIn("r98_dbs_status_scope", source)
        self.assertNotIn("r99_fbo_only_order_scope", source)
        self.assertNotIn("/seller/fbs/order/", source)
        self.assertNotIn("get_fbs_orders(", source)
        self.assertNotIn("import uzum_cabinet", source)
        self.assertNotIn("UzumCabinetClient", source)
        self.assertIn("Shared Uzum clients", source)
        self.assertIn("sales notifications", source)
        self.assertIn("other bot", source)


if __name__ == "__main__":
    unittest.main()
