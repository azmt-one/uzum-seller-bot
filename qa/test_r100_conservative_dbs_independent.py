from __future__ import annotations

import unittest
from unittest.mock import patch

from loss_history import r75_flow_reconciliation as r75
from loss_history import r79_hybrid_invoice_source as r79
from loss_history import r96_manager_fbs_contract as r96
from loss_history import r100_conservative_dbs_independent as r100


class FakeLegacy:
    HISTORY_RETURN_PAGE_SIZE = 20
    HISTORY_MAX_PAGES = 10
    HISTORY_FINANCE_PAGE_SIZE = 20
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
        raise AssertionError("FBS/DBS order list must never be called by R100")

    async def request(self, method, path, **kwargs):
        del method, kwargs
        if "/seller/fbs/" in path:
            self.single_fbs_calls += 1
            raise AssertionError("FBS/DBS single-order endpoint must never be called")
        return {}


class R100ConservativeDbsIndependentTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        self.original_manager_hook = r79._load_manager_auxiliary_snapshot
        self.original_schemes = r96.DOCUMENTED_SCHEMES

    def tearDown(self) -> None:
        r79._load_manager_auxiliary_snapshot = self.original_manager_hook
        r96.DOCUMENTED_SCHEMES = self.original_schemes
        r75.clear_cache()

    def test_install_changes_only_manager_history_hook(self) -> None:
        schemes_before = r96.DOCUMENTED_SCHEMES
        with patch.object(r100._r75, "clear_cache") as clear_cache:
            r100.install_conservative_dbs_independent()

        self.assertIs(r79._load_manager_auxiliary_snapshot, r100.load_manager_auxiliary_snapshot)
        self.assertIs(r96.DOCUMENTED_SCHEMES, schemes_before)
        self.assertIn("FBS", r96.DOCUMENTED_SCHEMES)
        self.assertIn("DBS", r96.DOCUMENTED_SCHEMES)
        self.assertEqual(r100.BULK_SCHEMES, ())
        clear_cache.assert_called_once_with()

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

    async def test_loader_never_requests_fbs_or_dbs_orders(self) -> None:
        legacy = FakeLegacy()
        client = FakeClient()

        snapshot, cache_hit = await r100.load_manager_auxiliary_snapshot(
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

    def test_policy_never_imports_non_fbo_order_layers(self) -> None:
        source = open(r100.__file__, "r", encoding="utf-8").read()
        self.assertNotIn("r98_dbs_status_scope", source)
        self.assertNotIn("r99_fbo_only_order_scope", source)
        self.assertNotIn("/seller/fbs/order/", source)
        self.assertNotIn("get_fbs_orders(", source)
        self.assertNotIn("import uzum_cabinet", source)
        self.assertNotIn("UzumCabinetClient", source)
        self.assertIn("Shared cabinet", source)


if __name__ == "__main__":
    unittest.main()
