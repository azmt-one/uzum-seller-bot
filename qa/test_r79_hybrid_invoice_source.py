from __future__ import annotations

import inspect
import unittest
from types import SimpleNamespace

import loss_history
from loss_history import r79_hybrid_invoice_source as r79


class R79HybridInvoiceSourceTests(unittest.IsolatedAsyncioTestCase):
    def test_snapshot_requires_complete_real_invoice_lines(self) -> None:
        self.assertFalse(r79._usable(None))
        self.assertFalse(
            r79._usable(
                SimpleNamespace(
                    complete=True,
                    accepted_records=10,
                    accepted_lines=0,
                )
            )
        )
        self.assertFalse(
            r79._usable(
                SimpleNamespace(
                    complete=False,
                    accepted_records=10,
                    accepted_lines=25,
                )
            )
        )
        self.assertTrue(
            r79._usable(
                SimpleNamespace(
                    complete=True,
                    accepted_records=10,
                    accepted_lines=25,
                )
            )
        )

    async def test_incomplete_seller_snapshot_falls_back_to_complete_cabinet(self) -> None:
        seller = object()
        cabinet = object()
        seller_snapshot = SimpleNamespace(
            complete=False,
            accepted_records=2,
            accepted_lines=1,
        )
        cabinet_snapshot = SimpleNamespace(
            complete=True,
            accepted_records=3,
            accepted_lines=7,
        )

        class Proxy:
            def __init__(self, legacy, client, shop_id):
                del legacy, shop_id
                self.client = client

        class R72:
            CachedInvoiceDetailClient = Proxy

        class R71:
            @staticmethod
            async def load_snapshot(r67, r70, legacy, proxy, shop_id, **kwargs):
                del r67, r70, legacy, shop_id, kwargs
                if proxy.client is seller:
                    return seller_snapshot, False
                if proxy.client is cabinet:
                    return cabinet_snapshot, True
                raise AssertionError("unexpected client")

        snapshot, proxy, source, cache_hit, diagnostics = await r79._invoice_snapshot(
            object(),
            object(),
            R71,
            R72,
            SimpleNamespace(HISTORY_MAX_PAGES=100),
            seller,
            cabinet,
            41000,
            "ru",
        )
        self.assertIs(snapshot, cabinet_snapshot)
        self.assertIs(proxy.client, cabinet)
        self.assertEqual(source, "manager_cabinet_invoice_products")
        self.assertTrue(cache_hit)
        self.assertTrue(diagnostics["history_r79_cabinet_attempted"])
        self.assertFalse(diagnostics["history_r79_seller_invoice_complete"])
        self.assertTrue(diagnostics["history_r79_cabinet_invoice_complete"])

    async def test_complete_seller_snapshot_does_not_touch_cabinet(self) -> None:
        seller = object()
        cabinet = object()
        seller_snapshot = SimpleNamespace(
            complete=True,
            accepted_records=3,
            accepted_lines=7,
        )

        class Proxy:
            def __init__(self, legacy, client, shop_id):
                del legacy, shop_id
                self.client = client

        class R72:
            CachedInvoiceDetailClient = Proxy

        class R71:
            @staticmethod
            async def load_snapshot(r67, r70, legacy, proxy, shop_id, **kwargs):
                del r67, r70, legacy, shop_id, kwargs
                if proxy.client is seller:
                    return seller_snapshot, False
                raise AssertionError("cabinet fallback must not run")

        snapshot, proxy, source, cache_hit, diagnostics = await r79._invoice_snapshot(
            object(),
            object(),
            R71,
            R72,
            SimpleNamespace(HISTORY_MAX_PAGES=100),
            seller,
            cabinet,
            41000,
            "ru",
        )
        self.assertIs(snapshot, seller_snapshot)
        self.assertIs(proxy.client, seller)
        self.assertEqual(source, "seller_openapi_invoice_products")
        self.assertFalse(cache_hit)
        self.assertFalse(diagnostics["history_r79_cabinet_attempted"])

    def test_production_route_passes_cabinet_client_to_r79(self) -> None:
        source = inspect.getsource(loss_history.merge_historical_fbo_report)
        self.assertIn("_r79_hybrid_invoice_source.merge_flow_report", source)
        self.assertIn("cabinet_client", source)

    def test_r79_keeps_seller_api_for_auxiliary_movements(self) -> None:
        source = inspect.getsource(r79.merge_flow_report)
        self.assertIn("load_auxiliary_snapshot", source)
        self.assertIn("seller_client", source)
        self.assertIn(
            "manager_cabinet_invoice_products",
            inspect.getsource(r79._invoice_snapshot),
        )

    def test_r79_fails_closed_when_both_invoice_sources_have_no_lines(self) -> None:
        source = inspect.getsource(r79.merge_flow_report)
        self.assertIn('history_error="r79_invoice_lines_unavailable"', source)
        self.assertIn("history_zero_authoritative=False", source)


if __name__ == "__main__":
    unittest.main()
