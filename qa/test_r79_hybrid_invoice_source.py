from __future__ import annotations

import inspect
import unittest
from types import SimpleNamespace

import loss_history
from loss_history import r71_invoice_products_source as r71_model
from loss_history import r79_hybrid_invoice_source as r79
from loss_history import r90_production_truth as r90


def _snapshot(
    *,
    invoice_id: int,
    items: list[dict],
    complete: bool = True,
    pages: int = 1,
) -> r71_model.InvoiceProductSnapshot:
    return r71_model.InvoiceProductSnapshot(
        invoices=(
            {
                "header": {"id": invoice_id, "invoiceStatus": {"value": "ACCEPTED"}},
                "_r70_items": items,
            },
        ),
        complete=complete,
        pages=pages,
        accepted_records=1,
        accepted_lines=len(items),
        embedded_records=0,
        detail_calls=1,
        detail_records=1,
        empty_detail_records=0,
        missing_invoice_ids=0,
        wrong_shop_records=0,
        duplicate_records=0,
        conflicting_duplicates=0,
        repeated_pages=0,
        pagination_metadata_pages=1,
        pagination_probe_pages=0,
    )


class R80HybridInvoiceSourceTests(unittest.IsolatedAsyncioTestCase):
    def test_snapshot_requires_complete_real_invoice_lines_for_all_clear(self) -> None:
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
        self.assertTrue(
            r79._has_lines(
                SimpleNamespace(
                    complete=False,
                    accepted_records=10,
                    accepted_lines=25,
                )
            )
        )

    def test_nested_cabinet_identity_is_flattened_without_touching_quantity(self) -> None:
        raw = {
            "sku": {
                "id": 5760608,
                "barcode": "1000057606087",
                "title": "Night dress / M",
            },
            "product": {"id": 1234, "title": "Night dress"},
            "quantityToStock": 50,
            "quantityAccepted": 40,
        }
        normalized = r79._flatten_invoice_item_identity(raw)
        self.assertEqual(normalized["skuId"], 5760608)
        self.assertEqual(normalized["productId"], 1234)
        self.assertEqual(normalized["barcode"], "1000057606087")
        self.assertEqual(normalized["quantityToStock"], 50)
        self.assertEqual(normalized["quantityAccepted"], 40)

    def test_union_keeps_unique_invoices_and_richer_duplicate(self) -> None:
        seller = _snapshot(
            invoice_id=1,
            items=[{"skuId": 77, "quantityToStock": 10, "quantityAccepted": 10}],
        )
        cabinet = r71_model.InvoiceProductSnapshot(
            invoices=(
                {
                    "header": {"id": 1, "invoiceStatus": {"value": "ACCEPTED"}},
                    "_r70_items": [
                        {"skuId": 77, "quantityToStock": 10, "quantityAccepted": 10},
                        {"skuId": 78, "quantityToStock": 5, "quantityAccepted": 5},
                    ],
                },
                {
                    "header": {"id": 2, "invoiceStatus": {"value": "ACCEPTED"}},
                    "_r70_items": [
                        {"skuId": 79, "quantityToStock": 3, "quantityAccepted": 3}
                    ],
                },
            ),
            complete=True,
            pages=2,
            accepted_records=2,
            accepted_lines=3,
            embedded_records=0,
            detail_calls=2,
            detail_records=2,
            empty_detail_records=0,
            missing_invoice_ids=0,
            wrong_shop_records=0,
            duplicate_records=0,
            conflicting_duplicates=0,
            repeated_pages=0,
            pagination_metadata_pages=2,
            pagination_probe_pages=0,
        )
        union = r79._merge_snapshots(seller, cabinet)
        self.assertTrue(union.complete)
        self.assertEqual(union.accepted_records, 2)
        self.assertEqual(union.accepted_lines, 3)
        by_id = {
            str(wrapper["header"]["id"]): wrapper
            for wrapper in union.invoices
        }
        self.assertEqual(len(by_id["1"]["_r70_items"]), 2)
        self.assertIn("2", by_id)

    async def test_seller_and_cabinet_are_unioned_when_both_have_history(self) -> None:
        seller = object()
        cabinet = object()
        seller_snapshot = _snapshot(
            invoice_id=1,
            items=[{"skuId": 77, "quantityToStock": 10, "quantityAccepted": 10}],
        )
        cabinet_snapshot = _snapshot(
            invoice_id=2,
            items=[{"skuId": 78, "quantityToStock": 5, "quantityAccepted": 5}],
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

        snapshot, proxies, source, cache_hit, diagnostics = await r79._invoice_snapshot(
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
        self.assertEqual(len(proxies), 2)
        self.assertEqual(source, "seller_plus_manager_cabinet_invoice_union")
        self.assertFalse(cache_hit)
        self.assertEqual(snapshot.accepted_records, 2)
        self.assertEqual(snapshot.accepted_lines, 2)
        self.assertTrue(diagnostics["history_r80_cabinet_attempted"])
        self.assertTrue(diagnostics["history_r80_union_complete"])

    def test_partial_mapped_ledger_is_not_destroyed_by_global_mapping_error(self) -> None:
        result = SimpleNamespace(
            rows=[],
            status={
                "history_error": "flow_mapping_incomplete",
                "history_sku_diagnostics": [
                    {
                        "sku_key": "sku_id:77",
                        "sku_id": 77,
                        "barcode": "1000000000077",
                        "product_title": "Control",
                        "sku_title": "Variant",
                        "shipped_to_stock": 10,
                        "invoice_accepted": 10,
                        "total_sold": 8,
                        "fbs_dbs_sold": 0,
                        "fbo_sold": 8,
                        "current_stock": 0,
                        "seller_returns": 0,
                        "buyer_reverse_in_transit": 0,
                        "compensated": 0,
                        "accounted": 8,
                        "calculated_missing": 2,
                        "surplus": 0,
                        "complete": True,
                        "reason": "gap",
                    }
                ],
            },
        )
        legacy = SimpleNamespace(
            _catalog=lambda products, language: (
                {
                    "sku_id:77": {
                        "product_title": "Control",
                        "sku_title": "Variant",
                        "sku_full_title": "Variant",
                        "price": 100_000,
                        "commission": 15,
                    }
                },
                {},
                0,
            )
        )
        recovered = r79._recover_partial_rows(legacy, result, [{}], "ru")
        self.assertEqual(recovered, 1)
        self.assertEqual(result.rows[0]["missing"], 2)
        self.assertFalse(result.rows[0]["claim_eligible"])
        self.assertTrue(result.status["history_partial_verified"])
        self.assertFalse(result.status["history_zero_authoritative"])
        self.assertEqual(result.status["history_candidate_units"], 2)

    def test_production_route_still_passes_manager_session(self) -> None:
        public_source = inspect.getsource(loss_history.merge_historical_fbo_report)
        movement_source = inspect.getsource(
            loss_history._merge_historical_fbo_movement_report
        )
        self.assertIn("_merge_historical_fbo_movement_report", public_source)
        self.assertIn("_r79_hybrid_invoice_source.merge_flow_report", movement_source)
        self.assertIn("cabinet_client", movement_source)

    def test_auxiliary_movements_stay_on_seller_api_under_r90_guard(self) -> None:
        source = inspect.getsource(r90._ORIGINAL_MERGE_FLOW)
        self.assertIn("load_auxiliary_snapshot", source)
        self.assertIn("seller_client", source)
        self.assertIn("seller_plus_manager_cabinet_invoice_union", inspect.getsource(r79))
        from loss_history import r92_invoice_only_lower_bound as r92
        from loss_history import r93_confirmed_truth as r93
        from loss_history import r100_conservative_dbs_independent as r101

        r101.install_conservative_dbs_independent()
        self.assertIs(r79.merge_flow_report, r101.merge_flow_report)
        self.assertIs(r101._ORIGINAL_R79_MERGE_FLOW_REPORT, r93.merge_flow_report)
        self.assertIs(r93._ORIGINAL_MERGE_FLOW, r92.merge_flow_report)
        self.assertIs(r92._ORIGINAL_MERGE_FLOW, r90.merge_flow_report)

    def test_both_sources_without_lines_fail_closed(self) -> None:
        source = inspect.getsource(r90._ORIGINAL_MERGE_FLOW)
        self.assertIn('history_error="r80_invoice_lines_unavailable"', source)
        self.assertIn("history_zero_authoritative=False", source)


if __name__ == "__main__":
    unittest.main()
