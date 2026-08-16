from __future__ import annotations

import unittest

import loss_history
from loss_history import r71_invoice_products_source as r71_model
from loss_history import r73_invoice_quantity_recovery as r73
from loss_history import r79_hybrid_invoice_source as r79
from loss_history import r85_invoice_line_quantities as r85


def _snapshot(invoice_id: int, items: list[dict]) -> r71_model.InvoiceProductSnapshot:
    return r71_model.InvoiceProductSnapshot(
        invoices=(
            {
                "header": {"id": invoice_id, "invoiceStatus": {"value": "ACCEPTED"}},
                "_r70_items": items,
            },
        ),
        complete=True,
        pages=1,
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


class R86QuantityRecoveryTests(unittest.TestCase):
    def test_single_zero_child_is_recovered_from_positive_parent_total(self) -> None:
        payload = {
            "productForInvoiceDtoList": [
                {
                    "id": 100,
                    "quantityToStock": 12,
                    "quantityAccepted": 11,
                    "skuForInvoiceDtoList": [
                        {
                            "skuId": 5660517,
                            "quantityToStock": 0,
                            "quantityAccepted": 0,
                        }
                    ],
                }
            ]
        }
        rows, stats = r73.normalize_detail_items(payload, loss_history)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["quantityToStock"], 12)
        self.assertEqual(rows[0]["quantityAccepted"], 11)
        self.assertGreaterEqual(stats.inferred_to_stock_rows, 1)
        self.assertGreaterEqual(stats.inferred_accepted_rows, 1)
        self.assertEqual(stats.parent_total_conflicts, 0)

    def test_multiple_zero_children_are_not_guessed(self) -> None:
        payload = {
            "productForInvoiceDtoList": [
                {
                    "id": 100,
                    "quantityToStock": 12,
                    "quantityAccepted": 12,
                    "skuForInvoiceDtoList": [
                        {"skuId": 1, "quantityToStock": 0, "quantityAccepted": 0},
                        {"skuId": 2, "quantityToStock": 0, "quantityAccepted": 0},
                    ],
                }
            ]
        }
        rows, stats = r73.normalize_detail_items(payload, loss_history)
        self.assertEqual([row["quantityToStock"] for row in rows], [0, 0])
        self.assertEqual([row["quantityAccepted"] for row in rows], [0, 0])
        self.assertGreaterEqual(stats.parent_total_conflicts, 2)

    def test_equal_size_duplicate_invoice_merges_positive_cabinet_quantities(self) -> None:
        seller = _snapshot(
            1,
            [
                {
                    "skuId": 5660517,
                    "barcode": "1000056605173",
                    "quantityToStock": 0,
                    "quantityAccepted": 0,
                }
            ],
        )
        cabinet = _snapshot(
            1,
            [
                {
                    "skuId": 5660517,
                    "barcode": "1000056605173",
                    "quantityToStock": 18,
                    "quantityAccepted": 17,
                }
            ],
        )

        union = r79._merge_snapshots(seller, cabinet)
        self.assertEqual(union.accepted_records, 1)
        self.assertEqual(union.accepted_lines, 1)
        item = union.invoices[0]["_r70_items"][0]
        self.assertEqual(item["quantityToStock"], 18)
        self.assertEqual(item["quantityAccepted"], 17)
        self.assertIn("quantityToStock", item["_r86_quantity_recovered_from_peer"])
        self.assertIn("quantityAccepted", item["_r86_quantity_recovered_from_peer"])

    def test_secondary_only_sku_is_kept_in_duplicate_invoice(self) -> None:
        seller = _snapshot(
            1,
            [{"skuId": 1, "quantityToStock": 5, "quantityAccepted": 5}],
        )
        cabinet = _snapshot(
            1,
            [
                {"skuId": 1, "quantityToStock": 5, "quantityAccepted": 5},
                {"skuId": 2, "quantityToStock": 3, "quantityAccepted": 3},
            ],
        )
        union = r79._merge_snapshots(seller, cabinet)
        self.assertEqual(union.accepted_lines, 2)
        self.assertEqual(
            {int(row["skuId"]) for row in union.invoices[0]["_r70_items"]},
            {1, 2},
        )

    def test_conflicting_positive_peer_values_fail_closed_at_r85_boundary(self) -> None:
        seller = _snapshot(
            1,
            [{"skuId": 1, "quantityToStock": 5, "quantityAccepted": 5}],
        )
        cabinet = _snapshot(
            1,
            [{"skuId": 1, "quantityToStock": 7, "quantityAccepted": 5}],
        )
        union = r79._merge_snapshots(seller, cabinet)
        item = union.invoices[0]["_r70_items"][0]
        self.assertIn("quantityToStock", item["_r86_quantity_conflicts"])

        value, conflict, _hits = r85.quantity_from_normalized_line(
            item,
            ("quantityToStock", "toStock", "quantity"),
            fallback=lambda source, aliases: (0, False, 0),
        )
        self.assertIsNone(value)
        self.assertTrue(conflict)

    def test_nonzero_primary_is_not_replaced_by_zero_peer(self) -> None:
        seller = _snapshot(
            1,
            [{"skuId": 1, "quantityToStock": 9, "quantityAccepted": 8}],
        )
        cabinet = _snapshot(
            1,
            [{"skuId": 1, "quantityToStock": 0, "quantityAccepted": 0}],
        )
        union = r79._merge_snapshots(seller, cabinet)
        item = union.invoices[0]["_r70_items"][0]
        self.assertEqual(item["quantityToStock"], 9)
        self.assertEqual(item["quantityAccepted"], 8)
        self.assertNotIn("_r86_quantity_conflicts", item)


if __name__ == "__main__":
    unittest.main()
