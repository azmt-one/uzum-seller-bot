from __future__ import annotations

import unittest

from formatters import derive_fbo_missing_quantity, flatten_sku_rows
from loss_monitoring import merge_loss_products, new_loss_scan_status


def _product(**overrides: object) -> dict[str, object]:
    sku: dict[str, object] = {
        "skuId": 77,
        "barcode": "4780000000077",
        "sellerItemCode": "R54-77",
        "skuTitle": "Widget / Blue",
        "price": 125_000,
        "quantityCreated": 10,
        "quantityActive": 5,
        "quantityAdditional": 0,
        "quantityOnPhotoStudio": 0,
        "quantityArchived": 0,
        "quantitySold": 2,
        "quantityReturned": 0,
        "quantityDefected": 0,
        "quantityPending": 0,
        "quantityMissing": 0,
    }
    sku.update(overrides)
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [sku],
    }


def _quantity(row: dict[str, object], key: str) -> int:
    value = row.get(key)
    try:
        return max(0, int(float(value or 0)))
    except (TypeError, ValueError):
        return 0


class R54FboBalancePriorityTests(unittest.TestCase):
    def test_complete_balance_promotes_gap_when_quantity_missing_is_zero(self) -> None:
        product = _product()
        original_sku = product["skuList"][0]  # type: ignore[index]
        row = flatten_sku_rows([product])[0]

        self.assertEqual(row["missing"], 3)
        self.assertTrue(row["missing_derived"])
        self.assertEqual(row["missing_source_hint"], "calculated_fbo_balance")
        self.assertEqual(row["raw"]["quantityMissing"], 3)
        self.assertTrue(row["raw"]["_sellerProMissingDerived"])
        self.assertEqual(
            row["raw"]["_sellerProMissingSource"],
            "calculated_fbo_balance",
        )
        self.assertEqual(row["raw"]["_sellerProMissingCreated"], 10)
        self.assertEqual(row["raw"]["_sellerProMissingAccounted"], 7)
        # Flattening must not mutate the original API object shared by other reports.
        self.assertEqual(original_sku["quantityMissing"], 0)  # type: ignore[index]

    def test_positive_quantity_missing_always_wins(self) -> None:
        row = flatten_sku_rows([_product(quantityMissing=1)])[0]

        self.assertEqual(row["missing"], 1)
        self.assertFalse(row["missing_derived"])
        self.assertNotIn("_sellerProMissingDerived", row["raw"])

    def test_incomplete_balance_fails_closed(self) -> None:
        product = _product()
        sku = product["skuList"][0]  # type: ignore[index]
        del sku["quantityPending"]  # type: ignore[index]

        missing, derived, created, accounted = derive_fbo_missing_quantity(sku)  # type: ignore[arg-type]
        row = flatten_sku_rows([product])[0]

        self.assertEqual(missing, 0)
        self.assertFalse(derived)
        self.assertIsNone(created)
        self.assertIsNone(accounted)
        self.assertEqual(row["missing"], 0)
        self.assertFalse(row["missing_derived"])

    def test_inconsistent_balance_fails_closed(self) -> None:
        row = flatten_sku_rows([_product(quantityActive=20)])[0]

        self.assertEqual(row["missing"], 0)
        self.assertFalse(row["missing_derived"])
        self.assertNotIn("_sellerProMissingDerived", row["raw"])

    def test_loss_monitoring_now_reports_the_complete_balance_gap(self) -> None:
        merged: dict[str, dict[str, object]] = {}
        status = new_loss_scan_status()

        merge_loss_products(
            [_product()],
            "ALL",
            source="seller_openapi",
            language="ru",
            merged=merged,
            scan_status=status,
            row_key=lambda row: str(row.get("sku_id") or row.get("barcode") or ""),
            quantity=_quantity,
        )

        self.assertIn("77", merged)
        self.assertEqual(merged["77"]["missing"], 3)
        self.assertTrue(status["missing_data_available"])
        self.assertTrue(status["missing_field_present"])
        self.assertEqual(status["missing_source"], "calculated_fbo_balance")


if __name__ == "__main__":
    unittest.main()
