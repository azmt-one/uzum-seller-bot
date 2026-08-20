from __future__ import annotations

import unittest

from loss_history import r93_finance_identity_truth as identity


class R93FinanceIdentityTruthTests(unittest.TestCase):
    def test_order_and_sku_id_form_strong_identity(self) -> None:
        row = {"orderId": 100, "skuId": 77, "skuTitle": "Mutable title"}
        self.assertEqual(identity.stable_finance_identity(row), "order:100|sku:77")

    def test_sale_operation_and_barcode_form_strong_identity(self) -> None:
        row = {"operationId": "op-1", "barcode": "001234", "title": "Same"}
        self.assertEqual(
            identity.stable_finance_identity(row),
            "sale:op-1|sku:001234",
        )

    def test_title_only_never_forms_strong_identity(self) -> None:
        row = {
            "orderId": 100,
            "skuTitle": "Blue / XL",
            "productTitle": "Dress",
        }
        self.assertEqual(identity.stable_finance_identity(row), "")

    def test_generic_id_is_not_used_as_sale_identity(self) -> None:
        row = {"id": 999, "skuId": 77, "skuTitle": "Blue / XL"}
        self.assertEqual(identity.stable_finance_identity(row), "")

    def test_conflicting_nested_sku_ids_fail_closed(self) -> None:
        row = {
            "orderId": 100,
            "skuId": 77,
            "nested": {"skuId": 88},
            "barcode": "001234",
        }
        self.assertEqual(identity.stable_finance_identity(row), "")

    def test_explicit_seller_sku_is_allowed_without_title(self) -> None:
        row = {
            "orderNumber": "A-1",
            "sellerSku": "ART-XL",
            "skuTitle": "Mutable title",
        }
        self.assertEqual(
            identity.stable_finance_identity(row),
            "order:A-1|sku:ART-XL",
        )


if __name__ == "__main__":
    unittest.main()
