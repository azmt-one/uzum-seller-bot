from __future__ import annotations

import unittest

import loss_history
from loss_history import r75_flow_reconciliation as r75
from loss_history import r91_unmapped_identity_evidence as r91


class R91UnmappedIdentityEvidenceTests(unittest.TestCase):
    def test_unknown_nested_identity_is_visible_without_secret_values(self) -> None:
        source = {
            "quantityAccepted": 1,
            "quantityToStock": 1,
            "mysterySkuDto": {
                "id": 9911,
                "barcode": "4780000009911",
                "token": "VERY_SECRET_TOKEN_VALUE",
            },
            "Authorization": "Bearer SHOULD_NEVER_APPEAR",
            "cookie": "session=SHOULD_NEVER_APPEAR",
        }

        sample = r91.mapping_sample(loss_history._legacy, source, "invoice")

        self.assertIn("r91=91", sample)
        self.assertIn("reason=identity_present_unresolved", sample)
        self.assertIn("barcode=mysterySkuDto.barcode:4780000009911", sample)
        self.assertNotIn("VERY_SECRET_TOKEN_VALUE", sample)
        self.assertNotIn("SHOULD_NEVER_APPEAR", sample)
        self.assertNotIn("Authorization", sample)
        self.assertNotIn("cookie", sample)
        self.assertLessEqual(len(sample), r91.SAMPLE_LIMIT)

    def test_generic_line_id_is_not_mislabeled_as_sku_identity(self) -> None:
        source = {
            "id": 777,
            "quantityAccepted": 2,
            "quantityToStock": 2,
            "opaque": {"foo": "bar"},
        }

        sample = r91.mapping_sample(loss_history._legacy, source, "invoice")

        self.assertIn("reason=identity_missing", sample)
        self.assertIn("line_id=777", sample)
        self.assertNotIn("sku=id:777", sample)
        self.assertIn("opaque[foo]", sample)

    def test_top_level_sku_identity_is_reported_as_unresolved_identity(self) -> None:
        source = {
            "skuId": 12345,
            "productId": 678,
            "quantityAccepted": 1,
        }

        sample = r91.mapping_sample(loss_history._legacy, source, "invoice")

        self.assertIn("reason=identity_present_unresolved", sample)
        self.assertIn("sku=skuId:12345", sample)
        self.assertIn("product=productId:678", sample)

    def test_long_payload_is_bounded_and_never_logs_arbitrary_values(self) -> None:
        source = {
            **{f"field_{index}": "X" * 200 for index in range(50)},
            "quantityAccepted": 1,
            "metadata": {f"nested_{index}": "Y" * 200 for index in range(30)},
            "password": "TOP_SECRET_PASSWORD",
        }

        sample = r91.mapping_sample(loss_history._legacy, source, "finance_reverse")

        self.assertLessEqual(len(sample), r91.SAMPLE_LIMIT)
        self.assertNotIn("X" * 20, sample)
        self.assertNotIn("Y" * 20, sample)
        self.assertNotIn("TOP_SECRET_PASSWORD", sample)

    def test_install_patches_only_diagnostic_formatter(self) -> None:
        r91.install()
        self.assertIs(r75._mapping_sample, r91.mapping_sample)


if __name__ == "__main__":
    unittest.main()
