from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

import db
import seller_pdf_report
import seller_reports
import uzum_finance
from app.shop_identity import extract_shop_id, resolve_shop_identity
from loss_history import r93_data_truth_boundaries as r93
from seller_reports import build_compensation_workbook


class R93ShopIdentityTests(unittest.TestCase):
    def test_explicit_shop_id_wins_over_seller_and_organisation_ids(self) -> None:
        source = {
            "shopId": 41000,
            "id": 99999,
            "sellerId": 777,
            "organizationId": 888,
            "title": "ZAKAZ.UZ",
        }
        identity = resolve_shop_identity(source)
        self.assertEqual(identity.shop_id, 41000)
        self.assertTrue(identity.conflict)
        self.assertEqual(extract_shop_id(source), 41000)

    def test_seller_or_organisation_id_alone_is_never_a_shop_id(self) -> None:
        self.assertIsNone(extract_shop_id({"sellerId": 777, "organizationId": 888}))
        self.assertIsNone(extract_shop_id({"organization": {"id": 777}}))

    def test_known_root_shop_id_remains_backward_compatible(self) -> None:
        self.assertEqual(extract_shop_id({"id": 58524, "title": "LUNA BELLA"}), 58524)

    def test_conflicting_explicit_shop_ids_fail_closed(self) -> None:
        identity = resolve_shop_identity({"shopId": 41000, "shop_id": 58524})
        self.assertIsNone(identity.shop_id)
        self.assertTrue(identity.conflict)

    def test_database_rejects_unprovable_connection_without_overwriting_valid_one(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            database = db.Database(str(Path(directory) / "bot.db"))
            database.upsert_user(1001, "tester", "Test")
            default = database.save_connection(
                1001,
                "encrypted-good-token",
                [{"shopId": 41000, "title": "Shop"}],
            )
            self.assertEqual(default, 41000)
            self.assertEqual(database.get_default_shop_id(1001), 41000)
            self.assertEqual(len(database.list_shops(1001)), 1)

            with self.assertRaisesRegex(ValueError, "uzum_shop_identity_unavailable"):
                database.save_connection(
                    1001,
                    "encrypted-bad-replacement",
                    [{"sellerId": 41000, "organizationId": 99}],
                )

            self.assertEqual(database.get_default_shop_id(1001), 41000)
            self.assertEqual(database.get_encrypted_token(1001), "encrypted-good-token")
            self.assertEqual([row["shop_id"] for row in database.list_shops(1001)], [41000])

    def test_duplicate_shop_rows_are_deduplicated_by_shop_id(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            database = db.Database(str(Path(directory) / "bot.db"))
            database.upsert_user(1002)
            default = database.save_connection(
                1002,
                "token",
                [
                    {"shopId": 58524, "title": "First"},
                    {"shopId": 58524, "title": "Duplicate"},
                    {"shopId": 75921, "title": "Second"},
                ],
            )
            self.assertEqual(default, 58524)
            self.assertEqual(
                [row["shop_id"] for row in database.list_shops(1002)],
                [58524, 75921],
            )


class R93ReportIdentityTests(unittest.TestCase):
    def test_same_title_different_products_do_not_merge_in_sales_report(self) -> None:
        rows = [
            {"product_id": 1, "title": "Same", "qty": 1, "revenue": 100, "payout": 80},
            {"product_id": 2, "title": "Same", "qty": 2, "revenue": 200, "payout": 160},
        ]
        grouped = seller_pdf_report._group_products(rows)
        self.assertEqual(len(grouped), 2)
        self.assertEqual({row["product_id"] for row in grouped}, {1, 2})
        self.assertEqual(sum(float(row["revenue"]) for row in grouped), 300)

    def test_same_product_variants_can_still_aggregate(self) -> None:
        rows = [
            {"product_id": 7, "sku_id": 71, "title": "Dress", "qty": 1, "revenue": 100},
            {"product_id": 7, "sku_id": 72, "title": "Dress renamed", "qty": 2, "revenue": 200},
        ]
        grouped = seller_pdf_report._group_products(rows)
        self.assertEqual(len(grouped), 1)
        self.assertEqual(grouped[0]["product_id"], 7)
        self.assertEqual(float(grouped[0]["qty"]), 3)
        self.assertEqual(float(grouped[0]["revenue"]), 300)

    def test_same_title_different_products_do_not_merge_in_stock_report(self) -> None:
        rows = [
            {"product_id": 10, "title": "Same", "fbo": 3, "fbs": 0, "total": 3},
            {"product_id": 11, "title": "Same", "fbo": 4, "fbs": 0, "total": 4},
        ]
        grouped = seller_pdf_report._group_stock(rows)
        self.assertEqual(len(grouped), 2)
        self.assertEqual({row["product_id"] for row in grouped}, {10, 11})
        self.assertEqual(sum(float(row["total"]) for row in grouped), 7)

    def test_same_title_without_stable_ids_never_merges(self) -> None:
        rows = [
            {"title": "Same", "qty": 1, "revenue": 100},
            {"title": "Same", "qty": 2, "revenue": 200},
        ]
        grouped = seller_pdf_report._group_products(rows)
        self.assertEqual(len(grouped), 2)
        self.assertEqual(sum(float(row["revenue"]) for row in grouped), 300)
        self.assertEqual(
            {row["group_identity_source"] for row in grouped},
            {"row_fallback_unmerged"},
        )

    def test_stock_product_rows_same_product_id_aggregate_variants(self) -> None:
        rows = [
            {"product_id": 20, "sku_id": 201, "product_title": "Dress", "fbo": 2, "fbs": 0, "total": 2, "price": 100},
            {"product_id": 20, "sku_id": 202, "product_title": "Dress", "fbo": 3, "fbs": 0, "total": 3, "price": 120},
        ]
        grouped = seller_reports.prepare_stock_product_rows(rows)
        self.assertEqual(len(grouped), 1)
        self.assertEqual(grouped[0]["product_id"], 20)
        self.assertEqual(float(grouped[0]["total"]), 5)
        self.assertEqual(grouped[0]["variant_count"], 2)

    def test_stock_product_rows_without_stable_identity_do_not_merge_by_title(self) -> None:
        rows = [
            {"product_title": "Same", "fbo": 2, "fbs": 0, "total": 2, "price": 100},
            {"product_title": "Same", "fbo": 3, "fbs": 0, "total": 3, "price": 120},
        ]
        grouped = seller_reports.prepare_stock_product_rows(rows)
        self.assertEqual(len(grouped), 2)
        self.assertEqual(sum(float(row["total"]) for row in grouped), 5)
        self.assertEqual(
            {row["group_identity_source"] for row in grouped},
            {"row_fallback_unmerged"},
        )


class R93CostIdentityTests(unittest.TestCase):
    def test_stable_sku_alias_keeps_documented_purchase_price(self) -> None:
        record = uzum_finance.stock_record(
            {
                "sku_id": 77001,
                "product_id": 10,
                "product_title": "Product",
                "sku_title": "Blue / XL",
                "purchase_price": 50_000,
            }
        )
        self.assertEqual(record["sku_key"], "77001")
        self.assertEqual(record["aliases"], ["77001"])
        self.assertEqual(record["sku_title"], "")
        self.assertEqual(record["purchase_price"], 50_000)
        self.assertTrue(record["identity_complete"])
        self.assertEqual(record["identity_reason"], "stable_sku_alias")

    def test_mutable_sku_title_alone_never_authorizes_cost_attribution(self) -> None:
        record = uzum_finance.stock_record(
            {
                "product_title": "Same product",
                "sku_title": "Blue / XL",
                "purchase_price": 65_000,
            }
        )
        self.assertEqual(record["aliases"], [])
        self.assertEqual(record["sku_title"], "")
        self.assertIsNone(record["purchase_price"])
        self.assertFalse(record["identity_complete"])
        self.assertTrue(str(record["sku_key"]).startswith("unresolved:"))

    def test_unidentified_same_title_rows_never_share_attributed_cost(self) -> None:
        records = uzum_finance.build_stock_records(
            [
                {
                    "product_title": "Same title",
                    "sku_title": "Blue",
                    "purchase_price": 40_000,
                    "raw": {"sourceRow": "A"},
                },
                {
                    "product_title": "Same title",
                    "sku_title": "Blue",
                    "purchase_price": 70_000,
                    "raw": {"sourceRow": "B"},
                },
            ]
        )
        self.assertEqual(len(records), 2)
        self.assertEqual(len({row["sku_key"] for row in records}), 2)
        self.assertTrue(all(row["purchase_price"] is None for row in records))
        self.assertTrue(all(row["identity_complete"] is False for row in records))
        self.assertTrue(all(row["aliases"] == [] for row in records))
        self.assertTrue(
            all(row["identity_reason"] == "stable_sku_alias_missing" for row in records)
        )

    def test_duplicate_unidentified_rows_still_cannot_restore_cost(self) -> None:
        source = {
            "product_title": "Same title",
            "sku_title": "Blue",
            "purchase_price": 55_000,
            "raw": {"sourceRow": "same"},
        }
        records = uzum_finance.build_stock_records([source, dict(source)])
        self.assertEqual(len(records), 1)
        self.assertIsNone(records[0]["purchase_price"])
        self.assertFalse(records[0]["identity_complete"])
        self.assertEqual(records[0]["aliases"], [])


class R93LowerBoundPresentationTests(unittest.TestCase):
    def test_source_note_explicitly_says_minimum_not_exact_or_uzum_decision(self) -> None:
        note = r93.stock_balance_source_note("ru", r93.LOWER_BOUND_SOURCE)
        self.assertIn("минимум", note.lower())
        self.assertIn("может быть выше", note.lower())
        self.assertIn("нулевой", note.lower())
        self.assertIn("не точное", note.lower())
        self.assertIn("не решение uzum", note.lower())

    def test_lower_bound_workbook_has_warning_and_row_status(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "lower_bound.xlsx"
            path = build_compensation_workbook(
                [
                    {
                        "title": "Product",
                        "sku": "XL",
                        "sku_id": "77",
                        "barcode": "0012345678901",
                        "quantity": 2,
                        "compensation": 50_000,
                        "total": 100_000,
                        "verified_lower_bound": True,
                        "missing_source": r93.LOWER_BOUND_SOURCE,
                    }
                ],
                output,
                kind="loss",
                lang="ru",
            )
            workbook = load_workbook(path)
            sheet = workbook["Потерянные товары"]
            self.assertIn("минимум", str(sheet["A1"].value).lower())
            self.assertEqual(sheet["G2"].value, "Статус данных")
            self.assertIn("минимум", str(sheet["G3"].value).lower())
            self.assertEqual(sheet["D3"].value, 2)
            workbook.close()

    def test_authoritative_workbook_keeps_existing_exact_layout(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "exact.xlsx"
            path = build_compensation_workbook(
                [
                    {
                        "title": "Exact",
                        "sku": "L",
                        "barcode": "1000000000001",
                        "quantity": 1,
                        "compensation": 90_000,
                        "total": 90_000,
                        "missing_source": "historical_fbo_reconciliation",
                    }
                ],
                output,
                kind="loss",
                lang="ru",
            )
            workbook = load_workbook(path)
            sheet = workbook["Потерянные товары"]
            self.assertEqual(
                [cell.value for cell in sheet[1]],
                [
                    "Название товара",
                    "Вариант / SKU",
                    "Штрих-код",
                    "Потеряно, шт.",
                    "Возмещение за 1 шт.",
                    "Сумма",
                ],
            )
            self.assertEqual(sheet["D2"].value, 1)
            workbook.close()


class R93CabinetScopeTests(unittest.TestCase):
    def test_audit_scope_never_uses_seller_id(self) -> None:
        self.assertEqual(r93.cabinet_shop_scope("/seller/shop/41000/return", None), 41000)
        self.assertEqual(r93.cabinet_shop_scope("/seller/finance", {"shopId": 58524}), 58524)
        self.assertIsNone(r93.cabinet_shop_scope("/seller/finance", {"sellerId": 58524}))


if __name__ == "__main__":
    unittest.main()
