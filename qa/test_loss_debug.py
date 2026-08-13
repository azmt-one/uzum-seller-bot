from __future__ import annotations

import unittest

from app.loss_debug import format_loss_debug, parse_loss_debug_shop_id


class LossDebugTests(unittest.TestCase):
    def test_parse_requires_exact_positive_shop_id(self) -> None:
        self.assertEqual(parse_loss_debug_shop_id("/loss_debug 41000"), 41000)
        self.assertEqual(
            parse_loss_debug_shop_id("/loss_debug@uzum_seller_assistant_bot 41000"),
            41000,
        )
        for value in (
            None,
            "",
            "/loss_debug",
            "/loss_debug 0",
            "/loss_debug -1",
            "/loss_debug 41000 extra",
            "/status 41000",
        ):
            self.assertIsNone(parse_loss_debug_shop_id(value))

    def test_incomplete_scan_never_looks_like_zero_loss_proof(self) -> None:
        text = format_loss_debug(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            source_user_id=123,
            rows=[],
            unavailable_filters=["HISTORY_FINANCE"],
            status={
                "missing_data_available": False,
                "history_attempted": True,
                "history_authoritative": False,
                "history_error": "outbound_sku_mapping_incomplete",
            },
        )
        self.assertIn("НЕПОЛНАЯ СВЕРКА", text)
        self.assertIn("нулевой результат нельзя считать отсутствием потерь", text)
        self.assertNotIn("Положительных строк потерь после полной сверки нет", text)

    def test_openapi_signal_does_not_hide_failed_history_scan(self) -> None:
        text = format_loss_debug(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            source_user_id=123,
            rows=[
                {
                    "sku_id": 44,
                    "sku_title": "OpenAPI SKU",
                    "missing": 1,
                    "data_source": "seller_openapi",
                }
            ],
            unavailable_filters=[],
            status={
                "missing_data_available": True,
                "history_attempted": True,
                "history_authoritative": False,
                "history_error": "invoices:RuntimeError",
            },
        )
        self.assertIn("НЕПОЛНАЯ СВЕРКА", text)
        self.assertIn("authoritative: <b>нет</b>", text)
        self.assertIn("Строк потерь: <b>1</b> · единиц: <b>1</b>", text)

    def test_truncated_filter_marks_scan_incomplete(self) -> None:
        text = format_loss_debug(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            source_user_id=123,
            rows=[],
            unavailable_filters=[],
            status={
                "missing_data_available": True,
                "history_attempted": True,
                "history_authoritative": True,
                "truncated_filters": ["ARCHIVE"],
            },
        )
        self.assertIn("НЕПОЛНАЯ СВЕРКА", text)
        self.assertIn("ARCHIVE", text)

    def test_authoritative_zero_is_reported_as_complete_zero(self) -> None:
        text = format_loss_debug(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            source_user_id=123,
            rows=[],
            unavailable_filters=[],
            status={
                "missing_data_available": True,
                "history_attempted": True,
                "history_authoritative": True,
                "history_error": "",
            },
        )
        self.assertIn("Сверка завершена", text)
        self.assertIn("Положительных строк потерь после полной сверки нет", text)

    def test_sources_and_units_are_visible(self) -> None:
        text = format_loss_debug(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            source_user_id=123,
            rows=[
                {
                    "barcode": "1000000000001",
                    "sku_title": "Historical SKU",
                    "missing": 3,
                    "data_source": "historical_fbo_reconciliation",
                },
                {
                    "sku_id": 22,
                    "sku_title": "Balance SKU",
                    "missing": 2,
                    "created": 10,
                    "accounted": 8,
                    "data_source": "seller_openapi_stock_balance",
                },
                {
                    "sku_id": 33,
                    "sku_title": "Explicit SKU",
                    "missing": 1,
                    "data_source": "seller_openapi",
                },
            ],
            unavailable_filters=[],
            status={
                "missing_data_available": True,
                "history_attempted": True,
                "history_authoritative": True,
                "missing_source": "mixed",
                "history_candidate_rows": 1,
                "history_candidate_units": 3,
                "stock_balance_candidate_rows": 1,
                "stock_balance_candidate_units": 2,
            },
        )
        self.assertIn("Строк потерь: <b>3</b> · единиц: <b>6</b>", text)
        self.assertIn("explicit=1, history=1, sku_balance=1", text)
        self.assertIn("1000000000001", text)
        self.assertIn("10→8", text)


if __name__ == "__main__":
    unittest.main()
