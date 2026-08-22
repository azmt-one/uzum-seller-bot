from __future__ import annotations

import asyncio
import os
import sys
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
STUBS = ROOT / "qa" / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

_temporary_db = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN",
    "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
)
os.environ.setdefault(
    "ENCRYPTION_KEY",
    "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=",
)
os.environ.setdefault("DB_PATH", str(Path(_temporary_db.name) / "truth-r93.db"))
os.environ.setdefault("NEW_ORDER_NOTIFICATIONS", "0")
os.environ.setdefault("SALE_NOTIFICATIONS", "0")

import admin_loss_diagnostics as diagnostics  # noqa: E402
import main  # noqa: E402
from app.data_integrity import DataStatus, TruthSnapshot  # noqa: E402
from seller_reports import (  # noqa: E402
    build_claim_pdf,
    build_compensation_workbook,
    build_daily_finance_pdf,
    build_daily_finance_workbook,
    prepare_compensation_rows,
)


def _pdf_text(path: Path) -> str:
    return "\n".join(page.extract_text() or "" for page in PdfReader(str(path)).pages)


class TruthReconciliationR93Tests(unittest.TestCase):
    def test_unverified_empty_loss_source_stays_unavailable(self) -> None:
        unavailable = main._build_loss_truth_snapshot(
            [],
            scan_status={
                "missing_data_available": False,
                "successful_filters": 3,
                "total_filters": 3,
                "sku_rows_scanned": 0,
                "seller_missing_field_rows": 0,
            },
            shop_id=113982,
            telegram_id=11201,
            unavailable_filters=[],
            kind="loss",
        )
        verified_empty = main._build_loss_truth_snapshot(
            [],
            scan_status={
                "missing_data_available": True,
                "successful_filters": 3,
                "total_filters": 3,
                "sku_rows_scanned": 0,
                "seller_missing_field_rows": 0,
            },
            shop_id=113982,
            telegram_id=11201,
            unavailable_filters=[],
            kind="loss",
        )

        self.assertEqual(unavailable.status, DataStatus.UNAVAILABLE)
        self.assertEqual(verified_empty.status, DataStatus.SUCCESS_EMPTY)

    def test_loss_notification_and_report_use_same_data(self) -> None:
        source_rows = [
            {
                "product_id": 11,
                "product_title": "Товар A",
                "sku_id": "SKU-A",
                "barcode": "BAR-A",
                "missing": 2,
                "defected": 0,
                "price": 100_000,
                "commission": 10,
                "missing_source": "official_left_out_report",
                "data_source": "official_left_out_report",
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
            },
            {
                "product_id": 12,
                "product_title": "Товар B",
                "sku_id": "SKU-B",
                "barcode": "BAR-B",
                "missing": 3,
                "defected": 0,
                "price": 200_000,
                "commission": 12,
                "missing_source": "official_left_out_report",
                "data_source": "official_left_out_report",
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
            },
        ]
        report_rows, report_summary = prepare_compensation_rows(
            source_rows,
            kind="loss",
        )
        truth = main._build_loss_truth_snapshot(
            source_rows,
            scan_status={
                "history_left_out_rows": 2,
                "history_left_out_units": 5,
                "history_left_out_available": True,
                "history_left_out_parse_complete": True,
                "history_left_out_scope_complete": True,
                "history_left_out_positive_authoritative": True,
                "missing_data_available": True,
                "successful_filters": 0,
                "total_filters": 3,
            },
            shop_id=41000,
            telegram_id=1,
            # Seller product access is independent from the official XLSX.
            unavailable_filters=["SELLER_ALL"],
            kind="loss",
        )
        no_damage = TruthSnapshot.build(
            kind="damage",
            shop_id=41000,
            status=DataStatus.SUCCESS_EMPTY,
            rows=[],
            source_endpoint="/v1/product/shop/:shop_id",
            source_scope="seller_api",
            fetched_at=truth.fetched_at,
        )
        current = main._loss_watch_snapshot(
            source_rows,
            loss_truth=truth,
            damage_truth=no_damage,
        )
        changes = main.calculate_loss_defect_changes(
            {},
            current,
            notify_losses=True,
            notify_defects=False,
        )
        notification = main.build_loss_defect_notification(
            41000,
            changes,
            lang="ru",
        )

        self.assertEqual(truth.total("quantity"), 5)
        self.assertEqual(truth.status, DataStatus.SUCCESS_WITH_DATA)
        self.assertIn("LEFT_OUT_REPORT", truth.source_endpoint)
        self.assertEqual(truth.notes, ())
        self.assertEqual(report_summary["quantity"], 5)
        self.assertEqual(sum(item["missing_delta"] for item in changes), 5)
        self.assertIn("+5 шт.", notification)
        self.assertIn("SKU-A", notification)
        self.assertIn("SKU-B", notification)

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            excel_path = build_compensation_workbook(
                report_rows,
                root / "loss.xlsx",
                kind="loss",
                lang="ru",
            )
            pdf_path = build_claim_pdf(
                report_rows,
                root / "loss.pdf",
                kind="loss",
                shop_id=41000,
                seller_details={
                    "full_name": "QA Seller",
                    "company": "QA Company",
                    "tax_id": "123456789",
                    "bank_account": "20208000000000000001",
                    "mfo": "00001",
                },
                lang="ru",
            )

            workbook = load_workbook(excel_path, data_only=False)
            sheet = workbook.active
            excel_rows = {
                str(sheet.cell(row, 2).value): int(sheet.cell(row, 4).value or 0)
                for row in range(2, sheet.max_row)
            }
            excel_total = int(sheet.cell(sheet.max_row, 4).value or 0)
            workbook.close()
            pdf_text = _pdf_text(Path(pdf_path))

        self.assertEqual(excel_total, 5)
        self.assertEqual(excel_rows, {"SKU-A": 2, "SKU-B": 3})
        self.assertIn("SKU-A", pdf_text)
        self.assertIn("SKU-B", pdf_text)
        self.assertIn("5", pdf_text)

    def test_sales_notification_telegram_excel_pdf_use_same_data(self) -> None:
        report_day = datetime(2026, 8, 20, tzinfo=main.UZT)
        amounts = (100_000, 200_000, 300_000)
        rows = [
            {
                "shopId": 41000,
                "orderId": f"ORDER-{index}",
                "saleId": f"SALE-{index}",
                "skuId": f"SKU-{index}",
                "productTitle": f"Товар {index}",
                "amount": 1,
                "sellerPrice": amount,
                "commission": amount * 0.10,
                "logisticDeliveryFee": amount * 0.05,
                "sellerProfit": amount * 0.85,
                "withdrawnProfit": 0,
                "purchasePrice": 10_000,
                "status": "DELIVERED",
                "date": report_day.replace(hour=10 + index).isoformat(),
                "dateIssued": report_day.replace(hour=12 + index).isoformat(),
                "updatedAt": report_day.replace(hour=13 + index).isoformat(),
            }
            for index, amount in enumerate(amounts, start=1)
        ]
        stats = main._build_noorza_today_stats(rows)
        digest = main._sale_digest_payload(rows)
        notification = main.build_sale_digest_message(
            digest,
            shop_id=41000,
            lang="ru",
        )
        telegram = main._format_premium_period_report(
            "Продажи",
            "Savdo",
            41000,
            stats,
            rows,
            main._build_noorza_today_stats([]),
            lang="ru",
        )
        payload = main._market_daily_shop_payload(
            rows,
            start=report_day,
            end=report_day.replace(day=21),
            costs={},
            settings={
                "tax_percent": 0,
                "advertising_monthly": 0,
                "storage_monthly": 0,
                "other_monthly": 0,
            },
            expense_summary={
                "available": True,
                "total": 0,
                "deductions": 0,
                "refunds": 0,
                "rows": [],
            },
            shop_id=41000,
            shop_name="QA",
        )

        self.assertEqual(stats["revenue"], 600_000)
        self.assertEqual(digest["revenue"], 600_000)
        self.assertEqual(payload["accepted"]["revenue"], 600_000)
        self.assertIn("600 000", notification)
        self.assertIn("600 000", telegram)

        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            excel_path = build_daily_finance_workbook(
                payload,
                root / "sales.xlsx",
                lang="ru",
            )
            pdf_path = build_daily_finance_pdf(
                payload,
                root / "sales.pdf",
                lang="ru",
            )
            workbook = load_workbook(excel_path, data_only=False)
            sheet = workbook["Сводка"]
            revenue_cell = next(
                sheet.cell(row, 2).value
                for row in range(1, sheet.max_row + 1)
                if sheet.cell(row, 1).value == "Выручка"
            )
            workbook.close()
            pdf_text = _pdf_text(Path(pdf_path))

        self.assertEqual(float(revenue_cell), 600_000)
        self.assertIn("600 000", pdf_text)

    def test_hourly_digest_does_not_turn_missing_finance_into_zero(self) -> None:
        period_start = datetime(2026, 8, 20, 9, tzinfo=main.UZT)
        period_end = datetime(2026, 8, 20, 10, tzinfo=main.UZT)
        row = {
            "shopId": 41091,
            "orderId": "ORDER-MISSING-FINANCE",
            "saleId": "SALE-MISSING-FINANCE",
            "skuId": "SKU-MISSING-FINANCE",
            "productTitle": "Товар без финансовой разбивки",
            "amount": 1,
            "sellerPrice": 100_000,
            "status": "DELIVERED",
            "date": period_start.isoformat(),
        }

        memory_summary = main.summarize_sales_digest_items(
            [row],
            shop_id=41091,
            period_start=period_start,
            period_end=period_end,
        )
        self.assertIsNone(memory_summary["commission"])
        self.assertIsNone(memory_summary["logistics"])
        self.assertIsNone(memory_summary["payout"])
        memory_text = main.build_sales_digest_message(memory_summary, lang="ru")
        self.assertIn("временно недоступно", memory_text)
        self.assertNotIn("Комиссия: <b>0", memory_text)
        self.assertNotIn("К выплате: <b>0", memory_text)

        telegram_id = 990091
        main.enqueue_sales_digest_events(
            telegram_id,
            41091,
            [row],
            detected_at=period_end,
        )
        stored_summary = main.load_sales_digest_summary(
            telegram_id,
            41091,
            period_start=period_start,
            period_end=period_end,
        )
        self.assertIsNone(stored_summary["commission"])
        self.assertIsNone(stored_summary["logistics"])
        self.assertIsNone(stored_summary["payout"])
        main.mark_sales_digest_sent(
            telegram_id,
            41091,
            sent_at=period_end,
            clear_queue=True,
        )

    def test_profit_result_is_unavailable_instead_of_zero(self) -> None:
        business = main.calculate_business_profit(
            {
                "coverage": 1.0,
                "missing_count": 0,
                "cost_total": 40_000,
                "known_revenue": 100_000,
                "known_payout": 0,
                "known_count": 1,
                "known_payout_complete": False,
                "known_commission_complete": False,
                "known_logistics_complete": False,
            },
            {
                "revenue": 100_000,
                "payout_total": 0,
                "commission": 0,
                "logistics": 0,
                "payout_complete": False,
                "commission_complete": False,
                "logistics_complete": False,
            },
            {
                "tax_percent": 4,
                "advertising_monthly": 0,
                "storage_monthly": 0,
                "other_monthly": 0,
            },
            uzum_expenses={
                "available": True,
                "total": 0,
                "deductions": 0,
                "refunds": 0,
            },
        )
        self.assertFalse(business["result_available"])
        self.assertIsNone(business["net_profit"])
        text = "\n".join(main._format_profit_bridge_lines(business, lang="ru"))
        self.assertIn("Данные временно недоступны", text)
        self.assertNotIn("Чистая прибыль: <b>0", text)

    def test_management_excel_preserves_unavailable_cells(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = main.build_premium_workbook(
                {
                    "shop_id": 41000,
                    "generated_at": datetime(2026, 8, 20, 12),
                    "periods": [
                        {
                            "key": "30d",
                            "orders": 1,
                            "units": 1,
                            "revenue": 100_000,
                            "payout_total": 0,
                            "payout_complete": False,
                        }
                    ],
                    "sales": [
                        {
                            "date": datetime(2026, 8, 20, 10),
                            "kind": "sale",
                            "order_id": "ORDER-1",
                            "title": "Товар",
                            "sku": "SKU-1",
                            "qty": 1,
                            "revenue": 100_000,
                            "commission": None,
                            "logistics": None,
                            "payout": None,
                        }
                    ],
                    "products": [],
                    "stock": [],
                    "actions": [],
                    "lost": [],
                    "loss_data_available": False,
                    "business_profit": {
                        "result_available": False,
                        "complete": False,
                        "net_profit": None,
                        "uzum_expenses_available": False,
                    },
                },
                Path(directory) / "unavailable.xlsx",
                lang="ru",
            )
            workbook = load_workbook(path, data_only=False)
            summary = workbook["Сводка"]
            payout_row = next(
                row
                for row in range(1, summary.max_row + 1)
                if summary.cell(row, 1).value == "К выплате"
            )
            unavailable_row = next(
                row
                for row in range(1, summary.max_row + 1)
                if summary.cell(row, 1).value == "Данные временно недоступны"
            )
            sales = workbook["Продажи"]
            self.assertIsNone(summary.cell(payout_row, 2).value)
            self.assertIsNone(summary.cell(unavailable_row, 2).value)
            self.assertIsNone(sales.cell(4, 8).value)
            self.assertIsNone(sales.cell(4, 10).value)
            self.assertIsNone(sales.cell(sales.max_row, 8).value)
            self.assertIsNone(sales.cell(sales.max_row, 10).value)
            workbook.close()

    def test_multi_shop_partial_scope_has_no_partial_total(self) -> None:
        text = main._format_all_shops_balance(
            "за 30 дней",
            2,
            {
                "shop_scope_complete": False,
                "orders": 1,
                "rows": 1,
                "units": 1,
                "revenue": 123_456,
            },
            [
                "• <code>41000</code>: 123 456",
                "• <code>41001</code>: API временно недоступен",
            ],
        )
        headline = text.split("<b>🏪 По магазинам:</b>", 1)[0]
        self.assertIn("Сводный итог временно недоступен", headline)
        self.assertNotIn("123 456", headline)

    def test_multi_shop_digest_does_not_sum_unknown_finance(self) -> None:
        period_start = datetime(2026, 8, 20, 8, tzinfo=timezone.utc)
        period_end = datetime(2026, 8, 20, 9, tzinfo=timezone.utc)
        message = main.build_multi_shop_sales_digest_message(
            [
                {
                    "shop_id": 41000,
                    "positions": 1,
                    "orders": 1,
                    "units": 1,
                    "revenue": 100_000,
                    "commission": 10_000,
                    "logistics": 5_000,
                    "payout": 85_000,
                    "commission_complete": True,
                    "logistics_complete": True,
                    "payout_complete": True,
                    "period_start": period_start,
                    "period_end": period_end,
                },
                {
                    "shop_id": 41001,
                    "positions": 1,
                    "orders": 1,
                    "units": 1,
                    "revenue": 200_000,
                    "commission": None,
                    "logistics": None,
                    "payout": None,
                    "commission_complete": False,
                    "logistics_complete": False,
                    "payout_complete": False,
                    "period_start": period_start,
                    "period_end": period_end,
                },
            ],
            lang="ru",
            watched_shop_count=2,
        )
        self.assertIn("Общая выручка: <b>300 000 сум</b>", message)
        self.assertIn("Комиссия: <b>временно недоступно</b>", message)
        self.assertIn("Логистика: <b>временно недоступно</b>", message)
        self.assertIn("Всего к выплате: <b>временно недоступно</b>", message)
        self.assertNotIn("Комиссия: <b>10 000", message)

    def test_daily_multi_shop_partial_scope_hides_every_total(self) -> None:
        text = main._format_market_daily_report(
            {
                "date": datetime(2026, 8, 20).date(),
                "shops_count": 2,
                "successful_shops": 1,
                "finance_data_available": False,
                "accepted": {"orders": 1, "units": 1, "revenue": 123_456},
                "issued": {"orders": 1, "units": 1, "revenue": 123_456},
                "cancellations": 0,
                "business": {},
                "errors": ["41001: API unavailable"],
            },
            lang="ru",
        )
        self.assertIn("Данные временно недоступны", text)
        self.assertIn("Проверено: <b>1/2</b>", text)
        self.assertNotIn("123 456", text)
        self.assertNotIn("Принято заказов: 1", text)

    def test_fbs_count_does_not_turn_unknown_shape_into_zero(self) -> None:
        class Client:
            async def _request(self, method: str, path: str) -> dict[str, str]:
                return {"status": "ok"}

        self.assertEqual(main._extract_count({"total": 0}), 0)
        self.assertIsNone(main._extract_count({"status": "ok"}))
        with self.assertRaises(main.DataValidationError):
            asyncio.run(
                main._fbs_order_count(
                    Client(),
                    41000,
                    "CREATED",
                    date_from_ms=1,
                    date_to_ms=2,
                )
            )

    def test_unknown_review_rating_is_not_a_fake_low_rating(self) -> None:
        self.assertIsNone(main._review_rating_value({}))
        self.assertIsNone(main._review_rating_value({"rating": "broken"}))
        self.assertEqual(main._review_rating_value({"rating": 3}), 3)

    def test_today_dashboard_never_presents_stale_cache_as_live(self) -> None:
        telegram_id = 880093
        shop_id = 41093
        original_default_shop = getattr(main.db, "get_default_shop_id", None)
        original_language = main.get_user_language
        stale_at = datetime(2026, 8, 19, 8, tzinfo=timezone.utc).isoformat()
        main.db.get_default_shop_id = lambda _telegram_id: shop_id
        main.get_user_language = lambda _telegram_id: "ru"
        try:
            with main.db.connect() as connection:
                connection.execute(
                    """
                    INSERT INTO dashboard_cache (
                        telegram_id, shop_id, payload_json, refreshed_at
                    ) VALUES (?, ?, ?, ?)
                    ON CONFLICT (telegram_id, shop_id) DO UPDATE SET
                        payload_json = excluded.payload_json,
                        refreshed_at = excluded.refreshed_at
                    """,
                    (
                        telegram_id,
                        shop_id,
                        '{"sales":{"business_date":"2026-08-19",'
                        '"orders":9,"units":9,"revenue":999999}}',
                        stale_at,
                    ),
                )
                connection.execute(
                    """
                    INSERT INTO stock_watch_snapshot (
                        telegram_id, shop_id, watch_type,
                        snapshot_json, updated_at
                    ) VALUES (?, ?, 'zero', ?, ?)
                    ON CONFLICT (telegram_id, shop_id, watch_type) DO UPDATE SET
                        snapshot_json = excluded.snapshot_json,
                        updated_at = excluded.updated_at
                    """,
                    (
                        telegram_id,
                        shop_id,
                        '{"SKU":{"total":0,"sellable_total":0,'
                        '"physical_total":0,"sale_eligible":true}}',
                        stale_at,
                    ),
                )
                connection.commit()
            text = main._today_dashboard_text(telegram_id)
        finally:
            if original_default_shop is None:
                delattr(main.db, "get_default_shop_id")
            else:
                main.db.get_default_shop_id = original_default_shop
            main.get_user_language = original_language
        self.assertIn("Продажи: <b>данные временно недоступны</b>", text)
        self.assertIn("Остатки: <b>данные временно недоступны</b>", text)
        self.assertNotIn("999 999", text)
        self.assertNotIn("Закончились: <b>1", text)

    def test_delayed_loss_alert_is_suppressed_after_loss_disappears(self) -> None:
        telegram_id = 880094
        shop_id = 41094
        sku_key = "sku:DELAYED"
        current = {
            sku_key: {
                "sku_key": sku_key,
                "missing_qty": 2,
                "defected_qty": 0,
                "missing_data_status": "SUCCESS_WITH_DATA",
                "defected_data_status": "SUCCESS_EMPTY",
            }
        }
        main.save_product_loss_snapshot(
            telegram_id,
            shop_id,
            current,
            reset_absent=True,
        )
        saved = main.load_product_loss_snapshot(telegram_id, shop_id)
        self.assertIsNone(saved[sku_key]["price"])
        payload = {
            "changes": [
                {
                    "sku_key": sku_key,
                    "missing_qty": 2,
                    "defected_qty": 0,
                    "missing_delta": 2,
                    "defected_delta": 0,
                }
            ]
        }
        self.assertTrue(
            main._loss_outbox_payload_is_current(
                telegram_id,
                shop_id,
                payload,
            )
        )
        main.save_product_loss_snapshot(
            telegram_id,
            shop_id,
            {},
            reset_absent=True,
        )
        self.assertFalse(
            main._loss_outbox_payload_is_current(
                telegram_id,
                shop_id,
                payload,
            )
        )

    def test_missing_sale_amount_and_order_id_never_become_zero(self) -> None:
        period_start = datetime(2026, 8, 20, 9, tzinfo=main.UZT)
        period_end = datetime(2026, 8, 20, 10, tzinfo=main.UZT)
        row = {
            "saleId": "SALE-WITHOUT-AMOUNT",
            "skuId": "SKU-WITHOUT-AMOUNT",
            "productTitle": "Продажа без суммы",
            "amount": 1,
            "status": "DELIVERED",
            "date": period_start.isoformat(),
        }

        stats = main._build_noorza_today_stats([row])
        self.assertFalse(stats["revenue_complete"])
        self.assertFalse(stats["orders_complete"])
        self.assertIsNone(stats["revenue"])
        self.assertIsNone(stats["orders"])
        self.assertIsNone(stats["average_order"])

        instant = main.build_new_sale_message(row, shop_id=41000, lang="ru")
        self.assertIn("Сумма: <b>временно недоступно", instant)
        self.assertIn("Цена за 1 шт.: <b>временно недоступно", instant)
        self.assertNotIn("Сумма: <b>0 сум", instant)

        hourly = main.summarize_sales_digest_items(
            [row],
            shop_id=41000,
            period_start=period_start,
            period_end=period_end,
        )
        hourly_text = main.build_sales_digest_message(hourly, lang="ru")
        self.assertIn("Выручка: <b>временно недоступно", hourly_text)
        self.assertIn("Заказов: <b>временно недоступно", hourly_text)
        self.assertIn("Средний чек: <b>временно недоступно", hourly_text)

        legacy_stats = main._build_sales_stats([row])
        period_text = main._format_sales_details(
            7,
            41000,
            legacy_stats,
            {"content": [row]},
        )
        self.assertIn("Выручка: <b>временно недоступно", period_text)
        self.assertIn("денежные итоги скрыты", period_text)

    def test_missing_sale_quantity_never_certifies_empty_period(self) -> None:
        row = {
            "orderId": "ORDER-WITHOUT-QUANTITY",
            "skuId": "SKU-WITHOUT-QUANTITY",
            "productTitle": "Продажа без количества",
            "sellerPrice": 125_000,
            "status": "DELIVERED",
            "date": datetime(2026, 8, 20, 10, tzinfo=main.UZT).isoformat(),
        }

        stats = main._build_noorza_today_stats([row])
        self.assertFalse(stats["units_complete"])
        self.assertFalse(stats["rows_complete"])
        self.assertFalse(stats["revenue_complete"])
        self.assertFalse(stats["orders_complete"])
        self.assertIsNone(stats["revenue"])
        self.assertIsNone(stats["orders"])
        self.assertEqual(
            main._finance_quantity_text(stats, lang="ru"),
            "временно недоступно",
        )

        message = main.build_new_sale_message(row, shop_id=41000, lang="ru")
        self.assertIn("Кол-во: <b>временно недоступно", message)
        self.assertIn("Сумма: <b>временно недоступно", message)
        self.assertNotIn("Сумма: <b>0 сум", message)

        normalized = main._normalize_finance_rows([row])
        self.assertEqual(len(normalized), 1)
        self.assertIsNone(normalized[0]["qty"])
        self.assertIsNone(normalized[0]["revenue"])

        digest = main._sale_digest_payload([row])
        self.assertIsNone(digest["rows"])
        self.assertIsNone(digest["units"])
        self.assertIsNone(digest["revenue"])

        hourly = main.summarize_sales_digest_items(
            [row],
            shop_id=41000,
            period_start=datetime(2026, 8, 20, 9, tzinfo=main.UZT),
            period_end=datetime(2026, 8, 20, 10, tzinfo=main.UZT),
        )
        self.assertFalse(hourly["units_complete"])
        self.assertIsNone(hourly["units"])
        hourly_text = main.build_sales_digest_message(hourly, lang="ru")
        self.assertIn("Продано: <b>временно недоступно", hourly_text)
        self.assertNotIn("Продано: <b>0 шт", hourly_text)

        telegram_id = 880095
        shop_id = 41095
        main._save_finance_watch_rows(telegram_id, shop_id, [row])
        self.assertEqual(
            main._load_finance_watch_state(telegram_id, shop_id),
            {},
        )

    def test_unknown_multi_shop_cost_coverage_is_not_zero_percent(self) -> None:
        original_language = main.get_user_language
        main.get_user_language = lambda _telegram_id: "ru"
        try:
            text = main._format_all_shops_business(
                880096,
                days=30,
                shops_count=2,
                totals={
                    "complete": False,
                    "shop_scope_complete": True,
                    "orders": None,
                    "orders_complete": False,
                    "units": 1,
                    "units_complete": True,
                    "cancelled": 0,
                    "returns": 0,
                    "returns_complete": True,
                    "coverage": None,
                    "coverage_complete": False,
                    "result_available": False,
                    "expenses_available": False,
                    "failed_shops": 0,
                },
                per_shop=[],
            )
        finally:
            main.get_user_language = original_language
        self.assertIn(
            "Покрытие себестоимостью: <b>временно недоступно",
            text,
        )
        self.assertNotIn("Покрытие себестоимостью: <b>0.0%", text)

    def test_missing_cancellation_amount_is_not_zero(self) -> None:
        row = {
            "orderId": "ORDER-CANCEL-NO-AMOUNT",
            "skuId": "SKU-CANCEL-NO-AMOUNT",
            "productTitle": "Отмена без суммы",
            "amount": 1,
            "cancelled": 1,
            "status": "CANCELLED",
        }
        text = main.build_cancel_message(row, shop_id=41000, lang="ru")
        self.assertIn("Сумма отмены: <b>временно недоступно", text)
        self.assertNotIn("Сумма отмены: <b>0 сум", text)

        amount, complete = main._finance_cancelled_value_summary([row])
        self.assertFalse(complete)
        self.assertIsNone(amount)
        stats = main._build_noorza_today_stats([row])
        stats["cancelled_value"] = amount
        stats["cancelled_value_complete"] = complete
        actions = main._build_premium_actions([], [], stats)
        self.assertEqual(len(actions), 1)
        self.assertIsNone(actions[0]["amount"])

    def test_unknown_action_amount_hides_business_value_total(self) -> None:
        telegram_id = 880095
        shop_id = 41095
        original_language = main.get_user_language
        main.get_user_language = lambda _telegram_id: "ru"
        try:
            text = main._business_value_text(
                telegram_id,
                shop_id,
                {
                    "actions": [
                        {
                            "category_ru": "Потери склада",
                            "amount": None,
                        }
                    ]
                },
            )
        finally:
            main.get_user_language = original_language
        self.assertIn("Сейчас под контролем: <b>временно недоступно", text)
        self.assertNotIn("Сейчас под контролем: <b>0 сум", text)

    def test_fbs_notification_does_not_invent_quantity_one(self) -> None:
        text = main.build_fbs_order_notification(
            {
                "orderId": 123,
                "productTitle": "FBS без количества",
            },
            shop_id=41000,
            lang="ru",
        )
        self.assertIn("Количество: <b>временно недоступно", text)
        self.assertNotIn("Количество: <b>1</b>", text)

    def test_replenishment_skips_undated_sales_instead_of_guessing_window(self) -> None:
        stock = {
            "sku_id": "SKU-UNDATED",
            "product_title": "Товар без даты продажи",
            "sale_eligible": True,
            "availability_state": "sellable",
            "sellable_total": 1,
            "physical_total": 1,
            "total": 1,
            "fbo": 1,
            "fbs": 0,
            "price": 100_000,
        }
        sale = {
            "skuId": "SKU-UNDATED",
            "amount": 30,
            "status": "DELIVERED",
        }
        plan = main.build_replenishment_plan(
            [stock],
            [sale],
            {
                "low_stock_threshold": 5,
                "lead_time_days": 3,
                "safety_days": 2,
                "target_cover_days": 30,
            },
            now=datetime(2026, 8, 20, 10, tzinfo=main.UZT),
        )
        self.assertEqual(len(plan), 1)
        self.assertEqual(plan[0]["forecast_source"], "unavailable")
        self.assertEqual(plan[0]["avg_daily"], 0)
        self.assertEqual(plan[0]["recommended_qty"], 0)

        self.assertEqual(
            main._finance_rows_for_last_days(
                [sale],
                7,
                now=datetime(2026, 8, 20, 10, tzinfo=main.UZT),
            ),
            [],
        )

    def test_unidentified_sale_cannot_prove_zero_sales_for_stock(self) -> None:
        stock = {
            "sku_id": "SKU-STOCK",
            "product_title": "Товар на складе",
            "sale_eligible": True,
            "availability_state": "sellable",
            "sellable_total": 5,
            "physical_total": 5,
            "total": 5,
            "fbo": 5,
            "fbs": 0,
            "price": 100_000,
        }
        unidentified_sale = {
            "amount": 1,
            "sellerPrice": 100_000,
            "status": "DELIVERED",
            "date": datetime(2026, 8, 20, 10, tzinfo=main.UZT).isoformat(),
        }
        stock_rows, _ = main._build_stock_report_rows(
            [stock],
            [unidentified_sale],
        )
        self.assertIsNone(stock_rows[0]["sold_7"])
        self.assertFalse(stock_rows[0]["sold_7_complete"])
        self.assertIn("Finance", stock_rows[0]["action_ru"])

        plan = main.build_replenishment_plan(
            [stock],
            [unidentified_sale],
            {
                "low_stock_threshold": 5,
                "lead_time_days": 3,
                "safety_days": 2,
                "target_cover_days": 30,
            },
            now=datetime(2026, 8, 20, 12, tzinfo=main.UZT),
        )
        self.assertEqual(plan[0]["forecast_source"], "unavailable")

    def test_daily_export_keeps_unknown_revenue_blank(self) -> None:
        report_day = datetime(2026, 8, 20, tzinfo=main.UZT)
        row = {
            "orderId": "ORDER-NO-REVENUE",
            "skuId": "SKU-NO-REVENUE",
            "productTitle": "Товар без суммы",
            "amount": 1,
            "sellerProfit": 80_000,
            "purchasePrice": 20_000,
            "status": "DELIVERED",
            "date": report_day.replace(hour=10).isoformat(),
        }
        payload = main._market_daily_shop_payload(
            [row],
            start=report_day,
            end=report_day.replace(day=21),
            costs={},
            settings={
                "tax_percent": 4,
                "advertising_monthly": 0,
                "storage_monthly": 0,
                "other_monthly": 0,
            },
            expense_summary={
                "available": True,
                "total": 0,
                "deductions": 0,
                "refunds": 0,
                "rows": [],
            },
            shop_id=41000,
            shop_name="QA",
        )
        self.assertIsNone(payload["accepted"]["revenue"])
        self.assertIsNone(payload["business"]["calculation_revenue"])
        self.assertIsNone(payload["products"][0]["revenue"])

        with tempfile.TemporaryDirectory() as directory:
            path = build_daily_finance_workbook(
                payload,
                Path(directory) / "unknown-revenue.xlsx",
                lang="ru",
            )
            workbook = load_workbook(path, data_only=False)
            summary = workbook["Сводка"]
            revenue_row = next(
                index
                for index in range(1, summary.max_row + 1)
                if summary.cell(index, 1).value == "Выручка"
            )
            self.assertIsNone(summary.cell(revenue_row, 2).value)
            self.assertIsNone(workbook["Товары"]["C2"].value)
            workbook.close()

    def test_daily_reports_distinguish_empty_from_unavailable(self) -> None:
        base = {
            "date": datetime(2026, 8, 20).date(),
            "shop_id": 41000,
            "accepted": {},
            "issued": {},
            "business": {},
            "products": [],
            "complete": False,
        }
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            unavailable_path = build_daily_finance_workbook(
                {**base, "finance_data_available": False},
                root / "unavailable.xlsx",
                lang="ru",
            )
            empty_path = build_daily_finance_workbook(
                {**base, "finance_data_available": True},
                root / "empty.xlsx",
                lang="ru",
            )
            unavailable = load_workbook(unavailable_path, data_only=False)
            empty = load_workbook(empty_path, data_only=False)
            self.assertEqual(
                unavailable["Товары"]["A2"].value,
                "Данные временно недоступны",
            )
            self.assertIsNone(unavailable["Товары"]["B3"].value)
            self.assertEqual(empty["Товары"]["A2"].value, "Нет продаж")
            self.assertEqual(empty["Товары"]["B3"].value, 0)
            unavailable.close()
            empty.close()

    def test_fbo_does_not_infer_accepted_remainder(self) -> None:
        summary = main.summarize_fbo_acceptance(
            {"id": 1, "invoiceNumber": "FBO-1", "status": "COMPLETED"},
            [
                {
                    "productTitle": "Товар",
                    "skuId": "SKU-A",
                    "quantityToStock": 10,
                    "quantityRejected": 2,
                }
            ],
            shop_id=41000,
        )
        text = main.build_fbo_acceptance_notification(summary, lang="ru")
        self.assertFalse(summary["accepted_known"])
        self.assertEqual(summary["outcome"], "unknown")
        self.assertIsNone(summary["acceptance_rate"])
        self.assertIn("итог уточняется", text)
        self.assertNotIn("Принято: <b>8", text)

    def test_fbo_fully_accepted_uses_explicit_quantities(self) -> None:
        invoice = {
            "id": 2,
            "invoiceNumber": "FBO-2",
            "status": "COMPLETED",
            "totalToStock": 10,
            "totalAccepted": 10,
        }
        summary = main.summarize_fbo_acceptance(
            invoice,
            [{"skuId": "SKU-A", "quantityToStock": 10, "quantityAccepted": 10}],
            shop_id=41000,
        )
        self.assertTrue(main.fbo_invoice_acceptance_is_terminal(invoice))
        self.assertEqual(summary["outcome"], "success")
        self.assertEqual(summary["accepted_qty"], 10)
        self.assertEqual(summary["not_accepted_qty"], 0)

    def test_fbo_partial_acceptance_reconciles_explicit_problem(self) -> None:
        summary = main.summarize_fbo_acceptance(
            {
                "id": 3,
                "invoiceNumber": "FBO-3",
                "status": "PARTIALLY_ACCEPTED",
                "totalToStock": 10,
                "totalAccepted": 8,
                "totalNotAccepted": 2,
            },
            [
                {
                    "skuId": "SKU-A",
                    "quantityToStock": 10,
                    "quantityAccepted": 8,
                    "quantityRejected": 2,
                }
            ],
            shop_id=41000,
        )
        self.assertEqual(summary["outcome"], "discrepancy")
        self.assertEqual(summary["accepted_qty"], 8)
        self.assertEqual(summary["not_accepted_qty"], 2)
        self.assertEqual(summary["problem_items"][0]["sku"], "SKU-A")

    def test_fbo_defect_is_not_double_counted(self) -> None:
        summary = main.summarize_fbo_acceptance(
            {
                "id": 4,
                "status": "COMPLETED",
                "totalToStock": 10,
                "totalAccepted": 8,
                "totalDefected": 2,
            },
            [
                {
                    "skuId": "SKU-A",
                    "quantityToStock": 10,
                    "quantityAccepted": 8,
                    "quantityDefected": 2,
                    "quantityRejected": 2,
                }
            ],
            shop_id=41000,
        )
        self.assertEqual(summary["not_accepted_qty"], 2)
        self.assertEqual(summary["defected_qty"], 2)

    def test_fbo_processing_status_is_not_terminal(self) -> None:
        invoice = {
            "id": 5,
            "status": "PROCESSING",
            "totalToStock": 10,
            "totalAccepted": 8,
        }
        self.assertFalse(main.fbo_invoice_acceptance_is_terminal(invoice))

    def test_fbo_partial_product_page_is_not_an_exact_discrepancy(self) -> None:
        summary = main.summarize_fbo_acceptance(
            {
                "id": 6,
                "status": "COMPLETED",
                "totalToStock": 10,
            },
            [
                {
                    "skuId": "SKU-PARTIAL",
                    "quantityToStock": 5,
                    "quantityAccepted": 5,
                }
            ],
            shop_id=41000,
        )
        self.assertEqual(summary["outcome"], "unknown")
        self.assertFalse(summary["accepted_known"])
        self.assertFalse(summary["product_details_complete"])
        self.assertIsNone(summary["acceptance_rate"])


class ManagerOnlyLossDiagnosticTests(unittest.IsolatedAsyncioTestCase):
    async def test_manager_only_scan_uses_direct_cabinet_missing(self) -> None:
        calls: list[str] = []

        async def fake_load(
            cabinet,
            shop_id,
            *,
            max_pages,
            page_size,
            product_filter,
        ):
            calls.append(product_filter)
            missing = 3 if product_filter == "ARCHIVED" else 0
            return [
                {
                    "productId": 571,
                    "title": "QA cabinet loss product",
                    "skuList": [
                        {
                            "skuId": 572,
                            "quantityMissing": missing,
                            "quantityDefected": 0,
                        }
                    ],
                }
            ]

        async def fake_history(
            client,
            shop_id,
            products,
            scan_status,
            merged,
            row_key,
            **kwargs,
        ):
            del client, shop_id, products, merged, row_key, kwargs
            scan_status.update(
                history_attempted=True,
                history_sources_loaded=True,
                history_model_supported=True,
                history_available=True,
                history_authoritative=True,
                history_zero_authoritative=True,
                history_formula_version=18,
                history_mapping_strategy="qa_manager_full_history",
                history_error="",
            )
            return []

        original_access = main.cabinet_loss_access_enabled_for_shop
        original_client = main.get_fbo_cabinet_client
        original_load = main.load_cabinet_loss_products
        original_history = main.merge_historical_fbo_report
        original_cache = dict(main._LOSS_REPORT_CACHE)
        original_status = dict(main._LOSS_REPORT_STATUS)
        main._LOSS_REPORT_CACHE.clear()
        main._LOSS_REPORT_STATUS.clear()
        main.cabinet_loss_access_enabled_for_shop = lambda owner, shop: True
        main.get_fbo_cabinet_client = lambda: object()
        main.load_cabinet_loss_products = fake_load
        main.merge_historical_fbo_report = fake_history
        try:
            rows, unavailable, status = await diagnostics._load_manager_only_loss_rows(
                vars(main),
                41000,
                telegram_id=123456,
                force_refresh=True,
            )
            cache_after = dict(main._LOSS_REPORT_CACHE)
            stored_status_after = dict(main._LOSS_REPORT_STATUS)
        finally:
            main.cabinet_loss_access_enabled_for_shop = original_access
            main.get_fbo_cabinet_client = original_client
            main.load_cabinet_loss_products = original_load
            main.merge_historical_fbo_report = original_history
            main._LOSS_REPORT_CACHE.clear()
            main._LOSS_REPORT_CACHE.update(original_cache)
            main._LOSS_REPORT_STATUS.clear()
            main._LOSS_REPORT_STATUS.update(original_status)

        self.assertEqual(calls, ["ALL", "ARCHIVED"])
        self.assertEqual(unavailable, [])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["missing"], 3)
        self.assertEqual(rows[0]["missing_source"], "manager_cabinet")
        self.assertTrue(status["manager_only_diagnostic"])
        self.assertEqual(
            status["diagnostic_source_mode"],
            "manager_cabinet_historical",
        )
        self.assertFalse(status["seller_api_attempted"])
        self.assertTrue(status["history_authoritative"])
        self.assertEqual(status["history_scan_skipped_reason"], "")
        self.assertTrue(status["manager_history_evidence_available"])
        self.assertTrue(status["manager_missing_scope_complete"])
        self.assertEqual(status["loss_truth_snapshot"].status, DataStatus.SUCCESS_WITH_DATA)
        self.assertEqual(status["loss_truth_snapshot"].total("quantity"), 3)
        self.assertEqual(cache_after, {})
        self.assertEqual(stored_status_after, {})

    async def test_manager_only_scan_requires_verified_manager_mode(self) -> None:
        client_opened = False

        def unexpected_client():
            nonlocal client_opened
            client_opened = True
            return object()

        original_access = main.cabinet_loss_access_enabled_for_shop
        original_client = main.get_fbo_cabinet_client
        main.cabinet_loss_access_enabled_for_shop = lambda owner, shop: False
        main.get_fbo_cabinet_client = unexpected_client
        try:
            with self.assertRaisesRegex(
                RuntimeError,
                "manager_connection_required_for_shop",
            ):
                await diagnostics._load_manager_only_loss_rows(
                    vars(main),
                    41000,
                    telegram_id=123456,
                )
        finally:
            main.cabinet_loss_access_enabled_for_shop = original_access
            main.get_fbo_cabinet_client = original_client

        self.assertFalse(client_opened)

    async def test_manager_history_produces_losses_without_quantity_missing(self) -> None:
        seen_products: list[dict[str, object]] = []

        async def fake_load(
            cabinet,
            shop_id,
            *,
            max_pages,
            page_size,
            product_filter,
        ):
            del cabinet, shop_id, max_pages, page_size, product_filter
            return [
                {
                    "productId": 571,
                    "title": "Historical QA product",
                    "skuList": [
                        {
                            "skuId": 572,
                            "barcode": "4780000000572",
                            "quantitySold": 4,
                            "quantityActive": 1,
                            "quantityOnPhotoStudio": 0,
                            "quantityArchived": 0,
                            "quantityReturned": 0,
                            "quantityDefected": 0,
                        }
                    ],
                }
            ]

        async def fake_history(
            client,
            shop_id,
            products,
            scan_status,
            merged,
            row_key,
            **kwargs,
        ):
            del client, shop_id, kwargs
            seen_products.extend(products)
            row = {
                "product_id": 571,
                "product_title": "Historical QA product",
                "sku_id": 572,
                "barcode": "4780000000572",
                "missing": 5,
                "defected": 0,
                "missing_source": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "FBO_FLOW"],
                "confirmed_loss": True,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "evidence_level": "fbo_movement_conservation",
            }
            merged[row_key(row)] = row
            scan_status.update(
                history_attempted=True,
                history_sources_loaded=True,
                history_model_supported=True,
                history_available=True,
                history_authoritative=True,
                history_zero_authoritative=False,
                history_candidate_rows=1,
                history_candidate_units=5,
                history_formula_version=18,
                history_mapping_strategy="qa_manager_full_history",
                history_error="",
                missing_data_available=True,
                missing_source="historical_fbo_reconciliation",
            )
            return []

        runtime = dict(vars(main))
        runtime.update(
            cabinet_loss_access_enabled_for_shop=lambda owner, shop: True,
            get_fbo_cabinet_client=lambda: object(),
            load_cabinet_loss_products=fake_load,
            merge_historical_fbo_report=fake_history,
        )
        rows, unavailable, status = await diagnostics._load_manager_only_loss_rows(
            runtime,
            41000,
            telegram_id=123456,
        )

        self.assertEqual(len(seen_products), 2)
        self.assertEqual(unavailable, [])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["missing"], 5)
        self.assertEqual(
            rows[0]["missing_source"],
            "historical_fbo_reconciliation",
        )
        self.assertFalse(status["manager_missing_scope_complete"])
        self.assertTrue(status["manager_history_evidence_available"])
        self.assertEqual(
            status["loss_truth_snapshot"].status,
            DataStatus.SUCCESS_WITH_DATA,
        )

    async def test_manager_only_missing_field_never_becomes_zero(self) -> None:
        async def fake_load(
            cabinet,
            shop_id,
            *,
            max_pages,
            page_size,
            product_filter,
        ):
            return [
                {
                    "productId": 571,
                    "title": "QA product without missing counter",
                    "skuList": [{"skuId": 572, "quantityDefected": 0}],
                }
            ]

        async def failed_history(
            client,
            shop_id,
            products,
            scan_status,
            merged,
            row_key,
            **kwargs,
        ):
            del client, shop_id, products, merged, row_key
            scan_status.update(
                history_attempted=True,
                history_sources_loaded=False,
                history_model_supported=True,
                history_available=False,
                history_authoritative=False,
                history_zero_authoritative=False,
                history_formula_version=18,
                history_mapping_strategy="qa_manager_full_history",
                history_error="qa_history_unavailable",
            )
            return list(kwargs.get("unavailable_filters") or [])

        original_access = main.cabinet_loss_access_enabled_for_shop
        original_client = main.get_fbo_cabinet_client
        original_load = main.load_cabinet_loss_products
        original_history = main.merge_historical_fbo_report
        main.cabinet_loss_access_enabled_for_shop = lambda owner, shop: True
        main.get_fbo_cabinet_client = lambda: object()
        main.load_cabinet_loss_products = fake_load
        main.merge_historical_fbo_report = failed_history
        try:
            rows, unavailable, status = await diagnostics._load_manager_only_loss_rows(
                vars(main),
                41000,
                telegram_id=123456,
            )
        finally:
            main.cabinet_loss_access_enabled_for_shop = original_access
            main.get_fbo_cabinet_client = original_client
            main.load_cabinet_loss_products = original_load
            main.merge_historical_fbo_report = original_history

        self.assertEqual(rows, [])
        self.assertIn("MANAGER_HISTORY_INCOMPLETE", unavailable)
        self.assertIn("CABINET_QUANTITY_MISSING_INCOMPLETE", unavailable)
        self.assertFalse(status["missing_data_available"])
        self.assertFalse(status["manager_missing_scope_complete"])
        self.assertEqual(status["loss_truth_snapshot"].status, DataStatus.INCOMPLETE)


if __name__ == "__main__":
    unittest.main()
