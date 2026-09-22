from __future__ import annotations

import inspect
import os
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
STUBS = ROOT / "qa" / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

_temporary = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN",
    "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
)
os.environ.setdefault("ENCRYPTION_KEY", "qa-stock-availability")
os.environ.setdefault(
    "DB_PATH",
    str(Path(_temporary.name) / "stock-availability.db"),
)
os.environ.setdefault("NEW_ORDER_NOTIFICATIONS", "0")
os.environ.setdefault("SALE_NOTIFICATIONS", "0")

import formatters  # noqa: E402
import main  # noqa: E402
import seller_pdf_report  # noqa: E402
import seller_reports  # noqa: E402
from app.pdf_support import resolve_pdf_font_paths  # noqa: E402
from app.stock_availability import (  # noqa: E402
    annotate_stock_availability,
    stock_availability_label,
    stock_physical_quantity,
    stock_sellable_quantity,
)


def _catalog_product(
    *,
    product_id: int,
    sku_id: int,
    quantity: int,
    status: str,
    moderation: str = "MODERATED",
    sku_blocked: bool | None = False,
    has_any_sku_blocked: bool = False,
) -> dict:
    sku = {
        "skuId": sku_id,
        "skuTitle": f"SKU {sku_id}",
        "quantityActive": quantity,
        "quantityFbs": 0,
        "price": 100_000,
    }
    if sku_blocked is not None:
        sku["blocked"] = sku_blocked
    if sku_blocked:
        sku["blockingReason"] = "Карточка заблокирована Uzum"
    return {
        "productId": product_id,
        "productTitle": f"Товар {product_id}",
        "status": {"value": status, "title": status},
        "moderationStatus": {
            "value": moderation,
            "title": moderation,
            "hasAnySkuBlocked": has_any_sku_blocked,
        },
        "skuList": [sku],
    }


def _normalized(*products: dict) -> list[dict]:
    return main._normalize_current_stock_rows(
        formatters.flatten_sku_rows(list(products), lang="ru")
    )


class StockAvailabilityTests(unittest.TestCase):
    def test_blocked_physical_stock_is_not_sellable(self) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=1,
                sku_id=101,
                quantity=43,
                status="BLOCKED",
                sku_blocked=True,
            )
        )

        self.assertEqual(len(rows), 1)
        row = rows[0]
        self.assertEqual(row["availability_state"], "blocked")
        self.assertEqual(stock_physical_quantity(row), 43)
        self.assertEqual(stock_sellable_quantity(row), 0)
        self.assertEqual(row["unavailable_total"], 43)
        self.assertEqual(
            stock_availability_label(row, "ru"),
            "Заблокирован",
        )

    def test_only_confirmed_active_sku_is_sellable(self) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=2,
                sku_id=102,
                quantity=29,
                status="IN_STOCK",
            )
        )

        self.assertTrue(rows[0]["sale_eligible"])
        self.assertEqual(rows[0]["sellable_total"], 29)
        self.assertEqual(rows[0]["unavailable_total"], 0)

    def test_active_sku_stays_sellable_while_card_edit_is_moderated(self) -> None:
        row = _normalized(
            _catalog_product(
                product_id=3,
                sku_id=103,
                quantity=21,
                status="IN_STOCK",
                moderation="ON_MODERATION",
                sku_blocked=False,
            )
        )[0]

        self.assertEqual(row["availability_state"], "sellable")
        self.assertEqual(row["sellable_total"], 21)
        self.assertEqual(row["unavailable_total"], 0)
        self.assertEqual(
            stock_availability_label(row, "ru"),
            "Доступен к продаже",
        )

    def test_unpublished_moderation_and_unknown_status_are_conservative(
        self,
    ) -> None:
        moderation = _normalized(
            _catalog_product(
                product_id=30,
                sku_id=130,
                quantity=8,
                status="NOT_READY_TO_SEND",
                moderation="ON_MODERATION",
            )
        )[0]
        unknown = {
            "sku_id": 104,
            "product_title": "Без подтверждённого статуса",
            "fbo": 7,
            "fbs": 0,
            "total": 7,
        }
        annotate_stock_availability(unknown)

        self.assertEqual(moderation["availability_state"], "moderation")
        self.assertEqual(moderation["sellable_total"], 0)
        self.assertEqual(unknown["availability_state"], "unknown")
        self.assertEqual(unknown["sellable_total"], 0)

    def test_complaint_without_blocking_flags_does_not_hide_sellable_stock(
        self,
    ) -> None:
        row = _normalized(
            _catalog_product(
                product_id=31,
                sku_id=131,
                quantity=9,
                status="IN_STOCK",
                moderation="HAS_COMPLAINTS",
                sku_blocked=False,
                has_any_sku_blocked=False,
            )
        )[0]

        self.assertEqual(row["availability_state"], "sellable")
        self.assertEqual(row["sellable_total"], 9)

    def test_product_level_partial_block_does_not_hide_sku_flag(self) -> None:
        sellable = _normalized(
            _catalog_product(
                product_id=4,
                sku_id=105,
                quantity=5,
                status="IN_STOCK",
                sku_blocked=False,
                has_any_sku_blocked=True,
            )
        )[0]
        ambiguous = _normalized(
            _catalog_product(
                product_id=4,
                sku_id=106,
                quantity=6,
                status="IN_STOCK",
                sku_blocked=None,
                has_any_sku_blocked=True,
            )
        )[0]

        self.assertEqual(sellable["availability_state"], "sellable")
        self.assertEqual(ambiguous["availability_state"], "unknown")

    def test_duplicate_restrictive_status_wins_without_double_counting(self) -> None:
        rows = main._normalize_current_stock_rows(
            [
                {
                    "product_id": 5,
                    "sku_id": 107,
                    "product_title": "Товар 5",
                    "fbo": 12,
                    "fbs": 0,
                    "total": 12,
                    "raw": {"quantityActive": 12, "quantityFbs": 0},
                    "product_status": "IN_STOCK",
                    "sku_blocked": False,
                },
                {
                    "product_id": 5,
                    "sku_id": 107,
                    "product_title": "Товар 5",
                    "fbo": 12,
                    "fbs": 0,
                    "total": 12,
                    "raw": {"quantityActive": 12, "quantityFbs": 0},
                    "product_status": "BLOCKED",
                    "sku_blocked": True,
                },
            ]
        )

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["physical_total"], 12)
        self.assertEqual(rows[0]["sellable_total"], 0)
        self.assertEqual(rows[0]["availability_state"], "blocked")

    def test_dashboard_value_and_low_stock_ignore_blocked_units(self) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=6,
                sku_id=108,
                quantity=43,
                status="BLOCKED",
                sku_blocked=True,
            ),
            _catalog_product(
                product_id=7,
                sku_id=109,
                quantity=5,
                status="IN_STOCK",
            ),
        )
        stats = main._build_stock_stats(rows)

        self.assertEqual(stats["physical_units"], 48)
        self.assertEqual(stats["total_units"], 5)
        self.assertEqual(stats["unavailable_units"], 43)
        self.assertEqual(stats["blocked_count"], 1)
        self.assertEqual(stats["low_count"], 1)
        self.assertEqual(stats["stock_value"], 500_000)
        self.assertTrue(stats["stock_value_complete"])

    def test_dashboard_stock_value_is_unavailable_when_price_is_missing(self) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=70,
                sku_id=170,
                quantity=5,
                status="IN_STOCK",
            )
        )
        rows[0]["price"] = None
        stats = main._build_stock_stats(rows)
        self.assertFalse(stats["stock_value_complete"])
        self.assertIsNone(stats["stock_value"])

    def test_replenishment_plan_never_orders_blocked_sku(self) -> None:
        blocked, sellable = _normalized(
            _catalog_product(
                product_id=8,
                sku_id=110,
                quantity=1,
                status="BLOCKED",
                sku_blocked=True,
            ),
            _catalog_product(
                product_id=9,
                sku_id=111,
                quantity=1,
                status="IN_STOCK",
            ),
        )
        now = datetime.now(main.UZT)
        sales = [
            {
                "skuId": 110,
                "quantity": 10,
                "status": "COMPLETED",
                "date": now.isoformat(),
            },
            {
                "skuId": 111,
                "quantity": 10,
                "status": "COMPLETED",
                "date": now.isoformat(),
            },
        ]
        settings = {
            "low_stock_threshold": 5,
            "lead_time_days": 3,
            "safety_days": 2,
            "target_cover_days": 30,
        }

        plan = main.build_replenishment_plan(
            [blocked, sellable],
            sales,
            settings,
            now=now,
        )

        self.assertEqual(
            [int(item["row"]["sku_id"]) for item in plan],
            [111],
        )

    def test_product_pdf_aggregation_keeps_physical_and_sellable_separate(
        self,
    ) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=10,
                sku_id=112,
                quantity=43,
                status="BLOCKED",
                sku_blocked=True,
            ),
            _catalog_product(
                product_id=10,
                sku_id=113,
                quantity=29,
                status="BLOCKED",
                sku_blocked=True,
            ),
        )

        products = seller_reports.prepare_stock_product_rows(rows)

        self.assertEqual(len(products), 1)
        self.assertEqual(products[0]["total"], 72)
        self.assertEqual(products[0]["sellable_total"], 0)
        self.assertEqual(products[0]["unavailable_total"], 72)
        self.assertEqual(products[0]["availability_state"], "blocked")

    def test_product_with_mixed_variants_is_labeled_partially_available(
        self,
    ) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=32,
                sku_id=132,
                quantity=4,
                status="IN_STOCK",
                sku_blocked=False,
                has_any_sku_blocked=True,
            ),
            _catalog_product(
                product_id=32,
                sku_id=133,
                quantity=6,
                status="SKU_BLOCKED",
                sku_blocked=True,
                has_any_sku_blocked=True,
            ),
        )

        products = seller_reports.prepare_stock_product_rows(rows)

        self.assertEqual(products[0]["total"], 10)
        self.assertEqual(products[0]["sellable_total"], 4)
        self.assertEqual(products[0]["unavailable_total"], 6)
        self.assertEqual(products[0]["availability_state"], "mixed")

    def test_stock_export_columns_do_not_call_blocked_units_available(
        self,
    ) -> None:
        rows = _normalized(
            _catalog_product(
                product_id=11,
                sku_id=114,
                quantity=43,
                status="BLOCKED",
                sku_blocked=True,
            )
        )
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "stock.xlsx"
            main._write_stock_export_workbook(rows, output, lang="ru")
            workbook = load_workbook(output, data_only=False)
            sheet = workbook["Остатки"]
            headers = [cell.value for cell in sheet[1]]
            values = {
                header: sheet.cell(2, index + 1).value
                for index, header in enumerate(headers)
            }
            workbook.close()

        self.assertEqual(values["Итого физически на складе"], 43)
        self.assertEqual(values["Доступно к продаже"], 0)
        self.assertEqual(values["Недоступно к продаже"], 43)
        self.assertEqual(values["Статус доступности"], "Заблокирован")

    def test_failed_order_status_is_not_rendered_as_zero(self) -> None:
        text = main._format_orders_counts(
            "Сегодня",
            {
                "CREATED": None,
                "PACKING": 0,
                "COMPLETED": 3,
            },
            lang="ru",
        )

        self.assertIn("Завершён: <b>3</b>", text)
        self.assertIn("Не удалось проверить: Создан", text)
        self.assertNotIn("Создан: <b>0</b>", text)

    def test_dashboard_does_not_invent_unrequested_return_count(self) -> None:
        stats = {"active_rows": 2, "returns": 3, "revenue": 100, "revenue_complete": True}
        text = main.dashboard_text(
            shop_id=934501, sales_7=stats, sales_30=stats, counts={},
            stock=main._build_stock_stats([]), threshold=5, lang="ru",
        )
        self.assertIn("Возвращено за 7 дней: <b>3 шт.</b>", text)
        self.assertIn("Возвраты: <b>см. данные Finance выше</b>", text)
        self.assertIn("— (не удалось проверить)", text)
        self.assertNotIn("Возвраты: <b>0", text)

    def test_stock_change_detects_blocking_without_physical_movement(
        self,
    ) -> None:
        before = {
            "physical_total": 43,
            "sellable_total": 43,
            "total": 43,
            "fbo": 43,
            "fbs": 0,
            "availability_state": "sellable",
        }
        after = {
            "physical_total": 43,
            "sellable_total": 0,
            "total": 0,
            "fbo": 43,
            "fbs": 0,
            "availability_state": "blocked",
        }

        self.assertTrue(main._stock_change_requires_notice(before, after))
        text = main._format_stock_change_line(
            "sku:101",
            {"title": "Бандаж", **before},
            {"title": "Бандаж", **after},
            lang="ru",
        )
        self.assertIn("Доступно: <b>43</b> → <b>0</b>", text)
        self.assertIn("Заблокирован", text)

    def test_control_center_marks_unchecked_loss_section(self) -> None:
        original_language = main.get_user_language
        try:
            main.get_user_language = lambda _telegram_id: "ru"
            text = main._business_center_text(
                1,
                8067,
                {
                    "actions": [],
                    "loss_data_available": False,
                    "generated_at": datetime(2026, 7, 29, 12, 0),
                },
            )
        finally:
            main.get_user_language = original_language

        self.assertIn("В проверенных разделах", text)
        self.assertIn("не подменено нулевым результатом", text)

    def test_management_pdf_distinguishes_empty_from_unavailable(self) -> None:
        regular, bold = resolve_pdf_font_paths()
        with tempfile.TemporaryDirectory() as tmp:
            output = Path(tmp) / "quality.pdf"
            seller_pdf_report.build_seller_pdf_report(
                {
                    "shop_id": 8067,
                    "generated_at": datetime(2026, 7, 29, 12, 0),
                    "period_label": "01.07.2026 - 29.07.2026",
                    "stats": {},
                    "business_profit": {"complete": False},
                    "profit": {},
                    "products": [],
                    "stock": [],
                    "stock_data_available": False,
                    "actions": [],
                    "problems": [],
                    "cumulative_defects": [],
                    "loss_data_available": False,
                    "data_notes": [
                        "sales_velocity_unavailable",
                        "stock_unavailable",
                        "loss_data_unavailable",
                    ],
                },
                output,
                lang="ru",
                regular_font_path=regular,
                bold_font_path=bold,
            )
            text = "\n".join(
                page.extract_text() or ""
                for page in PdfReader(output).pages
            )

        self.assertIn("Не удалось загрузить остатки", text)
        self.assertIn("Не удалось проверить накопительный брак", text)
        self.assertIn("прогноз остатка не рассчитан", text)


if __name__ == "__main__":
    unittest.main(verbosity=2)
