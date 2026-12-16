from __future__ import annotations

import ast
import os
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path

from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

import formatters
import seller_pdf_report
import seller_reports
from app import pdf_support
from app.premium_workbook import build_premium_workbook


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "qa" / "stubs"))
from uzum_client import UzumClient

MAIN_SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")
REVIEW_AUTO_REPLY_SOURCE = (
    ROOT / "review_auto_reply.py"
).read_text(encoding="utf-8")
FBO_ACCEPTANCE_SOURCE = (
    ROOT / "app" / "fbo_acceptance.py"
).read_text(encoding="utf-8")


def _main_function(name: str) -> ast.FunctionDef | ast.AsyncFunctionDef:
    tree = ast.parse(MAIN_SOURCE)
    matches = [
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        and node.name == name
    ]
    if not matches:
        raise AssertionError(f"function not found: {name}")
    return matches[-1]


def _fbo_acceptance_function(name: str) -> ast.FunctionDef | ast.AsyncFunctionDef:
    tree = ast.parse(FBO_ACCEPTANCE_SOURCE)
    matches = [
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        and node.name == name
    ]
    if not matches:
        raise AssertionError(f"FBO acceptance function not found: {name}")
    return matches[-1]


def _build_full_workbook(output: Path) -> Path:
    product_title = (
        "Универсальный шампунь для всех типов волос, Rosee, Eco aloe, "
        "Eco Argan, Black garlic, 760 мл"
    )
    payload = {
        "shop_id": 12345,
        "generated_at": datetime(2026, 7, 24, 12, 0),
        "periods": [
            {
                "key": "30d",
                "orders": 4,
                "units": 4,
                "revenue": 525946,
                "payout_total": 430000,
                "payout_complete": True,
            }
        ],
        "business_profit": {
            "cost_total": 240000,
            "tax_expense": 21038,
            "tax_percent": 4,
            "uzum_expense_total": 9000,
            "uzum_expenses_available": True,
            "external_expense_total": 20000,
            "net_profit": 139962,
            "complete": True,
            "result_available": True,
        },
        "sales": [
            {
                "date": datetime(2026, 7, 24, 10, 30),
                "kind": "sale",
                "order_id": "ORD-1",
                "title": product_title,
                "sku": "ЗЕЛЁНЫЙ",
                "qty": 3,
                "revenue": 380319,
                "commission": 40000,
                "logistics": 20000,
                "payout": 320319,
            }
        ],
        "products": [
            {
                "title": product_title,
                "sku": "ЗЕЛЁНЫЙ",
                "qty": 3,
                "revenue": 380319,
                "payout": 320319,
                "cost_total": 180000,
                "tax_expense": 15213,
                "net_profit": 125106,
            }
        ],
        "stock": [
            {
                "title": product_title,
                "sku": "ЗЕЛЁНЫЙ",
                "fbo": 2,
                "fbs": 1,
                "physical_total": 3,
                "total": 3,
                "sellable_total": 3,
                "unavailable_total": 0,
                "sold_7": 2,
                "days_left": 10,
                "availability_ru": "Доступен к продаже",
                "availability_uz": "Sotuvga mavjud",
                "action_ru": "Контроль не требуется",
                "action_uz": "Nazorat talab qilinmaydi",
            },
            {
                "title": "Бандаж для беременных 5 в 1",
                "sku": "XXL",
                "fbo": 43,
                "fbs": 0,
                "physical_total": 43,
                "total": 0,
                "sellable_total": 0,
                "unavailable_total": 43,
                "sold_7": 0,
                "days_left": None,
                "availability_ru": "Заблокирован",
                "availability_uz": "Bloklangan",
                "action_ru": "Проверить причину блокировки в Uzum",
                "action_uz": "Uzum’da blok sababini tekshirish",
            },
        ],
        "actions": [
            {
                "priority": "warning",
                "category_ru": "Отмены и возвраты",
                "title": "Все товары",
                "problem_ru": "За 30 дней отменена 1 позиция.",
                "recommendation_ru": "Открыть отчёт и проверить причину.",
                "source": "Finance API",
            }
        ],
    }
    return build_premium_workbook(payload, output, lang="ru")


class ReleaseTests(unittest.TestCase):
    def test_product_title_is_canonical(self) -> None:
        rows = formatters.flatten_sku_rows(
            [
                {
                    "productId": 10,
                    "productTitle": "Название товара из Uzum",
                    "skuList": [
                        {
                            "skuId": 11,
                            "skuTitle": "КРАСНЫЙ",
                            "productTitle": "Название товара из Uzum",
                        }
                    ],
                }
            ]
        )
        self.assertEqual(rows[0]["product_title"], "Название товара из Uzum")
        self.assertEqual(rows[0]["sku_title"], "КРАСНЫЙ")

    def test_fbs_order_ui_is_explicit_localized_and_non_technical(self) -> None:
        order = {
            "orderId": 12345,
            "status": "CREATED",
            "createdAt": "2026-07-30 12:00",
            "totalPrice": 250000,
        }
        ru_line = formatters.format_order_line(order, lang="ru")
        uz_line = formatters.format_order_line(order, lang="uz")
        self.assertIn("Ожидает сборки", ru_line)
        self.assertIn("Yig‘ish kutilmoqda", uz_line)
        self.assertNotIn("CREATED", ru_line)
        self.assertNotIn("CREATED", uz_line)

        source = ast.get_source_segment(MAIN_SOURCE, _main_function("orders"))
        self.assertIn("Новых FBS-заказов для сборки нет", source)
        self.assertIn("Yig‘ish uchun yangi FBS buyurtmalar yo‘q", source)
        self.assertNotIn("Заказы со статусом", source)
        self.assertNotIn("Заказы {escape(status)}", source)

    def test_product_titles_follow_selected_language(self) -> None:
        product = {
            "productId": 10,
            "productTitle": "Русское название по умолчанию",
            "productTitleRu": "Русский товар",
            "productTitleUz": "O‘zbekcha mahsulot",
            "skuList": [
                {
                    "skuId": 11,
                    "productTitle": "Русское название по умолчанию",
                    "skuTitleRu": "КРАСНЫЙ",
                    "skuTitleUz": "QIZIL",
                }
            ],
        }
        ru_rows = formatters.flatten_sku_rows([product], lang="ru")
        uz_rows = formatters.flatten_sku_rows([product], lang="uz")
        self.assertEqual(ru_rows[0]["product_title"], "Русский товар")
        self.assertEqual(ru_rows[0]["sku_title"], "КРАСНЫЙ")
        self.assertEqual(uz_rows[0]["product_title"], "O‘zbekcha mahsulot")
        self.assertEqual(uz_rows[0]["sku_title"], "QIZIL")

    def test_nested_sku_title_never_replaces_product_name(self) -> None:
        product = {
            "productTitleRu": "Русский товар",
            "productTitleUz": "O‘zbekcha mahsulot",
            "skuList": [
                {
                    "skuId": 11,
                    "translations": {
                        "ru": {"title": "КРАСНЫЙ"},
                        "uz": {"title": "QIZIL"},
                    },
                }
            ],
        }
        self.assertEqual(
            formatters.localized_product_title(product, "uz"),
            "O‘zbekcha mahsulot",
        )
        self.assertEqual(
            formatters.flatten_sku_rows([product], lang="uz")[0]["product_title"],
            "O‘zbekcha mahsulot",
        )

    def test_uzum_requests_include_selected_language(self) -> None:
        ru_client = UzumClient("token", language="ru")
        uz_client = UzumClient("token", language="uz")
        self.assertEqual(ru_client.headers["Accept-Language"], "ru-RU")
        self.assertEqual(uz_client.headers["Accept-Language"], "uz-UZ")
        ru_client.set_language("uz")
        self.assertEqual(ru_client.headers["Accept-Language"], "uz-UZ")

    def test_localized_product_titles_reach_excel_reports(self) -> None:
        product = {
            "productTitleRu": "Русский товар для отчёта",
            "productTitleUz": "Hisobot uchun o‘zbekcha mahsulot",
            "skuList": [{"skuId": 11, "skuTitleRu": "БЕЛЫЙ", "skuTitleUz": "OQ"}],
        }
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for lang, expected, sheet_name in (
                ("ru", "Русский товар для отчёта", "Товары"),
                ("uz", "Hisobot uchun o‘zbekcha mahsulot", "Tovarlar"),
            ):
                row = formatters.flatten_sku_rows([product], lang=lang)[0]
                report = seller_reports.build_daily_finance_workbook(
                    {
                        "date": date(2026, 7, 25),
                        "shop_id": 123,
                        "accepted": {},
                        "issued": {},
                        "business": {},
                        "products": [
                            {
                                "title": row["product_title"],
                                "sku": row["sku_title"],
                                "qty": 1,
                                "revenue": 100000,
                                "payout": 80000,
                                "cost_total": 40000,
                                "tax_expense": 4000,
                                "net_profit": 36000,
                            }
                        ],
                        "complete": True,
                    },
                    root / f"daily_{lang}.xlsx",
                    lang=lang,
                )
                workbook = load_workbook(report, data_only=False)
                self.assertEqual(workbook[sheet_name]["A2"].value, expected)
                workbook.close()
                pdf = seller_reports.build_daily_finance_pdf(
                    {
                        "date": date(2026, 7, 25),
                        "shop_id": 123,
                        "accepted": {},
                        "issued": {},
                        "business": {},
                        "products": [
                            {
                                "title": row["product_title"],
                                "sku": row["sku_title"],
                                "qty": 1,
                                "revenue": 100000,
                                "payout": 80000,
                                "cost_total": 40000,
                                "tax_expense": 4000,
                                "net_profit": 36000,
                            }
                        ],
                        "complete": True,
                    },
                    root / f"daily_{lang}.pdf",
                    lang=lang,
                )
                pdf_text = "\n".join(
                    page.extract_text() or ""
                    for page in PdfReader(str(pdf)).pages
                )
                self.assertIn(expected, pdf_text)

    def test_compensation_uses_exact_price_and_commission(self) -> None:
        rows, summary = seller_reports.prepare_compensation_rows(
            [
                {
                    "product_id": 1,
                    "product_title": "Товар",
                    "sku_id": 2,
                    "barcode": "1000000000001",
                    "price": 100000,
                    "commission": 12,
                    "missing": 2,
                },
                {
                    "product_id": 3,
                    "product_title": "Без комиссии",
                    "sku_id": 4,
                    "barcode": "1000000000002",
                    "price": 100000,
                    "commission": None,
                    "missing": 1,
                },
            ],
            kind="loss",
        )
        self.assertEqual(summary["quantity"], 3)
        self.assertEqual(summary["missing_compensation"], 1)
        self.assertEqual(rows[0]["compensation"], 88000)
        self.assertIsNone(rows[1]["compensation"])

    def test_shop_41000_marketplus_compensation_control(self) -> None:
        controls = [
            ("1000075834585", 180850, 22, 1, 141063),
            ("1000075751813", 181875, 22.4, 1, 141135),
            ("1000075266744", 128000, 13.6, 1, 110592),
            ("1000050660413", 164244, 12.5, 2, 287427),
            ("1000060686977", 168880, 15, 1, 143548),
        ]
        rows, summary = seller_reports.prepare_compensation_rows(
            [
                {
                    "product_id": index,
                    "product_title": f"Контроль {index}",
                    "sku_id": index,
                    "barcode": barcode,
                    "price": price,
                    "commission": commission,
                    "missing": quantity,
                }
                for index, (barcode, price, commission, quantity, _total)
                in enumerate(controls, start=1)
            ],
            kind="loss",
        )
        by_barcode = {row["barcode"]: row for row in rows}
        self.assertEqual(len(rows), 5)
        self.assertEqual(summary["quantity"], 6)
        self.assertEqual(summary["known_total"], 823765)
        for barcode, _price, _commission, quantity, total in controls:
            self.assertEqual(by_barcode[barcode]["quantity"], quantity)
            self.assertEqual(by_barcode[barcode]["total"], total)
        self.assertEqual(by_barcode["1000050660413"]["compensation"], 143713)
        self.assertEqual(by_barcode["1000050660413"]["total"], 287427)

    def test_plain_register_and_daily_workbooks(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            register = seller_reports.build_compensation_workbook(
                [
                    {
                        "product_id": "1",
                        "title": "Длинное название товара",
                        "sku_id": "2",
                        "barcode": "1000000000001",
                        "compensation": 90000,
                        "quantity": 2,
                        "total": 180000,
                    }
                ],
                root / "loss.xlsx",
                kind="loss",
                lang="ru",
            )
            wb = load_workbook(register, data_only=False)
            self.assertEqual(wb.sheetnames, ["Потерянные товары"])
            self.assertEqual(wb.active["A1"].value, "Название товара")
            self.assertEqual(
                wb.active.cell(
                    wb.active.max_row,
                    wb.active.max_column,
                ).value,
                180000,
            )
            self.assertFalse(wb.active._charts)
            wb.close()

            daily = seller_reports.build_daily_finance_workbook(
                {
                    "date": date(2026, 7, 24),
                    "shop_id": 123,
                    "accepted": {"orders": 1, "units": 1},
                    "issued": {"orders": 1},
                    "business": {
                        "calculation_revenue": 100000,
                        "calculation_payout": 80000,
                        "cost_total": 40000,
                        "tax_expense": 4000,
                        "uzum_expense_deductions": 1000,
                        "uzum_expense_refunds": 0,
                        "external_expense_total": 2000,
                    },
                    "products": [
                        {
                            "title": "Название товара",
                            "sku": "КРАСНЫЙ",
                            "qty": 1,
                            "revenue": 100000,
                            "payout": 80000,
                            "cost_total": 40000,
                            "tax_expense": 4000,
                            "net_profit": 36000,
                        }
                    ],
                    "complete": True,
                },
                root / "daily.xlsx",
                lang="ru",
            )
            wb = load_workbook(daily, data_only=False)
            self.assertEqual(wb.sheetnames, ["Сводка", "Товары"])
            self.assertTrue(all(not sheet._charts for sheet in wb.worksheets))
            self.assertEqual(wb["Сводка"]["B14"].value, "=B7-B8-B9-B10-B11")
            wb.close()

    def test_claim_pdf_requires_complete_profile(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            rows = [
                {
                    "title": "Товар",
                    "barcode": "1000000000001",
                    "compensation": 90000,
                    "quantity": 1,
                    "total": 90000,
                }
            ]
            with self.assertRaisesRegex(
                ValueError,
                "seller_details are incomplete",
            ):
                seller_reports.build_claim_pdf(
                    rows,
                    Path(folder) / "claim.pdf",
                    kind="loss",
                    shop_id=123,
                    seller_details={},
                    lang="ru",
                )

    def test_claim_docx_keeps_seller_fields_blank_and_editable(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            path = seller_reports.build_claim_docx(
                [
                    {
                        "title": "Тестовый товар",
                        "sku": "СИНИЙ / L",
                        "sku_id": "77001",
                        "barcode": "1000000000077",
                        "compensation": 103750,
                        "quantity": 2,
                        "total": 207500,
                        "manual_claim_source": "possible_loss",
                        "evidence_level": "calculated_fbo_movement_gap",
                    }
                ],
                Path(folder) / "claim.docx",
                kind="loss",
                shop_id=41000,
                seller_details={
                    "full_name": "Тестовый Продавец",
                    "company": "ООО Тест",
                    "tax_id": "123456789",
                    "bank_account": "20208000000000000001",
                    "mfo": "00001",
                },
                lang="ru",
            )
            self.assertEqual(pdf_support.validate_docx_file(path), path)
            document = Document(path)
            visible_text = "\n".join(
                [paragraph.text for paragraph in document.paragraphs]
                + [
                    cell.text
                    for table in document.tables
                    for row in table.rows
                    for cell in row.cells
                ]
            )
            self.assertIn("ЗАЯВЛЕНИЕ НА СВЕРКУ", visible_text)
            self.assertNotIn("выплатить компенсацию", visible_text)
            self.assertIn("Возможные потери FBO", visible_text)
            self.assertIn("ПОЛУЧАТЕЛЬ", visible_text)
            self.assertIn("ИП ООО «Uzum Market»", visible_text)
            self.assertIn("ИНН 309376127", visible_text)
            self.assertIn("ОТПРАВИТЕЛЬ", visible_text)
            self.assertIn("Ф.И.О.", visible_text)
            self.assertIn("Расчётный счёт", visible_text)
            self.assertNotIn("Тестовый Продавец", visible_text)
            self.assertNotIn("ООО Тест", visible_text)
            self.assertNotIn("20208000000000000001", visible_text)
            self.assertNotIn("41000", visible_text)
            self.assertIn("Тестовый товар", visible_text)
            self.assertIn("СИНИЙ / L", visible_text)
            self.assertIn("1000000000077", visible_text)
            self.assertIn("Возможные потери", visible_text)
            self.assertNotIn("не подтвержден", visible_text.casefold())
            self.assertNotIn("SELLER PRO", visible_text)
            self.assertNotIn("Seller.pro.uz", visible_text)
            self.assertNotIn("Uzum API", visible_text)
            self.assertNotIn("сформировано", visible_text.casefold())
            self.assertEqual(document.core_properties.author, "")
            self.assertEqual(document.sections[0].footer.paragraphs[0].text, "")

    def test_full_workbook_is_plain_and_formula_driven(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            path = _build_full_workbook(Path(folder) / "full.xlsx")
            wb = load_workbook(path, data_only=False)
            self.assertEqual(
                wb.sheetnames,
                ["Сводка", "Продажи", "Товары", "Склад", "Проблемы"],
            )
            self.assertTrue(all(not sheet._charts for sheet in wb.worksheets))
            self.assertEqual(wb["Сводка"]["B12"].value, "=B7-B8-B9-B10-B11")
            self.assertEqual(wb["Продажи"]["D4"].value[:13], "Универсальный")
            self.assertEqual(wb["Склад"]["E5"].value, 43)
            self.assertEqual(wb["Склад"]["F5"].value, 0)
            self.assertEqual(wb["Склад"]["G5"].value, 43)
            self.assertEqual(wb["Склад"]["J5"].value, "Заблокирован")
            wb.close()

    def test_empty_reports_do_not_create_circular_totals(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            daily = seller_reports.build_daily_finance_workbook(
                {
                    "date": date(2026, 7, 24),
                    "shop_id": 123,
                    "accepted": {},
                    "issued": {},
                    "business": {},
                    "products": [],
                    "complete": False,
                },
                Path(folder) / "empty_daily.xlsx",
                lang="ru",
            )
            wb = load_workbook(daily, data_only=False)
            self.assertEqual(
                wb["Товары"]["A2"].value,
                "Данные временно недоступны",
            )
            self.assertIsNone(wb["Товары"]["B3"].value)
            wb.close()

    def test_sales_profit_and_important_are_not_mixed(self) -> None:
        period_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_send_premium_period_report"),
        )
        format_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_format_premium_period_report"),
        )
        center_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_business_center_text"),
        )
        self.assertNotIn("sync_uzum_sku_financials", period_source)
        self.assertNotIn("load_uzum_expense_summary", period_source)
        self.assertIn("Это отчёт о продажах", format_source)
        self.assertNotIn("_format_profit_bridge_lines", format_source)
        self.assertNotIn("Потенциально под риском", center_source)
        self.assertNotIn("total_effect", center_source)

    def test_claim_profile_is_single_encrypted_payload(self) -> None:
        self.assertIn("CREATE TABLE IF NOT EXISTS claim_profiles", MAIN_SOURCE)
        self.assertIn("data_encrypted TEXT NOT NULL", MAIN_SOURCE)
        self.assertIn("profile_cipher.encrypt(", MAIN_SOURCE)
        self.assertIn("json.dumps(normalized", MAIN_SOURCE)
        self.assertNotIn("bank_account TEXT", MAIN_SOURCE)
        self.assertIn("🧪 Брак", MAIN_SOURCE)
        self.assertIn("🧾 Данные для претензий", MAIN_SOURCE)

    def test_demo_is_clear_and_starts_after_connection(self) -> None:
        ensure_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("ensure_subscription"),
        )
        connect_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connect_token"),
        )
        self.assertIn("VALUES (?, NULL, NULL, NULL, 0, ?, ?)", ensure_source)
        self.assertIn("activate_demo_after_connection", connect_source)
        self.assertIn("trial_redemption_tokens", MAIN_SOURCE)
        self.assertIn("trial_redemption_shops", MAIN_SOURCE)
        self.assertIn("💰 Продажи сегодня", MAIN_SOURCE)
        self.assertIn("🌙 Отчёт за вчера", MAIN_SOURCE)
        self.assertIn("🔒 Остальные возможности", MAIN_SOURCE)
        self.assertNotIn('"Trial активен', MAIN_SOURCE)

    def test_access_pause_is_persistent_and_cross_watcher(self) -> None:
        pause_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_watcher_access_pause"),
        )
        gate_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_watcher_access_is_paused"),
        )
        self.assertIn("CREATE TABLE IF NOT EXISTS uzum_access_pause", MAIN_SOURCE)
        self.assertIn("UZUM_ACCESS_RECHECK_INTERVAL_SECONDS", MAIN_SOURCE)
        self.assertIn("BEGIN IMMEDIATE", pause_source)
        self.assertIn("scope_type = \"token\"", pause_source)
        self.assertIn("BEGIN IMMEDIATE", gate_source)
        self.assertNotIn("_WATCHER_ACCESS_BACKOFF_UNTIL", MAIN_SOURCE)

    def test_access_denial_stops_loss_filter_fanout(self) -> None:
        source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_load_all_time_loss_rows"),
        )
        self.assertIn("_uzum_access_error_kind(exc)", source)
        self.assertIn("_is_uzum_rate_limit_error(exc)", source)
        self.assertRegex(
            source,
            r"(?s)if _uzum_access_error_kind\(exc\).*?raise",
        )

    def test_fbo_pending_totals_state_is_durable_and_quiet(self) -> None:
        watcher_source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("check_fbo_acceptance_once"),
        )
        self.assertIn("pending_notified_at TEXT", MAIN_SOURCE)
        self.assertIn("next_totals_check_at TEXT", MAIN_SOURCE)
        self.assertIn(
            "FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS",
            MAIN_SOURCE,
        )
        self.assertIn("fbo_acceptance_totals_recheck_due", watcher_source)
        self.assertIn("schedule_fbo_acceptance_totals_recheck", watcher_source)
        self.assertIn("list_due_fbo_acceptance_totals", watcher_source)
        self.assertIn("_fbo_invoice_from_watch_state", watcher_source)
        self.assertIn("list_summary.get(\"outcome\") == \"unknown\"", watcher_source)
        self.assertIn("FBO acceptance totals pending", watcher_source)
        self.assertNotIn("terminal invoice without totals", MAIN_SOURCE)

    def test_fbo_pending_and_followup_messages_are_bilingual(self) -> None:
        source = ast.get_source_segment(
            FBO_ACCEPTANCE_SOURCE,
            _fbo_acceptance_function("build_fbo_acceptance_notification"),
        )
        self.assertIn("Ничего делать не нужно", source)
        self.assertIn("Hech narsa qilish shart emas", source)
        self.assertIn("Это точный итог после обновления данных Uzum", source)
        self.assertIn(
            "Bu Uzum ma’lumotlari yangilangandan keyingi aniq natija",
            source,
        )

    def test_all_background_api_loops_use_access_circuit(self) -> None:
        for function_name in (
            "check_new_orders_once",
            "check_loss_defect_once",
            "check_fbo_acceptance_once",
            "check_logistics_reminders_once",
            "check_low_stock_once",
            "check_out_of_stock_once",
            "check_stock_change_once",
            "check_new_sales_once",
        ):
            source = ast.get_source_segment(
                MAIN_SOURCE,
                _main_function(function_name),
            )
            self.assertIn(
                "_watcher_access_is_paused",
                source,
                function_name,
            )
            self.assertIn(
                "_handle_watcher_api_failure",
                source,
                function_name,
            )

    def test_fbs_order_watcher_respects_api_page_limit(self) -> None:
        source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("check_new_orders_once"),
        )
        self.assertIn("size=FBS_ORDER_WATCH_PAGE_SIZE", source)
        self.assertIn(
            "if len(page_items) < FBS_ORDER_WATCH_PAGE_SIZE",
            source,
        )
        self.assertNotIn("size=100", source)
        self.assertIn("FBS_ORDER_WATCH_PAGE_SIZE = 50", MAIN_SOURCE)

    def test_reviews_use_manager_session_not_seller_api_access_circuit(self) -> None:
        source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("check_new_reviews_once"),
        )
        self.assertIn("get_all_reviews_from_cabinet", source)
        self.assertIn("_cabinet_review_scope_initialized", source)
        self.assertIn("_mark_cabinet_review_notified", source)
        self.assertIn(
            'lang=normalize_lang(str(group.get("lang") or "ru"))',
            source,
        )
        loader = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("get_reviews_from_cabinet"),
        )
        self.assertIn(
            "accept_language=normalize_lang(lang)",
            loader,
        )
        self.assertNotIn("_handle_watcher_api_failure", source)
        self.assertNotIn("get_reviews_from_uzum", source)

    def test_data_heavy_buttons_use_pdf_with_chat_fallback(self) -> None:
        self.assertIn(
            'PREMIUM_RELEASE_VERSION = "2026.10.05-r139-review-rate-limit"',
            MAIN_SOURCE,
        )
        self.assertIn("CALCULATED_FBO_GAP_R50_LOADED", MAIN_SOURCE)
        self.assertIn("LOSS_REPORT_UX_R51_LOADED", MAIN_SOURCE)
        self.assertIn("HISTORICAL_FBO_SOURCES_R53_LOADED", MAIN_SOURCE)
        self.assertIn("LOSS_MANAGER_SCOPE_R49_LOADED", MAIN_SOURCE)
        self.assertIn("DETAIL_PDF_R26_LOADED", MAIN_SOURCE)
        self.assertIn("REPORT_RELIABILITY_R35_LOADED", MAIN_SOURCE)
        self.assertIn("MENU_CATEGORIES_R36_LOADED", MAIN_SOURCE)
        self.assertIn("FBS_ORDER_WATCH_R37_LOADED", MAIN_SOURCE)
        self.assertIn("REVIEW_CONTENT_LOCALE_R38_LOADED", MAIN_SOURCE)
        self.assertIn("STOCK_AVAILABILITY_R39_LOADED", MAIN_SOURCE)
        self.assertIn("ACTIVE_MODERATION_R40_LOADED", MAIN_SOURCE)
        self.assertIn("FBS_ORDER_UI_R41_LOADED", MAIN_SOURCE)
        self.assertIn("FBO_EARLIER_SLOT_R42_LOADED", MAIN_SOURCE)
        self.assertIn("LOSS_MONITOR_R46_LOADED", MAIN_SOURCE)
        for function_name, kind in (
            ("cancellations_report", "cancellations"),
            ("unit_economy", "unit"),
            ("uzum_expenses_report", "expenses"),
            ("profit_report", "profit"),
        ):
            source = ast.get_source_segment(
                MAIN_SOURCE,
                _main_function(function_name),
            )
            self.assertIn("_send_detail_pdf_document", source, function_name)
            self.assertIn(f'kind="{kind}"', source, function_name)
            self.assertIn("if sent:", source, function_name)
            self.assertIn("send_paginated_list", source, function_name)

    def test_fbo_booking_is_guarded_and_durable(self) -> None:
        self.assertIn("CREATE TABLE IF NOT EXISTS fbo_slot_requests", MAIN_SOURCE)
        self.assertIn("CREATE TABLE IF NOT EXISTS fbo_slot_audit", MAIN_SOURCE)
        self.assertIn("access_token_encrypted", MAIN_SOURCE)
        self.assertIn("refresh_token_encrypted", MAIN_SOURCE)
        booking = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_execute_fbo_booking"),
        )
        self.assertIn("FBO_BOOKING_LIVE_ENABLED", booking)
        self.assertIn("await client.get_time_slots", booking)
        self.assertIn("_same_fbo_window", booking)
        window = ast.get_source_segment(MAIN_SOURCE, _main_function("_same_fbo_window"))
        self.assertIn("same_slot_time", window)
        self.assertIn("timeTo", window)
        self.assertIn("verification_required", booking)
        self.assertIn("await client.set_time_slot", booking)
        self.assertLess(
            booking.index("await client.get_time_slots"),
            booking.index("await client.set_time_slot"),
        )

    def test_primary_fbo_booking_does_not_change_existing_reservations(self) -> None:
        process = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_process_fbo_slot_request"),
        )
        self.assertIn("_fbo_cabinet_reservation", process)
        self.assertIn("_finish_fbo_as_existing_booking", process)
        self.assertNotIn("remainingAmountOfUpdates", process)

    def test_earlier_slot_intercept_has_independent_guards(self) -> None:
        self.assertIn("FBO_RESCHEDULE_ENABLED", MAIN_SOURCE)
        self.assertIn("R42-I-ACCEPT-ONE-TIMESLOT-CHANGE", MAIN_SOURCE)
        self.assertIn("FBO_SLOT_URGENT_INTERVAL_SECONDS", MAIN_SOURCE)
        self.assertIn("original_slot_json TEXT", MAIN_SOURCE)
        self.assertIn("write_attempts INTEGER NOT NULL DEFAULT 0", MAIN_SOURCE)
        execute = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_execute_fbo_reschedule"),
        )
        self.assertIn("claim_fbo_slot_write", execute)
        self.assertIn("verification_required", execute)
        self.assertIn("await client.set_time_slot", execute)
        self.assertLess(
            execute.index("await client.get_time_slots"),
            execute.index("await client.set_time_slot"),
        )

    def test_earlier_slot_intercept_is_visible_and_preserves_reserve(self) -> None:
        callback = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("fbo_slot_callback"),
        )
        self.assertIn('action == "earlier"', callback)
        self.assertIn("Перехватить более ранний таймслот", callback)
        self.assertIn("original_slot=reservation", callback)
        process = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_process_fbo_reschedule_request"),
        )
        self.assertIn("_fbo_original_slot", process)
        self.assertIn("_fbo_slot_is_earlier", process)
        self.assertIn("_stop_fbo_reschedule", process)

    def test_today_slot_and_reviews_are_available_without_commands(self) -> None:
        self.assertIn('"📍 Bugun" if uz else "📍 Сегодня"', MAIN_SOURCE)
        self.assertIn('callback_data="fboslot:date:1"', MAIN_SOURCE)
        self.assertIn('KeyboardButton(text="🗓 Таймслоты")', MAIN_SOURCE)
        self.assertIn('KeyboardButton(text="⭐ Отзывы")', MAIN_SOURCE)
        callback = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("review_callback"),
        )
        self.assertIn('action == "publish"', callback)
        self.assertIn("_send_cabinet_review_reply", callback)
        self.assertIn("verification_required", callback)

    def test_client_main_menu_has_four_business_categories(self) -> None:
        start = MAIN_SOURCE.index("MAIN_MENU_RU_CONNECTED =")
        end = MAIN_SOURCE.index("MAIN_MENU_RU_CONNECTED_ADMIN =", start)
        menu = MAIN_SOURCE[start:end]
        self.assertNotIn("Обзор магазина", menu)
        self.assertNotIn("Важно сейчас", menu)
        self.assertNotIn("Настройки", menu)
        self.assertNotIn("Отзывы", menu)
        self.assertNotIn("Сегодня", menu)
        self.assertNotIn("Товары", menu)
        self.assertEqual(menu.count("KeyboardButton("), 4)
        for label in (
            "💰 Продажи",
            "📦 Склад",
            "📊 Отчёты",
            "☰ Ещё",
        ):
            self.assertIn(label, menu)
        self.assertNotIn("🗓 Таймслоты", menu)

        more_start = MAIN_SOURCE.index("MORE_MENU_RU =")
        more_end = MAIN_SOURCE.index("MORE_MENU_RU_ADMIN =", more_start)
        more_menu = MAIN_SOURCE[more_start:more_end]
        self.assertIn("⭐ Отзывы", more_menu)
        self.assertIn("🚨 Важно сейчас", more_menu)
        self.assertIn("🚚 Поставки", more_menu)
        self.assertIn("🧮 Финансы", more_menu)
        self.assertIn("⚙️ Настройки", more_menu)
        self.assertNotIn("📊 Отчёты", more_menu)
        self.assertNotIn("👑 Админ", more_menu)

        api_more_start = MAIN_SOURCE.index("MORE_MENU_RU_API =")
        api_more_end = MAIN_SOURCE.index("MORE_MENU_RU_API_ADMIN =", api_more_start)
        api_more_menu = MAIN_SOURCE[api_more_start:api_more_end]
        self.assertIn("🔒 Отзывы", api_more_menu)
        self.assertNotIn("⭐ Отзывы", api_more_menu)

        selector = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("more_menu_for_user"),
        )
        self.assertIn("manager_mode", selector)
        self.assertIn("MORE_MENU_RU_API", selector)
        self.assertIn("MORE_MENU_UZ_API", selector)

    def test_clients_choose_api_or_full_manager_connection(self) -> None:
        choice = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connection_choice_text"),
        )
        self.assertIn("Через API", choice)
        self.assertIn("Отзывов и таймслотов не будет", choice)
        self.assertIn("Полное подключение: API + менеджер", choice)
        self.assertIn("Проверка потерянных товаров", choice)
        self.assertIn("нужны оба доступа", choice)
        self.assertIn("вывода денег", choice)
        self.assertIn("Parol, SMS-kod", choice)
        markup = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connection_choice_markup"),
        )
        self.assertIn('callback_data="conn:api"', markup)
        self.assertIn('callback_data="conn:manager"', markup)

    def test_manager_connection_is_shop_scoped_and_auto_approved(self) -> None:
        self.assertIn(
            "CREATE TABLE IF NOT EXISTS shop_connection_modes",
            MAIN_SOURCE,
        )
        self.assertIn(
            "CREATE TABLE IF NOT EXISTS manager_connection_requests",
            MAIN_SOURCE,
        )
        finalize = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("finalize_manager_connection"),
        )
        self.assertIn("_saved_user_token", finalize)
        self.assertIn("personal_api_required", finalize)
        self.assertIn("_cabinet_shop_visible", finalize)
        self.assertIn("_verify_openapi_shop_access", finalize)
        self.assertIn("set_shop_connection_mode", finalize)
        self.assertIn("CONNECTION_MODE_MANAGER", finalize)
        self.assertNotIn("db.save_connection", finalize)
        self.assertNotIn("STAFF_UZUM_TOKEN", finalize)
        connect = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connect_shop_by_staff"),
        )
        self.assertIn("_verify_openapi_shop_access", connect)
        self.assertIn("_cabinet_shop_visible", connect)
        self.assertIn("finalize_manager_connection", connect)
        self.assertIn("verified_by=0", connect)
        self.assertIn('"connection.auto_approved"', connect)
        self.assertIn('"approved"', connect)
        self.assertNotIn("notify_admins_manager_connection_request", connect)
        self.assertNotIn("is_admin(telegram_id)", connect)

        scoped_loss = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_load_all_time_loss_rows"),
        )
        self.assertIn("cabinet_loss_access_enabled_for_shop", scoped_loss)
        self.assertIn("manager_connection_required", scoped_loss)
        self.assertIn("cabinet_access_required", scoped_loss)

    def test_review_auto_replies_use_only_local_rules(self) -> None:
        generator = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_generate_contextual_review_reply"),
        )
        self.assertIn("_review_reply_suggestion", generator)
        self.assertIn('"local_rules"', generator)
        self.assertIn("review_reply_is_safe", generator)
        self.assertNotIn("OPENAI_API_KEY", MAIN_SOURCE)
        self.assertNotIn("api.openai", REVIEW_AUTO_REPLY_SOURCE)
        self.assertNotIn("httpx", REVIEW_AUTO_REPLY_SOURCE)

    def test_full_connection_shop_upsert_matches_production_schema(self) -> None:
        upsert = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_upsert_connected_shop"),
        )
        self.assertIn("UPDATE shops", upsert)
        self.assertIn("raw_json", upsert)
        self.assertIn("updated_at", upsert)
        self.assertIn(
            "telegram_id, shop_id, title, raw_json, updated_at",
            " ".join(upsert.split()),
        )
        self.assertLess(upsert.index("UPDATE shops"), upsert.index("INSERT INTO shops"))

    def test_api_mode_cannot_use_manager_only_features(self) -> None:
        slot = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_process_fbo_slot_request"),
        )
        reviews = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("check_new_reviews_once"),
        )
        self.assertIn("manager_features_enabled_for_shop", slot)
        self.assertIn("manager_connection_required", slot)
        self.assertIn("manager_features_enabled_for_shop", reviews)
        menu = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("main_menu_for_user"),
        )
        self.assertIn("default_connection_mode", menu)
        self.assertIn("MAIN_MENU_RU_CONNECTED_API", menu)

    def test_full_connection_never_uses_a_manager_openapi_key(self) -> None:
        self.assertNotIn("MANAGER_UZUM_API_TOKEN", MAIN_SOURCE)
        self.assertNotIn("STAFF_UZUM_TOKEN", MAIN_SOURCE)
        self.assertNotIn("get_staff_uzum_client", MAIN_SOURCE)
        callback = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connection_method_callback"),
        )
        self.assertIn('connection_target="full"', callback)
        connect_token = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("connect_token"),
        )
        self.assertIn("continue_full_connection", connect_token)
        self.assertIn("manager_connection_text", connect_token)
        for function_name in (
            "shops",
            "check_connection",
            "_user_shop_list",
            "ping_uzum",
        ):
            source = ast.get_source_segment(
                MAIN_SOURCE,
                _main_function(function_name),
            )
            self.assertNotIn("user_uses_service_manager_openapi", source)
            self.assertIn("get_shops", source, function_name)
        helper = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("manager_shop_ids_for_user"),
        )
        self.assertIn("WHERE telegram_id = ? AND mode = 'manager'", helper)

    def test_detailed_button_pdfs_are_bilingual_and_complete(self) -> None:
        regular, bold = pdf_support.resolve_pdf_font_paths(
            app_dir=Path("/directory-that-does-not-exist"),
            system_regular_fonts=(),
            system_bold_fonts=(),
        )
        self.assertTrue(regular.exists())
        self.assertTrue(bold.exists())

        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            for lang in ("ru", "uz"):
                expense_rows = []
                problem_rows = []
                unit_rows = []
                for index in range(1, 46):
                    title = (
                        f"{index:02d}. Очень длинное название товара для проверки PDF отчёта"
                        if lang == "ru"
                        else f"{index:02d}. PDF hisobotini tekshirish uchun juda uzun tovar nomi"
                    )
                    expense_rows.append(
                        {
                            "date": datetime(2026, 7, 25, 10, 30),
                            "display_name": (
                                f"{index:02d}. Хранение Uzum"
                                if lang == "ru"
                                else f"{index:02d}. Uzum saqlash xizmati"
                            ),
                            "display_source": "Хранение" if lang == "ru" else "Saqlash",
                            "signed_amount": 1000 + index,
                            "included_in_profit": True,
                        }
                    )
                    problem_rows.append(
                        {
                            "date": datetime(2026, 7, 25, 10, 30),
                            "kind": "return" if index % 2 else "cancel",
                            "order_id": f"ORD-{index:04d}",
                            "title": title,
                            "sku": "БЕЛЫЙ / XL" if lang == "ru" else "OQ / XL",
                            "qty": 1,
                            "revenue": 100000 + index,
                            "status": "RETURNED" if index % 2 else "CANCELED",
                            "reason": (
                                "Причина передана Uzum"
                                if lang == "ru"
                                else "Sabab Uzum tomonidan berilgan"
                            ),
                        }
                    )
                    unit_rows.append(
                        {
                            "title": title,
                            "sku": "БЕЛЫЙ / XL" if lang == "ru" else "OQ / XL",
                            "variant_count": 1,
                            "qty": 2,
                            "revenue": 200000 + index,
                            "commission": 26000,
                            "logistics": 10000,
                            "payout": 164000,
                            "cost_per_unit": 60000,
                            "cost_total": 120000,
                            "known_cost_qty": 2,
                            "known_revenue": 200000 + index,
                            "known_tax_expense": 8000,
                            "net_profit": 36000,
                            "net_margin": 18,
                            "roi": 30,
                            "cost_complete": True,
                        }
                    )

                payloads = {
                    "expenses": {
                        "shop_id": 12345,
                        "generated_at": datetime(2026, 7, 25, 15, 30),
                        "period_label": "26.06.2026 - 25.07.2026",
                        "summary": {
                            "total": 47025,
                            "booked_count": 45,
                            "deductions": 47025,
                            "refunds": 0,
                            "storage": 47025,
                            "advertising": 0,
                            "penalty": 0,
                            "other": 0,
                        },
                        "rows": expense_rows,
                    },
                    "cancellations": {
                        "shop_id": 12345,
                        "generated_at": datetime(2026, 7, 25, 15, 30),
                        "period_label": "26.06.2026 - 25.07.2026",
                        "summary": {
                            "cancelled": 22,
                            "returned": 23,
                            "row_count": 45,
                            "qty": 45,
                            "amount": 4500000,
                        },
                        "rows": problem_rows,
                    },
                    "unit": {
                        "shop_id": 12345,
                        "generated_at": datetime(2026, 7, 25, 15, 30),
                        "period_label": "26.06.2026 - 25.07.2026",
                        "summary": {
                            "units": 90,
                            "revenue": sum(row["revenue"] for row in unit_rows),
                            "payout": sum(row["payout"] for row in unit_rows),
                            "net_profit": sum(row["net_profit"] for row in unit_rows),
                            "coverage": 1,
                            "missing_count": 0,
                            "known_revenue": sum(row["known_revenue"] for row in unit_rows),
                        },
                        "rows": unit_rows,
                    },
                    "profit": {
                        "shop_id": 12345,
                        "generated_at": datetime(2026, 7, 25, 15, 30),
                        "period_label": "26.06.2026 - 25.07.2026",
                        "summary": {
                            "units": 90,
                            "revenue": sum(
                                row["revenue"] for row in unit_rows
                            ),
                            "payout": sum(
                                row["payout"] for row in unit_rows
                            ),
                            "net_profit": 1450000,
                            "coverage": 1,
                            "missing_count": 0,
                            "known_count": len(unit_rows),
                            "known_revenue": sum(
                                row["known_revenue"] for row in unit_rows
                            ),
                        },
                        "business_profit": {
                            "complete": True,
                            "calculation_revenue": sum(
                                row["revenue"] for row in unit_rows
                            ),
                            "calculation_commission": sum(
                                row["commission"] for row in unit_rows
                            ),
                            "calculation_logistics": sum(
                                row["logistics"] for row in unit_rows
                            ),
                            "other_payout_deductions": 0,
                            "payout_adjustment": 0,
                            "calculation_payout": sum(
                                row["payout"] for row in unit_rows
                            ),
                            "cost_total": sum(
                                row["cost_total"] for row in unit_rows
                            ),
                            "known_profit": 1980000,
                            "tax_expense": 360000,
                            "uzum_expense_deductions": 120000,
                            "uzum_expense_refunds": 0,
                            "external_expense_total": 50000,
                            "net_profit": 1450000,
                            "uzum_expenses_available": True,
                        },
                        "rows": unit_rows,
                    },
                }
                expected_titles = {
                    "expenses": "Расходы Uzum" if lang == "ru" else "Uzum xarajatlari",
                    "cancellations": (
                        "Отмены и возвраты"
                        if lang == "ru"
                        else "Bekor qilish va qaytarishlar"
                    ),
                    "unit": "Юнит-экономика" if lang == "ru" else "Unit iqtisodiyot",
                    "profit": (
                        "Прибыль за 30 дней"
                        if lang == "ru"
                        else "30 kunlik foyda"
                    ),
                }
                last_title = (
                    "45. Очень длинное название товара"
                    if lang == "ru"
                    else "45. PDF hisobotini tekshirish"
                )
                for kind, payload in payloads.items():
                    pdf = seller_pdf_report.build_seller_detail_pdf(
                        payload,
                        root / f"{kind}_{lang}.pdf",
                        kind=kind,
                        lang=lang,
                        regular_font_path=regular,
                        bold_font_path=bold,
                    )
                    reader = PdfReader(str(pdf))
                    self.assertGreaterEqual(len(reader.pages), 2)
                    pdf_text = "\n".join(
                        page.extract_text() or ""
                        for page in reader.pages
                    )
                    self.assertIn(expected_titles[kind], pdf_text)
                    if kind != "expenses":
                        self.assertIn(last_title, pdf_text)
                    if kind == "profit":
                        self.assertIn(
                            "Как получился результат"
                            if lang == "ru"
                            else "Natija qanday hisoblandi",
                            pdf_text,
                        )

    def test_bundled_pdf_fonts_work_without_system_fonts(self) -> None:
        regular, bold = pdf_support.resolve_pdf_font_paths(
            app_dir=Path("/directory-that-does-not-exist"),
            system_regular_fonts=(),
            system_bold_fonts=(),
        )
        self.assertEqual(regular.name, "DejaVuSans.ttf")
        self.assertEqual(bold.name, "DejaVuSans-Bold.ttf")
        self.assertTrue(regular.is_file())
        self.assertTrue(bold.is_file())
        self.assertGreater(regular.stat().st_size, 500_000)
        self.assertGreater(bold.stat().st_size, 500_000)

    def test_report_artifact_validators_reject_truncated_files(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            workbook_path = root / "valid.xlsx"
            workbook = Workbook()
            workbook.active["A1"] = "Seller.pro.uz"
            workbook.save(workbook_path)
            workbook.close()
            self.assertEqual(
                pdf_support.validate_xlsx_file(workbook_path),
                workbook_path,
            )

            docx_path = root / "valid.docx"
            document = Document()
            document.add_paragraph("Seller.pro.uz")
            document.save(docx_path)
            self.assertEqual(
                pdf_support.validate_docx_file(docx_path),
                docx_path,
            )

            regular, bold = pdf_support.resolve_pdf_font_paths(
                app_dir=root,
                system_regular_fonts=(),
                system_bold_fonts=(),
            )
            pdf_path = seller_pdf_report.build_seller_detail_pdf(
                {
                    "shop_id": 12345,
                    "period_label": "30 дней",
                    "summary": {
                        "total": 1000,
                        "booked_count": 1,
                        "deductions": 1000,
                        "refunds": 0,
                    },
                    "rows": [],
                },
                root / "valid.pdf",
                kind="expenses",
                lang="ru",
                regular_font_path=regular,
                bold_font_path=bold,
            )
            self.assertEqual(
                pdf_support.validate_pdf_file(pdf_path),
                pdf_path,
            )

            bad_pdf = root / "broken.pdf"
            bad_pdf.write_bytes(b"%PDF-1.7\ntruncated")
            with self.assertRaises(RuntimeError):
                pdf_support.validate_pdf_file(bad_pdf)
            bad_xlsx = root / "broken.xlsx"
            bad_xlsx.write_bytes(b"not an Excel workbook")
            with self.assertRaises(RuntimeError):
                pdf_support.validate_xlsx_file(bad_xlsx)
            bad_docx = root / "broken.docx"
            bad_docx.write_bytes(b"not a Word document")
            with self.assertRaises(RuntimeError):
                pdf_support.validate_docx_file(bad_docx)

    def test_every_report_delivery_validates_artifact(self) -> None:
        expectations = {
            "send_stock_list": ("validate_pdf_file", "answer_document"),
            "_send_compensation_register": (
                "validate_xlsx_file",
                "answer_document",
            ),
            "loss_claim_documents": (
                "validate_xlsx_file",
                "validate_docx_file",
                "answer_document",
            ),
            "export_products": ("validate_xlsx_file", "answer_document"),
            "report_excel": ("validate_xlsx_file", "answer_document"),
            "_build_seller_pdf_for_user": (
                "validate_pdf_file",
                "return filename",
            ),
            "_send_detail_pdf_document": (
                "validate_pdf_file",
                "answer_document",
            ),
            "sku_label_items_received": (
                "validate_pdf_file",
                "answer_document",
            ),
            "_send_daily_finance_report": (
                "validate_xlsx_file",
                "validate_pdf_file",
                "answer_document",
            ),
            "_deliver_pending_notifications": (
                "validate_pdf_file",
                "send_bot_document",
            ),
        }
        for function_name, markers in expectations.items():
            source = ast.get_source_segment(
                MAIN_SOURCE,
                _main_function(function_name),
            )
            for marker in markers:
                self.assertIn(marker, source, function_name)

    def test_message_labels_have_single_owner(self) -> None:
        tree = ast.parse(MAIN_SOURCE)
        owners: dict[str, set[str]] = {}
        for node in tree.body:
            if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                continue
            for decorator in node.decorator_list:
                if not (
                    isinstance(decorator, ast.Call)
                    and isinstance(decorator.func, ast.Attribute)
                    and decorator.func.attr == "message"
                    and decorator.args
                ):
                    continue
                expression = decorator.args[0]
                labels: list[str] = []
                if (
                    isinstance(expression, ast.Compare)
                    and len(expression.comparators) == 1
                    and isinstance(expression.comparators[0], ast.Constant)
                    and isinstance(expression.comparators[0].value, str)
                ):
                    labels = [expression.comparators[0].value]
                elif (
                    isinstance(expression, ast.Call)
                    and isinstance(expression.func, ast.Attribute)
                    and expression.func.attr == "in_"
                    and expression.args
                    and isinstance(
                        expression.args[0],
                        (ast.Set, ast.Tuple, ast.List),
                    )
                ):
                    labels = [
                        item.value
                        for item in expression.args[0].elts
                        if isinstance(item, ast.Constant)
                        and isinstance(item.value, str)
                    ]
                for label in labels:
                    owners.setdefault(label, set()).add(node.name)
        duplicates = {
            label: sorted(functions)
            for label, functions in owners.items()
            if len(functions) > 1
        }
        self.assertEqual(duplicates, {})
        for label, function_name in {
            "💰 Продажи": "button_sales_section_simple",
            "💰 Savdo": "button_sales_section_simple",
            "📦 Склад": "button_stock_section_simple",
            "📦 Ombor": "button_stock_section_simple",
            "📊 Отчёты": "button_reports_section_simple",
            "📊 Hisobotlar": "button_reports_section_simple",
            "☰ Ещё": "button_more_section",
            "☰ Yana": "button_more_section",
            "⭐ Отзывы": "button_reviews",
            "⭐ Sharhlar": "button_reviews",
            "🔒 Отзывы": "manager_connection_button",
            "🔒 Sharhlar": "manager_connection_button",
            "🛒 Заказы FBS": "button_today_orders",
            "🛒 FBS buyurtmalar": "button_today_orders",
            "🛒 Заказы": "button_today_orders",
            "🛒 Buyurtmalar": "button_today_orders",
            "🚨 Важно сейчас": "button_important_now",
            "🚨 Hozir muhim": "button_important_now",
        }.items():
            self.assertEqual(owners.get(label), {function_name}, label)

    def test_optional_excel_loss_section_cannot_abort_report(self) -> None:
        source = ast.get_source_segment(
            MAIN_SOURCE,
            _main_function("_build_full_excel_report"),
        )
        self.assertIn(
            "Excel report: cumulative loss section unavailable",
            source,
        )
        self.assertIn("loss_data_available = False", source)
        self.assertIn("lost_rows = []", source)
        self.assertIn(
            "Остальные листы отчёта сформированы",
            source,
        )

    def test_detail_pdf_keeps_unknown_costs_and_refunds_honest(self) -> None:
        regular, bold = pdf_support.resolve_pdf_font_paths(
            app_dir=Path("/missing"),
            system_regular_fonts=(),
            system_bold_fonts=(),
        )
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            expenses = seller_pdf_report.build_seller_detail_pdf(
                {
                    "shop_id": 12345,
                    "period_label": "30 дней",
                    "summary": {
                        "total": 5000,
                        "booked_count": 2,
                        "deductions": 10000,
                        "refunds": 5000,
                    },
                    "rows": [
                        {
                            "date": datetime(2026, 7, 25, 10, 30),
                            "display_name": "Возврат хранения",
                            "display_source": "Хранение",
                            "signed_amount": -5000,
                            "included_in_profit": True,
                        },
                        {
                            "date": datetime(2026, 7, 25, 11, 30),
                            "display_name": "Логистика заказа",
                            "display_source": "Заказ",
                            "signed_amount": 10000,
                            "included_in_profit": False,
                        },
                    ],
                },
                root / "expenses_edge.pdf",
                kind="expenses",
                lang="ru",
                regular_font_path=regular,
                bold_font_path=bold,
            )
            expense_text = "\n".join(
                page.extract_text() or ""
                for page in PdfReader(str(expenses)).pages
            )
            self.assertIn("Возврат от Uzum", expense_text)
            self.assertIn("Уже учтено в выплате", expense_text)
            self.assertIn("+ 5 000 сум", expense_text)

            unit = seller_pdf_report.build_seller_detail_pdf(
                {
                    "shop_id": 12345,
                    "period_label": "30 дней",
                    "summary": {
                        "units": 1,
                        "revenue": 100000,
                        "payout": 80000,
                        "net_profit": 0,
                        "coverage": 0,
                        "known_count": 0,
                        "known_revenue": 0,
                        "missing_count": 1,
                    },
                    "rows": [
                        {
                            "title": "Товар без purchasePrice",
                            "sku": "БЕЛЫЙ",
                            "variant_count": 1,
                            "qty": 1,
                            "revenue": 100000,
                            "commission": 15000,
                            "logistics": 5000,
                            "payout": 80000,
                            "cost_per_unit": None,
                            "cost_complete": False,
                        }
                    ],
                },
                root / "unit_missing_cost.pdf",
                kind="unit",
                lang="ru",
                regular_font_path=regular,
                bold_font_path=bold,
            )
            unit_text = "\n".join(
                page.extract_text() or ""
                for page in PdfReader(str(unit)).pages
            )
            self.assertIn("Товар без purchasePrice", unit_text)
            self.assertIn("не рассчитаны", unit_text)


if __name__ == "__main__":
    visual_dir = os.getenv("QA_VISUAL_DIR")
    if visual_dir:
        target = Path(visual_dir)
        target.mkdir(parents=True, exist_ok=True)
        _build_full_workbook(target / "full.xlsx")
    unittest.main(verbosity=2)
