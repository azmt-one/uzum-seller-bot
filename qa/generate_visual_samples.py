from __future__ import annotations

import sys
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from formatters import flatten_sku_rows
from app.pdf_support import resolve_pdf_font_paths
from seller_pdf_report import build_seller_detail_pdf, build_seller_pdf_report
from seller_reports import (
    build_claim_pdf,
    build_compensation_workbook,
    build_daily_finance_pdf,
    build_daily_finance_workbook,
    build_stock_products_pdf,
)
from qa.release_tests_legacy import _build_full_workbook
from qa.test_business_dynamics_pdf import complete_payload
from app.business_dynamics_pdf import build_business_dynamics_pdf


def _titles(index: int) -> tuple[str, str]:
    ru = (
        f"{index:02d}. Универсальный шампунь для всех типов волос, "
        "увлажнение и восстановление, семейная упаковка 760 мл"
    )
    uz = (
        f"{index:02d}. Barcha turdagi sochlar uchun universal shampun, "
        "namlash va tiklash, oilaviy qadoq 760 ml"
    )
    return ru, uz


def _localized_rows(lang: str, count: int = 45) -> list[dict]:
    result: list[dict] = []
    for index in range(1, count + 1):
        ru, uz = _titles(index)
        product = {
            "productId": 1000 + index,
            "productTitleRu": ru,
            "productTitleUz": uz,
            "skuList": [
                {
                    "skuId": 2000 + index,
                    "skuTitleRu": "БЕЛЫЙ / БОЛЬШОЙ",
                    "skuTitleUz": "OQ / KATTA",
                    "barcode": str(4780000000000 + index),
                    "price": 100000 + index * 1000,
                    "commission": 12,
                }
            ],
        }
        result.append(flatten_sku_rows([product], lang=lang)[0])
    return result


def _daily_payload(lang: str) -> dict:
    rows = _localized_rows(lang)
    products = []
    for index, row in enumerate(rows, start=1):
        revenue = 100000 + index * 1000
        payout = revenue * 0.82
        cost = revenue * 0.45
        tax = revenue * 0.04
        products.append(
            {
                "title": row["product_title"],
                "sku": row["sku_title"],
                "qty": 1 + index % 3,
                "revenue": revenue,
                "payout": payout,
                "cost_total": cost,
                "tax_expense": tax,
                "net_profit": payout - cost - tax,
            }
        )
    revenue_total = sum(float(item["revenue"]) for item in products)
    payout_total = sum(float(item["payout"]) for item in products)
    cost_total = sum(float(item["cost_total"]) for item in products)
    tax_total = sum(float(item["tax_expense"]) for item in products)
    return {
        "date": date(2026, 7, 25),
        "shop_id": 12345,
        "accepted": {"orders": len(products), "units": sum(item["qty"] for item in products)},
        "issued": {"orders": len(products)},
        "business": {
            "calculation_revenue": revenue_total,
            "calculation_payout": payout_total,
            "cost_total": cost_total,
            "tax_expense": tax_total,
            "uzum_expense_deductions": 25000,
            "uzum_expense_refunds": 5000,
            "external_expense_total": 50000,
        },
        "products": products,
        "complete": True,
    }


def _compensation_rows(lang: str) -> list[dict]:
    rows = []
    for index, row in enumerate(_localized_rows(lang), start=1):
        compensation = 88000 + index * 100
        quantity = 1 + index % 3
        rows.append(
            {
                "product_id": row["product_id"],
                "title": row["product_title"],
                "sku_id": row["sku_id"],
                "sku": row["sku_title"],
                "barcode": row["barcode"],
                "compensation": compensation,
                "quantity": quantity,
                "total": compensation * quantity,
            }
        )
    return rows


def _stock_rows(lang: str) -> list[dict]:
    result: list[dict] = []
    for index, row in enumerate(_localized_rows(lang), start=1):
        fbo = index % 7
        fbs = index % 5
        physical_total = fbo + fbs
        blocked = index % 11 == 0
        moderation = index % 13 == 0
        unavailable = blocked or moderation
        state = "blocked" if blocked else "moderation" if moderation else "sellable"
        result.append(
            {
                "title": row["product_title"],
                "sku_count": 1,
                "variant_count": 1,
                "fbo": fbo,
                "fbs": fbs,
                "physical_total": physical_total,
                "total": 0 if unavailable else physical_total,
                "sellable_fbo": 0 if unavailable else fbo,
                "sellable_fbs": 0 if unavailable else fbs,
                "sellable_total": 0 if unavailable else physical_total,
                "unavailable_fbo": fbo if unavailable else 0,
                "unavailable_fbs": fbs if unavailable else 0,
                "unavailable_total": physical_total if unavailable else 0,
                "availability_state": state,
                "availability_states": [state],
                "availability_ru": (
                    "Заблокирован"
                    if blocked
                    else "Не продаётся: модерация"
                    if moderation
                    else "Доступен к продаже"
                ),
                "availability_uz": (
                    "Bloklangan"
                    if blocked
                    else "Sotilmaydi: moderatsiya"
                    if moderation
                    else "Sotuvga mavjud"
                ),
                "sold_7": index % 4,
                "days_left": None if unavailable else max(1, index % 20),
                "action_ru": (
                    "Проверить статус карточки"
                    if unavailable
                    else "Контроль не требуется"
                ),
                "action_uz": (
                    "Kartochka holatini tekshirish"
                    if unavailable
                    else "Nazorat talab qilinmaydi"
                ),
            }
        )
    return result


def _management_payload(lang: str) -> dict:
    daily = _daily_payload(lang)
    products = daily["products"]
    return {
        "generated_at": datetime(2026, 7, 25, 15, 30),
        "period_label": "30 дней" if lang == "ru" else "30 kun",
        "shop_id": 12345,
        "stats": {
            "orders": 45,
            "units": sum(item["qty"] for item in products),
            "revenue": sum(item["revenue"] for item in products),
            "payout_total": sum(item["payout"] for item in products),
            "cancelled": 3,
            "returns": 2,
        },
        "business_profit": daily["business"],
        "profit": {"known": True},
        "products": products,
        "stock": _stock_rows(lang),
        "actions": [
            {
                "priority": "warning",
                "title": item["title"],
                "title_ru": item["title"] if lang == "ru" else None,
                "title_uz": item["title"] if lang == "uz" else None,
                "body_ru": "Проверьте остаток и подготовьте поставку.",
                "body_uz": "Qoldiqni tekshiring va yetkazib berishni tayyorlang.",
                "recommendation_ru": "Сверить с кабинетом Uzum.",
                "recommendation_uz": "Uzum kabineti bilan solishtiring.",
            }
            for item in products[:12]
        ],
        "problems": [],
        "cumulative_defects": [
            {"title": item["title"], "qty": 1, "amount": 88000}
            for item in products[:8]
        ],
    }


def _detail_payloads(lang: str) -> dict[str, dict]:
    rows = _localized_rows(lang)
    expense_rows = []
    problem_rows = []
    unit_rows = []
    for index, row in enumerate(rows, start=1):
        title = row["product_title"]
        sku = row["sku_title"]
        revenue = 120000 + index * 1500
        commission = revenue * 0.13
        logistics = 5250
        payout = revenue - commission - logistics
        cost_total = 65000 + index * 300
        tax = revenue * 0.04
        net_profit = payout - cost_total - tax
        expense_rows.append(
            {
                "date": datetime(2026, 7, 25, 10, 30),
                "display_name": (
                    f"{index:02d}. Хранение товара на складе Uzum"
                    if lang == "ru"
                    else f"{index:02d}. Tovarni Uzum omborida saqlash"
                ),
                "display_source": "Хранение" if lang == "ru" else "Saqlash",
                "signed_amount": 1500 + index * 25,
                "included_in_profit": True,
            }
        )
        problem_rows.append(
            {
                "date": datetime(2026, 7, 25, 10, 30),
                "kind": "return" if index % 3 == 0 else "cancel",
                "order_id": f"ORD-{20260000 + index}",
                "title": title,
                "sku": sku,
                "qty": 1 + index % 2,
                "revenue": revenue,
                "status": "RETURNED" if index % 3 == 0 else "CANCELED",
                "reason": (
                    "Покупатель отказался или причина передана Uzum"
                    if lang == "ru"
                    else "Xaridor rad etdi yoki sabab Uzum tomonidan berilgan"
                ),
            }
        )
        unit_rows.append(
            {
                "title": title,
                "sku": sku,
                "variant_count": 1,
                "qty": 1 + index % 3,
                "revenue": revenue,
                "commission": commission,
                "logistics": logistics,
                "payout": payout,
                "cost_per_unit": cost_total,
                "cost_total": cost_total,
                "known_cost_qty": 1,
                "known_revenue": revenue,
                "known_tax_expense": tax,
                "net_profit": net_profit,
                "net_margin": net_profit / revenue * 100,
                "roi": net_profit / cost_total * 100,
                "cost_complete": True,
            }
        )
    return {
        "expenses": {
            "shop_id": 12345,
            "generated_at": datetime(2026, 7, 25, 15, 30),
            "period_label": "26.06.2026 - 25.07.2026",
            "summary": {
                "total": sum(item["signed_amount"] for item in expense_rows),
                "booked_count": len(expense_rows),
                "deductions": sum(item["signed_amount"] for item in expense_rows),
                "refunds": 0,
                "storage": sum(item["signed_amount"] for item in expense_rows),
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
                "cancelled": sum(item["kind"] == "cancel" for item in problem_rows),
                "returned": sum(item["kind"] == "return" for item in problem_rows),
                "row_count": len(problem_rows),
                "qty": sum(item["qty"] for item in problem_rows),
                "amount": sum(item["revenue"] for item in problem_rows),
            },
            "rows": problem_rows,
        },
        "unit": {
            "shop_id": 12345,
            "generated_at": datetime(2026, 7, 25, 15, 30),
            "period_label": "26.06.2026 - 25.07.2026",
            "summary": {
                "units": sum(item["qty"] for item in unit_rows),
                "revenue": sum(item["revenue"] for item in unit_rows),
                "payout": sum(item["payout"] for item in unit_rows),
                "net_profit": sum(item["net_profit"] for item in unit_rows),
                "coverage": 1,
                "missing_count": 0,
                "known_count": len(unit_rows),
                "known_revenue": sum(item["known_revenue"] for item in unit_rows),
            },
            "rows": unit_rows,
        },
        "profit": {
            "shop_id": 12345,
            "generated_at": datetime(2026, 7, 25, 15, 30),
            "period_label": "26.06.2026 - 25.07.2026",
            "summary": {
                "units": sum(item["qty"] for item in unit_rows),
                "revenue": sum(item["revenue"] for item in unit_rows),
                "payout": sum(item["payout"] for item in unit_rows),
                "net_profit": (
                    sum(item["payout"] for item in unit_rows)
                    - sum(item["cost_total"] for item in unit_rows)
                    - sum(
                        item["known_tax_expense"] for item in unit_rows
                    )
                    - 70000
                ),
                "coverage": 1,
                "missing_count": 0,
                "known_count": len(unit_rows),
                "known_revenue": sum(
                    item["known_revenue"] for item in unit_rows
                ),
            },
            "business_profit": {
                "complete": True,
                "calculation_revenue": sum(
                    item["revenue"] for item in unit_rows
                ),
                "calculation_commission": sum(
                    item["commission"] for item in unit_rows
                ),
                "calculation_logistics": sum(
                    item["logistics"] for item in unit_rows
                ),
                "other_payout_deductions": 0,
                "payout_adjustment": 0,
                "calculation_payout": sum(
                    item["payout"] for item in unit_rows
                ),
                "cost_total": sum(
                    item["cost_total"] for item in unit_rows
                ),
                "known_profit": (
                    sum(item["payout"] for item in unit_rows)
                    - sum(item["cost_total"] for item in unit_rows)
                ),
                "tax_expense": sum(
                    item["known_tax_expense"] for item in unit_rows
                ),
                "uzum_expense_deductions": 25000,
                "uzum_expense_refunds": 5000,
                "external_expense_total": 50000,
                "net_profit": (
                    sum(item["payout"] for item in unit_rows)
                    - sum(item["cost_total"] for item in unit_rows)
                    - sum(
                        item["known_tax_expense"] for item in unit_rows
                    )
                    - 25000
                    + 5000
                    - 50000
                ),
            },
            "rows": unit_rows,
        },
    }


def generate(target: Path) -> list[Path]:
    target.mkdir(parents=True, exist_ok=True)
    outputs: list[Path] = []
    seller_details = {
        "full_name": "Иванов Иван Иванович",
        "company": "ИП Иванов",
        "tax_id": "309376127",
        "bank_account": "20208000900000000001",
        "mfo": "00443",
    }
    regular, bold = resolve_pdf_font_paths(
        app_dir=target / "empty-app-directory",
        system_regular_fonts=(),
        system_bold_fonts=(),
    )

    outputs.append(_build_full_workbook(target / "full_ru.xlsx"))
    for lang in ("ru", "uz"):
        daily = _daily_payload(lang)
        compensation = _compensation_rows(lang)
        stock = _stock_rows(lang)
        details = _detail_payloads(lang)
        outputs.extend(
            [
                build_business_dynamics_pdf(
                    complete_payload(shops=10),
                    target / f"business_dynamics_{lang}.pdf",
                    lang=lang, regular_font_path=regular, bold_font_path=bold,
                ),
                build_daily_finance_workbook(
                    daily,
                    target / f"daily_{lang}.xlsx",
                    lang=lang,
                ),
                build_daily_finance_pdf(
                    daily,
                    target / f"daily_{lang}.pdf",
                    lang=lang,
                ),
                build_compensation_workbook(
                    compensation,
                    target / f"loss_{lang}.xlsx",
                    kind="loss",
                    lang=lang,
                ),
                build_compensation_workbook(
                    compensation,
                    target / f"damage_{lang}.xlsx",
                    kind="damage",
                    lang=lang,
                ),
                build_claim_pdf(
                    compensation,
                    target / f"claim_loss_{lang}.pdf",
                    kind="loss",
                    shop_id=12345,
                    seller_details=seller_details,
                    lang=lang,
                ),
                build_claim_pdf(
                    compensation,
                    target / f"claim_damage_{lang}.pdf",
                    kind="damage",
                    shop_id=12345,
                    seller_details=seller_details,
                    lang=lang,
                ),
                build_stock_products_pdf(
                    stock,
                    target / f"stock_{lang}.pdf",
                    shop_id=12345,
                    sku_count=45,
                    lang=lang,
                    generated_at=datetime(2026, 7, 25, 15, 30),
                ),
                build_seller_pdf_report(
                    _management_payload(lang),
                    target / f"management_{lang}.pdf",
                    lang=lang,
                    regular_font_path=regular,
                    bold_font_path=bold,
                ),
                build_seller_detail_pdf(
                    details["expenses"],
                    target / f"expenses_{lang}.pdf",
                    kind="expenses",
                    lang=lang,
                    regular_font_path=regular,
                    bold_font_path=bold,
                ),
                build_seller_detail_pdf(
                    details["cancellations"],
                    target / f"cancellations_{lang}.pdf",
                    kind="cancellations",
                    lang=lang,
                    regular_font_path=regular,
                    bold_font_path=bold,
                ),
                build_seller_detail_pdf(
                    details["unit"],
                    target / f"unit_{lang}.pdf",
                    kind="unit",
                    lang=lang,
                    regular_font_path=regular,
                    bold_font_path=bold,
                ),
                build_seller_detail_pdf(
                    details["profit"],
                    target / f"profit_{lang}.pdf",
                    kind="profit",
                    lang=lang,
                    regular_font_path=regular,
                    bold_font_path=bold,
                ),
            ]
        )
    return outputs


if __name__ == "__main__":
    destination = Path(sys.argv[1] if len(sys.argv) > 1 else "qa-output")
    for output in generate(destination):
        print(output)
