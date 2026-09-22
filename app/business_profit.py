from __future__ import annotations

from typing import Any

from app.message_locale import money_text as _format_money


def normalize_lang(value: Any) -> str:
    return "uz" if str(value or "ru").strip().lower().startswith("uz") else "ru"


def _merge_noorza_stats(stats_list: list[dict[str, Any]]) -> dict[str, Any]:
    result = {
        "rows": 0.0,
        "orders": 0.0,
        "cancelled": 0.0,
        "returned_rows": 0.0,
        "units": 0.0,
        "returns": 0.0,
        "revenue": 0.0,
        "commission": 0.0,
        "logistics": 0.0,
        "payout_total": 0.0,
        "withdrawn": 0.0,
        "left_to_withdraw": 0.0,
        "commission_complete": True,
        "logistics_complete": True,
        "payout_complete": True,
        "withdrawn_complete": True,
        "left_to_withdraw_complete": True,
        "revenue_complete": True,
        "orders_complete": True,
        "rows_complete": True,
        "units_complete": True,
        "returns_complete": True,
        "cancelled_units_complete": True,
        "statuses": {},
    }
    statuses: dict[str, int] = {}
    products: dict[str, dict[str, Any]] = {}
    for stats in stats_list:
        for flag in (
            "commission_complete",
            "logistics_complete",
            "payout_complete",
            "withdrawn_complete",
            "left_to_withdraw_complete",
            "revenue_complete",
            "orders_complete",
            "rows_complete",
            "units_complete",
            "returns_complete",
            "cancelled_units_complete",
        ):
            inferred = (
                stats.get("revenue") is not None
                if flag == "revenue_complete"
                else stats.get("orders") is not None
                if flag == "orders_complete"
                else stats.get(
                    flag.removesuffix("_complete"),
                ) is not None
            )
            result[flag] = bool(result.get(flag)) and bool(
                stats.get(flag, inferred)
            )
        for key in ("rows", "orders", "cancelled", "returned_rows", "units", "returns", "revenue", "commission", "logistics", "payout_total", "withdrawn", "left_to_withdraw"):
            result[key] = float(result.get(key) or 0) + float(stats.get(key) or 0)
        for status, count in (stats.get("statuses") or {}).items():
            statuses[str(status)] = statuses.get(str(status), 0) + int(count or 0)
        for product in stats.get("top_products") or []:
            key = " ".join(str(product.get("title") or "—").casefold().split())
            entry = products.setdefault(key, {
                "title": product.get("title"),
                "qty": 0.0,
                "revenue": 0.0,
                "payout": 0.0,
                "payout_complete": True,
            })
            entry["payout_complete"] = bool(entry.get("payout_complete")) and bool(
                product.get("payout_complete", True)
            )
            for field in ("qty", "revenue"):
                entry[field] = float(entry.get(field) or 0) + float(product.get(field) or 0)
            if product.get("payout_complete", True):
                entry["payout"] = float(entry.get("payout") or 0) + float(
                    product.get("payout") or 0
                )
    result["statuses"] = statuses
    known_revenue = float(result.get("revenue") or 0)
    known_orders = float(result.get("orders") or 0)
    revenue = known_revenue if result.get("revenue_complete") else None
    orders = known_orders if result.get("orders_complete") else None
    result["known_revenue"] = known_revenue
    result["revenue"] = revenue
    result["orders"] = orders
    units = float(result.get("units") or 0)
    total_outcomes = float(result.get("rows") or 0) + float(result.get("cancelled") or 0) + float(result.get("returned_rows") or 0)
    result["average_order"] = (
        known_revenue / known_orders
        if result.get("revenue_complete")
        and result.get("orders_complete")
        and known_orders > 0
        else 0.0
        if not stats_list
        else None
    )
    result["average_unit"] = (
        known_revenue / units
        if result.get("revenue_complete")
        and result.get("units_complete")
        and units > 0
        else 0.0
        if not stats_list
        else None
    )
    result["commission_rate"] = (
        float(result.get("commission") or 0) / known_revenue
        if known_revenue > 0
        and result.get("revenue_complete")
        and result.get("commission_complete")
        else None
    )
    result["logistics_rate"] = (
        float(result.get("logistics") or 0) / known_revenue
        if known_revenue > 0
        and result.get("revenue_complete")
        and result.get("logistics_complete")
        else None
    )
    result["cancellation_rate"] = (
        float(result.get("cancelled") or 0) / max(1.0, total_outcomes)
        if result.get("rows_complete")
        else None
    )
    result["top_products"] = (
        sorted(
            products.values(),
            key=lambda value: float(value.get("revenue") or 0),
            reverse=True,
        )[:5]
        if result.get("revenue_complete")
        else []
    )
    return result

def _profit_summary_from_unit_rows(rows: list[dict[str, Any]], stats: dict[str, Any]) -> dict[str, Any]:
    known_rows = [r for r in rows if float(r.get("known_cost_qty") or (r.get("qty") if r.get("cost_per_unit") is not None else 0) or 0) > 0]
    cost_total = sum(float(r.get("cost_total") or 0) for r in known_rows)
    known_payout_complete = bool(known_rows) and all(
        bool(r.get("payout_complete", r.get("payout") is not None))
        for r in known_rows
    )
    known_commission_complete = bool(known_rows) and all(
        bool(r.get("commission_complete", r.get("commission") is not None))
        for r in known_rows
    )
    known_logistics_complete = bool(known_rows) and all(
        bool(r.get("logistics_complete", r.get("logistics") is not None))
        for r in known_rows
    )
    known_profit = (
        sum(float(r["profit"]) for r in known_rows if r.get("profit") is not None)
        if known_payout_complete
        else None
    )
    known_net_profit_complete = bool(known_rows) and all(
        r.get("net_profit") is not None for r in known_rows
    )
    known_net_profit = (
        sum(float(r["net_profit"]) for r in known_rows)
        if known_payout_complete and known_net_profit_complete
        else None
    )
    known_revenue_complete = bool(known_rows) and all(
        bool(r.get("revenue_complete", r.get("revenue") is not None))
        for r in known_rows
    )
    known_revenue = sum(
        float(r["known_revenue"] if r.get("known_revenue") is not None else r.get("revenue") or 0)
        for r in known_rows
    )
    known_payout = sum(
        float(r["known_payout"] if r.get("known_payout") is not None else r.get("payout") or 0)
        for r in known_rows
    )
    known_commission = sum(float(r.get("known_commission") or 0) for r in known_rows)
    known_logistics = sum(float(r.get("known_logistics") or 0) for r in known_rows)
    missing = [r for r in rows if not bool(r.get("cost_complete", r.get("cost_per_unit") is not None))]
    missing_count = sum(
        int(r.get("missing_variant_count") or 1)
        for r in missing
    )
    known_count = sum(
        int(
            r["known_variant_count"]
            if r.get("known_variant_count") is not None
            else 1
        )
        for r in known_rows
    )
    total_count = sum(max(1, int(r.get("variant_count") or 1)) for r in rows)
    revenue_complete = bool(
        stats.get("revenue_complete", stats.get("revenue") is not None)
    )
    total_revenue = float(stats.get("revenue") or 0)
    margin = (
        float(known_profit) / known_revenue * 100.0
        if known_profit is not None and known_revenue > 0
        else None
    )
    coverage = (
        known_revenue / total_revenue
        if revenue_complete and total_revenue > 0 and known_revenue_complete
        else 1.0
        if revenue_complete and total_revenue <= 0 and not rows
        else 0.0
    )
    return {
        "cost_total": cost_total,
        "profit": known_profit,
        "net_profit_after_tax": known_net_profit,
        "margin": margin,
        "coverage": max(0.0, min(1.0, coverage)),
        "coverage_complete": revenue_complete,
        "missing_count": missing_count,
        "known_count": known_count,
        "total_count": total_count,
        "total_revenue": total_revenue,
        "revenue_complete": revenue_complete,
        "known_revenue": known_revenue,
        "known_revenue_complete": known_revenue_complete,
        "known_payout": known_payout,
        "known_payout_complete": known_payout_complete,
        "known_commission": known_commission,
        "known_commission_complete": known_commission_complete,
        "known_logistics": known_logistics,
        "known_logistics_complete": known_logistics_complete,
        "missing": missing,
    }

def calculate_business_profit(
    cost_summary: dict[str, Any],
    stats: dict[str, Any],
    settings: dict[str, Any],
    *,
    days: int = 30,
    uzum_expenses: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Apply tax, actual Uzum expenses and external seller expenses.

    The result deliberately keeps cost coverage visible: if some SKUs have no
    cost, net profit is an incomplete estimate and must not be presented as an
    accounting fact.
    """
    period_ratio = max(0.0, float(days)) / 30.0
    revenue_complete = bool(
        stats.get("revenue_complete", stats.get("revenue") is not None)
    )
    revenue = float(stats.get("revenue") or 0)
    tax_percent = max(0.0, min(100.0, float(settings.get("tax_percent") or 0)))
    coverage_complete = bool(
        revenue_complete
        and cost_summary.get(
            "coverage_complete",
            cost_summary.get("coverage") is not None,
        )
        and cost_summary.get("coverage") is not None
    )
    coverage: float | None = (
        max(0.0, min(1.0, float(cost_summary["coverage"])))
        if coverage_complete
        else None
    )
    missing_count = int(cost_summary.get("missing_count") or 0)
    cost_data_complete = bool(
        revenue_complete
        and coverage_complete
        and coverage is not None
        and (
            coverage >= 0.999
            or (revenue <= 0 and missing_count == 0)
        )
    )
    # When purchasePrice is incomplete, presenting tax for all revenue against
    # profit from only known-cost rows mixes two different bases.  Keep the
    # visible result internally consistent and expose the full-period tax
    # separately for audit.
    known_revenue = float(cost_summary.get("known_revenue") or 0)
    tax_basis_revenue: float | None = (
        revenue if cost_data_complete else known_revenue
        if revenue_complete
        else None
    )
    payout_complete = bool(stats.get("payout_complete", True))
    commission_complete = bool(stats.get("commission_complete", True))
    logistics_complete = bool(stats.get("logistics_complete", True))
    calculation_payout: float | None = (
        float(stats.get("payout_total") or 0)
        if cost_data_complete and payout_complete
        else float(cost_summary.get("known_payout") or 0)
        if (
            not cost_data_complete
            and bool(cost_summary.get("known_payout_complete"))
            and int(cost_summary.get("known_count") or 0) > 0
        )
        else None
    )
    calculation_commission: float | None = (
        float(stats.get("commission") or 0)
        if cost_data_complete and commission_complete
        else float(cost_summary.get("known_commission") or 0)
        if (
            not cost_data_complete
            and bool(cost_summary.get("known_commission_complete"))
            and int(cost_summary.get("known_count") or 0) > 0
        )
        else None
    )
    calculation_logistics: float | None = (
        float(stats.get("logistics") or 0)
        if cost_data_complete and logistics_complete
        else float(cost_summary.get("known_logistics") or 0)
        if (
            not cost_data_complete
            and bool(cost_summary.get("known_logistics_complete"))
            and int(cost_summary.get("known_count") or 0) > 0
        )
        else None
    )
    payout_bridge_complete = bool(
        calculation_payout is not None
        and calculation_commission is not None
        and calculation_logistics is not None
    )
    if (calculation_payout is not None and calculation_commission is not None
            and calculation_logistics is not None and tax_basis_revenue is not None):
        payout_residual = (
            tax_basis_revenue
            - float(calculation_payout)
            - float(calculation_commission)
            - float(calculation_logistics)
        )
        other_payout_deductions: float | None = max(0.0, payout_residual)
        payout_adjustment: float | None = max(0.0, -payout_residual)
    else:
        other_payout_deductions = None
        payout_adjustment = None
    tax_expense: float | None = (
        tax_basis_revenue * tax_percent / 100.0
        if tax_basis_revenue is not None
        else None
    )
    full_period_tax_expense: float | None = (
        revenue * tax_percent / 100.0 if revenue_complete else None
    )
    advertising = max(0.0, float(settings.get("advertising_monthly") or 0)) * period_ratio
    # Paid storage is loaded from the booked Uzum expense ledger below.  Keep
    # the legacy value only for transparency and never deduct it a second time.
    legacy_storage = max(0.0, float(settings.get("storage_monthly") or 0)) * period_ratio
    storage = 0.0
    other = max(0.0, float(settings.get("other_monthly") or 0)) * period_ratio
    expense_summary = dict(uzum_expenses or {})
    # Absence of an expense response is UNAVAILABLE, not proof of zero expense.
    uzum_expenses_available = bool(expense_summary.get("available", False))
    signed_expense_total = float(expense_summary.get("total") or 0)
    uzum_expense_deductions = float(
        expense_summary["deductions"]
        if expense_summary.get("deductions") is not None
        else max(0.0, signed_expense_total)
    )
    uzum_expense_refunds = float(
        expense_summary["refunds"]
        if expense_summary.get("refunds") is not None
        else max(0.0, -signed_expense_total)
    )
    uzum_expense_total = uzum_expense_deductions - uzum_expense_refunds
    cost_total = float(cost_summary.get("cost_total") or 0)
    # A whole-period accounting result is valid only when its coverage is
    # whole-period too. Subtracting all daily expenses from a known-SKU subset
    # creates an internally inconsistent, misleading number.
    result_available = bool(
        cost_data_complete
        and revenue_complete
        and payout_complete
        and calculation_payout is not None
        and uzum_expenses_available
    )
    known_profit: float | None = (
        float(calculation_payout) - cost_total
        if result_available and calculation_payout is not None
        else None
    )
    external_expense_total = advertising + storage + other
    net_profit: float | None = (
        float(known_profit)
        - float(tax_expense)
        - uzum_expense_deductions
        + uzum_expense_refunds
        - external_expense_total
        if known_profit is not None and tax_expense is not None
        else None
    )
    return {
        "days": int(days),
        "revenue": revenue if revenue_complete else None,
        "revenue_complete": revenue_complete,
        "commission": (
            float(stats.get("commission") or 0) if commission_complete else None
        ),
        "logistics": (
            float(stats.get("logistics") or 0) if logistics_complete else None
        ),
        "payout_total": (
            float(stats.get("payout_total") or 0) if payout_complete else None
        ),
        "calculation_revenue": tax_basis_revenue,
        "calculation_payout": calculation_payout,
        "calculation_commission": calculation_commission,
        "calculation_logistics": calculation_logistics,
        "other_payout_deductions": other_payout_deductions,
        "payout_adjustment": payout_adjustment,
        "cost_total": cost_total,
        "known_profit": known_profit,
        "tax_expense": tax_expense,
        "tax_percent": tax_percent,
        "full_period_tax_expense": full_period_tax_expense,
        "tax_basis_revenue": tax_basis_revenue,
        "uzum_expense_total": uzum_expense_total,
        "uzum_expense_deductions": uzum_expense_deductions,
        "uzum_expense_refunds": uzum_expense_refunds,
        "uzum_storage_expense": float(expense_summary.get("storage") or 0),
        "uzum_advertising_expense": float(expense_summary.get("advertising") or 0),
        "uzum_penalty_expense": float(expense_summary.get("penalty") or 0),
        "uzum_other_expense": float(expense_summary.get("other") or 0),
        "uzum_order_charge_already_in_payout": float(
            expense_summary.get("order_charge") or 0
        ),
        "uzum_expenses_available": uzum_expenses_available,
        "advertising_expense": advertising,
        "storage_expense": storage,
        "legacy_storage_expense_ignored": legacy_storage,
        "other_expense": other,
        "external_expense_total": external_expense_total,
        "operating_expenses": (
            float(tax_expense)
            + uzum_expense_total
            + advertising
            + storage
            + other
            if tax_expense is not None
            else None
        ),
        "net_profit": net_profit,
        "net_margin": (
            float(net_profit) / revenue * 100.0
            if net_profit is not None and revenue > 0
            else None
        ),
        "coverage": coverage,
        "coverage_complete": coverage_complete,
        "complete": result_available,
        "result_available": result_available,
        "payout_complete": payout_complete,
        "commission_complete": commission_complete,
        "logistics_complete": logistics_complete,
        "payout_bridge_complete": payout_bridge_complete,
        "missing_count": missing_count,
    }

def _format_profit_bridge_lines(
    business: dict[str, Any],
    *,
    lang: str = "ru",
) -> list[str]:
    """Return one reconciled, human-readable path from revenue to result."""
    uz = normalize_lang(lang) == "uz"
    complete = bool(business.get("complete"))
    unavailable = "vaqtincha mavjud emas" if uz else "временно недоступно"

    def money(field: str) -> str:
        value = business.get(field)
        return unavailable if value is None else _format_money(float(value), lang=lang)

    if not bool(
        business.get(
            "result_available",
            business.get("net_profit") is not None,
        )
    ):
        return [
            "🧮 <b>Natija</b>" if uz else "🧮 <b>Финансовый результат</b>",
            (
                "⚠️ Ma’lumotlar vaqtincha mavjud emas: to‘liq "
                "purchasePrice, to‘lov yoki xarajatlar tasdiqlanmagan."
                if uz
                else "⚠️ Данные временно недоступны: не подтверждён полный "
                "набор purchasePrice, выплаты или расходов."
            ),
        ]

    result_label = (
        "Sof foyda"
        if uz and complete
        else "Ma’lum ma’lumotlar bo‘yicha natija"
        if uz
        else "Чистая прибыль"
        if complete
        else "Результат по известным данным"
    )
    lines = [
        "🧮 <b>Natija qanday hisoblandi</b>" if uz else "🧮 <b>Как получился результат</b>",
        f"1. Tushum: <b>{money('calculation_revenue')}</b>"
        if uz
        else f"1. Выручка: <b>{money('calculation_revenue')}</b>",
        f"2. − Uzum komissiyasi: <b>{money('calculation_commission')}</b>"
        if uz
        else f"2. − Комиссия Uzum: <b>{money('calculation_commission')}</b>",
        f"3. − Logistika: <b>{money('calculation_logistics')}</b>"
        if uz
        else f"3. − Логистика: <b>{money('calculation_logistics')}</b>",
    ]
    payout_adjustment_raw = business.get("payout_adjustment")
    lines.append(
        f"4. − To‘lov ichidagi boshqa ushlanmalar: <b>{money('other_payout_deductions')}</b>"
        if uz
        else f"4. − Другие удержания внутри выплаты: <b>{money('other_payout_deductions')}</b>"
    )
    if payout_adjustment_raw is not None and float(payout_adjustment_raw) > 0.5:
        lines.append(
            f"4a. + Uzum to‘lov tuzatishi: <b>{money('payout_adjustment')}</b>"
            if uz
            else f"4а. + Корректировка выплаты Uzum: <b>{money('payout_adjustment')}</b>"
        )
    uzum_breakdown_values = (
        float(business.get("uzum_storage_expense") or 0),
        float(business.get("uzum_advertising_expense") or 0),
        float(business.get("uzum_penalty_expense") or 0),
        float(business.get("uzum_other_expense") or 0),
    )
    uzum_breakdown = (
        f"   ↳ saqlash: {_format_money(uzum_breakdown_values[0], lang=lang)} · reklama: {_format_money(uzum_breakdown_values[1], lang=lang)} · "
        f"jarima: {_format_money(uzum_breakdown_values[2], lang=lang)} · boshqa: {_format_money(uzum_breakdown_values[3], lang=lang)}"
        if uz
        else f"   ↳ хранение: {_format_money(uzum_breakdown_values[0], lang=lang)} · реклама: {_format_money(uzum_breakdown_values[1], lang=lang)} · "
        f"штрафы: {_format_money(uzum_breakdown_values[2], lang=lang)} · прочее: {_format_money(uzum_breakdown_values[3], lang=lang)}"
    )
    lines.extend(
        [
            f"= To‘lovga: <b>{money('calculation_payout')}</b>"
            if uz
            else f"= К выплате: <b>{money('calculation_payout')}</b>",
            f"5. − Tannarx: <b>{money('cost_total')}</b>"
            if uz
            else f"5. − Себестоимость: <b>{money('cost_total')}</b>",
            f"= Soliqdan oldingi foyda: <b>{money('known_profit')}</b>"
            if uz
            else f"= Прибыль до налога: <b>{money('known_profit')}</b>",
            f"6. − Soliq ({float(business.get('tax_percent') or 0):g}%): <b>{money('tax_expense')}</b>"
            if uz
            else f"6. − Налог ({float(business.get('tax_percent') or 0):g}%): <b>{money('tax_expense')}</b>",
            f"7. − Uzum qo‘shimcha xarajatlari: <b>{money('uzum_expense_deductions')}</b>"
            if uz
            else f"7. − Доп. расходы Uzum: <b>{money('uzum_expense_deductions')}</b>",
            *([uzum_breakdown] if any(abs(value) > 0.001 for value in uzum_breakdown_values) else []),
            f"8. + Uzum qaytargan mablag‘: <b>{money('uzum_expense_refunds')}</b>"
            if uz
            else f"8. + Возвраты от Uzum: <b>{money('uzum_expense_refunds')}</b>",
            f"9. − Tashqi xarajatlar: <b>{money('external_expense_total')}</b>"
            if uz
            else f"9. − Внешние расходы: <b>{money('external_expense_total')}</b>",
            f"<b>= {result_label}: {money('net_profit')}</b>",
        ]
    )
    lines.append(
        "<i>Komissiya va logistika «to‘lovga» summasida allaqachon hisobga olingan va ikkinchi marta ayrilmaydi.</i>"
        if uz
        else "<i>Комиссия и логистика уже учтены в «к выплате» и второй раз не вычитаются.</i>"
    )
    return lines
