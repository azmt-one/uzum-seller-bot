from __future__ import annotations

"""Pure helpers for honest period-over-period business comparisons.

The Telegram layer supplies already reconciled business-profit dictionaries.
This module never guesses missing values: a metric is unavailable when the
current or comparison period is incomplete.
"""

import math
from typing import Any


_EPSILON = 1e-6


def _finite_number(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _share(value: float | None, revenue: float | None) -> float | None:
    if value is None or revenue is None:
        return None
    if abs(revenue) <= _EPSILON:
        return 0.0 if abs(value) <= _EPSILON else None
    return value / revenue * 100.0


def normalize_business_snapshot(raw: dict[str, Any] | None) -> dict[str, Any]:
    """Return one comparable snapshot without turning unavailable data into 0."""

    source = dict(raw or {})
    scope_complete = bool(source.get("shop_scope_complete", True))
    revenue_complete = bool(
        source.get("revenue_complete", source.get("revenue") is not None)
    )
    revenue = (
        _finite_number(source.get("revenue"))
        if scope_complete and revenue_complete
        else None
    )

    result_complete = bool(
        scope_complete
        and source.get(
            "result_available",
            source.get("complete", False),
        )
    )
    component_keys = (
        "calculation_commission",
        "calculation_logistics",
        "other_payout_deductions",
        "payout_adjustment",
        "uzum_expense_deductions",
        "uzum_expense_refunds",
        "cost_total",
        "tax_expense",
        "external_expense_total",
        "net_profit",
    )
    components = {
        key: _finite_number(source.get(key)) if result_complete else None
        for key in component_keys
    }
    component_values = {
        key: value
        for key, value in components.items()
        if value is not None
    }
    if result_complete and any(value is None for value in components.values()):
        result_complete = False
        components = {key: None for key in component_keys}

    marketplace_expenses: float | None = None
    total_expenses: float | None = None
    net_profit: float | None = None
    reconciliation_gap: float | None = None
    reconciliation_valid = True
    if result_complete:
        marketplace_expenses = (
            component_values["calculation_commission"]
            + component_values["calculation_logistics"]
            + component_values["other_payout_deductions"]
            - component_values["payout_adjustment"]
            + component_values["uzum_expense_deductions"]
            - component_values["uzum_expense_refunds"]
        )
        total_expenses = (
            marketplace_expenses
            + component_values["cost_total"]
            + component_values["tax_expense"]
            + component_values["external_expense_total"]
        )
        net_profit = component_values["net_profit"]
        if revenue is not None:
            reconciliation_gap = revenue - total_expenses - net_profit
            reconciliation_valid = abs(reconciliation_gap) <= max(
                1.0,
                abs(revenue) * 1e-8,
            )
        if not reconciliation_valid:
            marketplace_expenses = None
            total_expenses = None
            net_profit = None
            result_complete = False

    return {
        "revenue": revenue,
        "marketplace_expenses": marketplace_expenses,
        "total_expenses": total_expenses,
        "net_profit": net_profit,
        "marketplace_expense_share": _share(marketplace_expenses, revenue),
        "total_expense_share": _share(total_expenses, revenue),
        "net_margin": _share(net_profit, revenue),
        "components": components,
        "reconciliation_gap": reconciliation_gap,
        "reconciliation_valid": reconciliation_valid,
        "scope_complete": scope_complete,
        "revenue_complete": revenue is not None,
        "result_complete": result_complete,
        "missing_count": int(source.get("missing_count") or 0),
        "failed_shops": int(source.get("failed_shops") or 0),
    }


def compare_values(current: Any, previous: Any) -> dict[str, Any]:
    """Compare two money values and handle a zero base without fake +100%."""

    current_number = _finite_number(current)
    previous_number = _finite_number(previous)
    if current_number is None or previous_number is None:
        return {
            "state": "unavailable",
            "current": current_number,
            "previous": previous_number,
            "delta": None,
            "rate": None,
        }

    delta = current_number - previous_number
    if abs(previous_number) <= _EPSILON:
        if abs(current_number) <= _EPSILON:
            state = "flat"
            rate = 0.0
        else:
            state = "new"
            rate = None
    else:
        rate = delta / abs(previous_number)
        state = "up" if delta > _EPSILON else "down" if delta < -_EPSILON else "flat"
    return {
        "state": state,
        "current": current_number,
        "previous": previous_number,
        "delta": delta,
        "rate": rate,
    }


def compare_points(current: Any, previous: Any) -> dict[str, Any]:
    """Compare percentages as percentage points, not relative growth."""

    current_number = _finite_number(current)
    previous_number = _finite_number(previous)
    if current_number is None or previous_number is None:
        return {
            "state": "unavailable",
            "current": current_number,
            "previous": previous_number,
            "delta": None,
        }
    delta = current_number - previous_number
    return {
        "state": "up" if delta > _EPSILON else "down" if delta < -_EPSILON else "flat",
        "current": current_number,
        "previous": previous_number,
        "delta": delta,
    }


def build_business_dynamics(
    current: dict[str, Any] | None,
    previous: dict[str, Any] | None,
) -> dict[str, Any]:
    """Build all comparisons and concise management warnings."""

    current_snapshot = normalize_business_snapshot(current)
    previous_snapshot = normalize_business_snapshot(previous)
    comparisons = {
        key: compare_values(current_snapshot.get(key), previous_snapshot.get(key))
        for key in (
            "revenue",
            "marketplace_expenses",
            "total_expenses",
            "net_profit",
        )
    }
    point_comparisons = {
        key: compare_points(current_snapshot.get(key), previous_snapshot.get(key))
        for key in (
            "marketplace_expense_share",
            "total_expense_share",
            "net_margin",
        )
    }

    alerts: list[dict[str, Any]] = []
    revenue_rate = comparisons["revenue"].get("rate")
    expense_rate = comparisons["total_expenses"].get("rate")
    if revenue_rate is not None and expense_rate is not None:
        outpace = float(expense_rate) - float(revenue_rate)
        if outpace >= 0.05:
            alerts.append({"kind": "expenses_outpace_revenue", "value": outpace * 100.0})

    share_delta = point_comparisons["total_expense_share"].get("delta")
    if share_delta is not None and float(share_delta) >= 1.0:
        alerts.append({"kind": "expense_share_up", "value": float(share_delta)})

    if current_snapshot.get("net_profit") is not None and float(current_snapshot["net_profit"]) < 0:
        alerts.append({"kind": "negative_profit", "value": float(current_snapshot["net_profit"])})

    gap = current_snapshot.get("reconciliation_gap")
    if gap is not None and abs(float(gap)) > 1.0:
        alerts.append({"kind": "reconciliation_gap", "value": float(gap)})

    return {
        "current": current_snapshot,
        "previous": previous_snapshot,
        "comparisons": comparisons,
        "point_comparisons": point_comparisons,
        "alerts": alerts,
        "comparison_complete": bool(
            comparisons["revenue"]["state"] != "unavailable"
            and comparisons["marketplace_expenses"]["state"] != "unavailable"
        ),
    }


__all__ = [
    "build_business_dynamics",
    "compare_points",
    "compare_values",
    "normalize_business_snapshot",
]
