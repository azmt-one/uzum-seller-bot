from __future__ import annotations

import unittest

from app.business_dynamics import (
    build_business_dynamics,
    compare_values,
    normalize_business_snapshot,
)


def snapshot(
    *,
    revenue: float,
    commission: float,
    logistics: float,
    other_deductions: float,
    payout_adjustment: float,
    uzum_deductions: float,
    uzum_refunds: float,
    cost: float,
    tax: float,
    external: float,
    profit: float,
) -> dict[str, object]:
    return {
        "shop_scope_complete": True,
        "revenue_complete": True,
        "result_available": True,
        "complete": True,
        "revenue": revenue,
        "calculation_commission": commission,
        "calculation_logistics": logistics,
        "other_payout_deductions": other_deductions,
        "payout_adjustment": payout_adjustment,
        "uzum_expense_deductions": uzum_deductions,
        "uzum_expense_refunds": uzum_refunds,
        "cost_total": cost,
        "tax_expense": tax,
        "external_expense_total": external,
        "net_profit": profit,
    }


class BusinessDynamicsTests(unittest.TestCase):
    def test_snapshot_counts_each_expense_once(self) -> None:
        raw = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            payout_adjustment=10,
            uzum_deductions=30,
            uzum_refunds=5,
            cost=400,
            tax=40,
            external=25,
            profit=350,
        )

        result = normalize_business_snapshot(raw)

        self.assertEqual(result["marketplace_expenses"], 185)
        self.assertEqual(result["total_expenses"], 650)
        self.assertEqual(result["net_profit"], 350)
        self.assertAlmostEqual(result["marketplace_expense_share"], 18.5)
        self.assertAlmostEqual(result["total_expense_share"], 65.0)
        self.assertAlmostEqual(result["net_margin"], 35.0)
        self.assertAlmostEqual(result["reconciliation_gap"], 0.0)

    def test_period_comparison_uses_percent_and_percentage_points(self) -> None:
        current = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            payout_adjustment=10,
            uzum_deductions=30,
            uzum_refunds=5,
            cost=400,
            tax=40,
            external=25,
            profit=350,
        )
        previous = snapshot(
            revenue=800,
            commission=80,
            logistics=40,
            other_deductions=10,
            payout_adjustment=0,
            uzum_deductions=30,
            uzum_refunds=0,
            cost=280,
            tax=32,
            external=28,
            profit=300,
        )

        result = build_business_dynamics(current, previous)

        self.assertAlmostEqual(result["comparisons"]["revenue"]["rate"], 0.25)
        self.assertAlmostEqual(
            result["point_comparisons"]["marketplace_expense_share"]["delta"],
            -1.5,
        )
        self.assertTrue(result["comparison_complete"])

    def test_zero_previous_period_is_new_not_fake_one_hundred_percent(self) -> None:
        result = compare_values(500, 0)

        self.assertEqual(result["state"], "new")
        self.assertEqual(result["delta"], 500)
        self.assertIsNone(result["rate"])

    def test_incomplete_shop_scope_never_becomes_partial_total(self) -> None:
        raw = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            payout_adjustment=0,
            uzum_deductions=30,
            uzum_refunds=0,
            cost=400,
            tax=40,
            external=10,
            profit=350,
        )
        raw["shop_scope_complete"] = False

        result = normalize_business_snapshot(raw)

        self.assertIsNone(result["revenue"])
        self.assertIsNone(result["marketplace_expenses"])
        self.assertIsNone(result["net_profit"])
        self.assertFalse(result["result_complete"])

    def test_warns_when_expenses_outpace_turnover(self) -> None:
        current = snapshot(
            revenue=1_100,
            commission=130,
            logistics=65,
            other_deductions=25,
            payout_adjustment=0,
            uzum_deductions=40,
            uzum_refunds=0,
            cost=450,
            tax=40,
            external=40,
            profit=310,
        )
        previous = snapshot(
            revenue=1_000,
            commission=100,
            logistics=50,
            other_deductions=20,
            payout_adjustment=0,
            uzum_deductions=30,
            uzum_refunds=0,
            cost=400,
            tax=40,
            external=20,
            profit=340,
        )

        result = build_business_dynamics(current, previous)
        kinds = {item["kind"] for item in result["alerts"]}

        self.assertIn("expenses_outpace_revenue", kinds)
        self.assertIn("expense_share_up", kinds)


if __name__ == "__main__":
    unittest.main()
