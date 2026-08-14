from __future__ import annotations

import asyncio
import unittest

import loss_history


class R67CompensationPricingTests(unittest.TestCase):
    def test_market_plus_control_prices_are_net_of_commission(self) -> None:
        rows = {
            "a": {
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "INVOICE_SHORTFALL"],
                "price": 2_500_000,
                "commission": 10,
            },
            "b": {
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "INVOICE_SHORTFALL"],
                "price": 555_000,
                "commission": 15,
            },
            "c": {
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO", "INVOICE_SHORTFALL"],
                "price": 999_000,
                "commission": 15,
            },
        }

        loss_history._apply_compensation_pricing(rows)

        self.assertEqual(rows["a"]["price"], 2_250_000)
        self.assertEqual(rows["b"]["price"], 471_750)
        self.assertEqual(rows["c"]["price"], 849_150)
        self.assertEqual(rows["a"]["sale_price"], 2_500_000)

    def test_official_missing_row_is_not_repriced_by_r67(self) -> None:
        rows = {
            "official": {
                "missing_source": "manager_cabinet",
                "source_filters": ["CABINET_ALL", "INVOICE_SHORTFALL"],
                "price": 1_000_000,
                "commission": 20,
            }
        }

        loss_history._apply_compensation_pricing(rows)

        self.assertEqual(rows["official"]["price"], 1_000_000)
        self.assertNotIn("compensation_per_unit", rows["official"])

    def test_clear_history_cache_also_clears_r67_invoice_cache(self) -> None:
        cache = loss_history._r67_invoice_shortfall._CACHE
        locks = loss_history._r67_invoice_shortfall._LOCKS
        key = ("client", "manager", 41000, 100, "ru")
        cache[key] = (0.0, object())
        locks[key] = asyncio.Lock()

        loss_history.clear_history_cache()

        self.assertEqual(cache, {})
        self.assertEqual(locks, {})


if __name__ == "__main__":
    unittest.main()
