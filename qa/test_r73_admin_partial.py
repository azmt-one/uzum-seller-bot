from __future__ import annotations

import unittest

from admin_loss_diagnostics import loss_diagnostic_verdict
from loss_history.r73_runtime import PARTIAL_FILTER


class R73AdminPartialTests(unittest.TestCase):
    @staticmethod
    def status() -> dict[str, object]:
        return {
            "missing_data_available": True,
            "missing_source": "historical_fbo_reconciliation",
            "history_model_supported": True,
            "history_sources_loaded": True,
            # In R73 partial mode this means every emitted positive row is
            # verified; zero_authoritative remains false because the set is
            # incomplete.
            "history_authoritative": True,
            "history_zero_authoritative": False,
            "history_formula_version": 15,
            "history_r73_partial_verified": True,
            "history_scope_complete": False,
            "truncated_filters": [],
        }

    def test_verified_positive_rows_are_shown_as_partial_warning(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=12,
            status=self.status(),
            unavailable_filters=[PARTIAL_FILTER],
        )

        self.assertEqual(verdict[0], "warning")
        self.assertIn("Потери найдены", verdict[1])
        self.assertIn("частично", verdict[1])

    def test_partial_history_can_never_claim_zero_loss(self) -> None:
        verdict = loss_diagnostic_verdict(
            lost_skus=0,
            status=self.status(),
            unavailable_filters=[PARTIAL_FILTER],
        )

        self.assertEqual(verdict[0], "failure")
        self.assertIn("нулевой результат не сформирован", verdict[1])


if __name__ == "__main__":
    unittest.main()
