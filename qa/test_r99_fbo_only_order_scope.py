from __future__ import annotations

import unittest
from pathlib import Path
from unittest.mock import patch

from loss_history import r96_manager_fbs_contract as r96
from loss_history import r99_fbo_only_order_scope as r99


class R99FboOnlyOrderScopeTests(unittest.TestCase):
    def setUp(self) -> None:
        self.original_statuses = r96.DOCUMENTED_FBS_STATUSES
        self.original_history_statuses = r96.ManagerLossFbsClient.history_fbs_statuses
        self.original_policy = r96.POLICY_VERSION
        self.original_mode = r96.SOURCE_MODE

    def tearDown(self) -> None:
        r96.DOCUMENTED_FBS_STATUSES = self.original_statuses
        r96.ManagerLossFbsClient.history_fbs_statuses = self.original_history_statuses
        r96.POLICY_VERSION = self.original_policy
        r96.SOURCE_MODE = self.original_mode
        r96.install_manager_fbs_contract()

    def test_bulk_accounting_scopes_are_only_completed_fbs_and_dbs(self) -> None:
        with patch.object(r99._r75, "clear_cache") as clear_cache:
            r99.install_fbo_only_order_scope()

        self.assertEqual(
            r99.accounting_scopes(),
            (("DBS", "COMPLETED"), ("FBS", "COMPLETED")),
        )
        self.assertEqual(tuple(r96.DOCUMENTED_FBS_STATUSES), ("COMPLETED",))
        self.assertEqual(
            tuple(r96.ManagerLossFbsClient.history_fbs_statuses),
            ("COMPLETED",),
        )
        clear_cache.assert_called_once_with()

    def test_documented_non_completed_status_still_validates_for_point_checks(self) -> None:
        with patch.object(r99._r75, "clear_cache"):
            r99.install_fbo_only_order_scope()

        self.assertEqual(
            r96._single_status(status="PENDING_CANCELLATION", statuses=None),
            "PENDING_CANCELLATION",
        )
        self.assertEqual(
            r96._single_status(status="CREATED", statuses=None),
            "CREATED",
        )

    def test_unknown_status_still_fails_closed(self) -> None:
        with patch.object(r99._r75, "clear_cache"):
            r99.install_fbo_only_order_scope()

        with self.assertRaisesRegex(ValueError, "status_not_documented"):
            r96._single_status(status="NOT_A_REAL_STATUS", statuses=None)

    def test_r99_scope_does_not_change_shared_cabinet(self) -> None:
        # The R99 module must remain a manager-loss policy layer only.
        source = Path(r99.__file__).read_text(encoding="utf-8")
        self.assertNotIn("import uzum_cabinet", source)
        self.assertNotIn("UzumCabinetClient", source)
        self.assertIn("Shared cabinet", source)


if __name__ == "__main__":
    unittest.main()
