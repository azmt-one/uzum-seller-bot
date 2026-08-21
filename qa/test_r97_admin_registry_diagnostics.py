from __future__ import annotations

import unittest

import admin_loss_diagnostics as diagnostics


class R97AdminRegistryDiagnosticTests(unittest.TestCase):
    def test_admin_text_exposes_registry_blockers_without_changing_verdict(self) -> None:
        status = {
            "missing_source": "unavailable",
            "missing_data_available": False,
            "history_r97_registry_mode": "shadow_only_no_publication",
            "history_r97_registry_shadow_ok": True,
            "history_r97_registry_exact_ready": False,
            "history_r97_registry_scan_state": "DATA_INCOMPLETE",
            "history_r97_registry_events": 123,
            "history_r97_registry_known_skus": 45,
            "history_r97_registry_confirmed_skus": 0,
            "history_r97_registry_confirmed_units": 0,
            "history_r97_registry_source_status": {
                "fbo_supplies": True,
                "sales": True,
                "returns": True,
                "defects_writeoffs": False,
                "compensations": False,
                "stock": True,
            },
            "history_r97_registry_block_reason": (
                "SOURCE_INCOMPLETE:compensations,defects_writeoffs"
            ),
            "history_r97_source_profile": {
                "finance": {
                    "field_paths": [
                        "id",
                        "operationType",
                        "finance",
                        "finance.compensation",
                        "finance.compensation.quantity",
                    ],
                    "enum_counts": {
                        "operationType": {"COMPENSATION": 3},
                        "status": {"COMPLETED": 5},
                    },
                },
                "returns": {
                    "field_paths": ["id", "type", "items", "items.skuId"],
                    "enum_counts": {"type": {"RETURN": 2}},
                },
            },
        }
        text = diagnostics.build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            owner_id=1,
            owner_label="QA",
            lost_skus=0,
            lost_units=0,
            merged_rows=0,
            status=status,
            unavailable_filters=[],
            elapsed_seconds=1.0,
        )

        self.assertIn("Точный реестр потерь недоступен", text)
        self.assertIn("R97 strict loss registry (shadow)", text)
        self.assertIn("123 events", text)
        self.assertIn("45 SKU", text)
        self.assertIn("writeoffs=missing", text)
        self.assertIn("compensations=missing", text)
        self.assertIn("SOURCE_INCOMPLETE:compensations,defects_writeoffs", text)
        self.assertIn("Market Plus: diagnostic comparison only", text)
        self.assertIn("R97 source contract probe", text)
        self.assertIn("finance.compensation.quantity", text)
        self.assertIn("operationType=COMPENSATION", text)
        self.assertIn("items.skuId", text)

    def test_manager_route_is_visible_even_when_shadow_was_not_reached(self) -> None:
        status = {
            "missing_source": "unavailable",
            "missing_data_available": False,
            "history_error": "r80_source:fbs:FBS:CREATED:CabinetApiError:400",
            "history_manager_contract_version": 97,
            "history_manager_fbs_contract": (
                "manager_fbs_v2_scheme_status_single_place_fallback"
            ),
            "history_manager_fbs_hook_active": True,
        }
        text = diagnostics.build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            owner_id=1,
            owner_label="QA",
            lost_skus=0,
            lost_units=0,
            merged_rows=0,
            status=status,
            unavailable_filters=["MANAGER_HISTORY_INCOMPLETE"],
            elapsed_seconds=1.0,
        )

        self.assertIn("R97 manager runtime route", text)
        self.assertIn("Manager FBS contract: <code>v97</code>", text)
        self.assertIn("Manager FBS hook active: ✅ да", text)
        self.assertIn("single_place_fallback", text)
        self.assertIn("not reached", text)
        self.assertNotIn("R97 strict loss registry (shadow)", text)

    def test_r100_text_states_that_fbs_and_dbs_are_not_used_for_losses(self) -> None:
        status = {
            "missing_source": "historical_fbo_reconciliation",
            "missing_data_available": False,
            "history_fbo_only_loss_scope": True,
            "history_manager_fbo_only": True,
            "history_manager_contract_version": 100,
            "history_manager_loss_contract": (
                "manager_strict_fbo_only_no_fbs_dbs_order_dependency"
            ),
            "history_manager_fbs_hook_active": True,
            "history_fbs_dbs_order_requests": 0,
            "history_finance_non_fbo_ignored_rows": 3,
            "history_finance_explicit_fbo_rows": 5,
            "history_finance_unknown_scheme_rows": 2,
        }
        text = diagnostics.build_admin_loss_diagnostic_text(
            shop_id=41000,
            shop_title="ZAKAZ.UZ",
            owner_id=1,
            owner_label="QA",
            lost_skus=1,
            lost_units=1,
            merged_rows=1,
            status=status,
            unavailable_filters=[],
            elapsed_seconds=1.0,
        )

        self.assertIn("R100 — FBO-only контур потерь", text)
        self.assertIn("FBS/DBS: <b>не запрашиваются", text)
        self.assertIn("FBS/DBS order API: <b>0</b>", text)
        self.assertIn("FBS/DBS строки исключены: <b>3</b>", text)
        self.assertIn("подтверждённые FBO: <b>5</b>", text)
        self.assertIn("без указанной схемы: <b>2</b>", text)
        self.assertIn("R100 manager runtime route", text)
        self.assertIn("Loss contract: <code>v100</code>", text)
        self.assertIn("manager_strict_fbo_only", text)
        self.assertNotIn("Manager FBS contract: <code>v100</code>", text)


if __name__ == "__main__":
    unittest.main()
