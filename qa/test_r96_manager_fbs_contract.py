from __future__ import annotations

import unittest
from urllib.parse import parse_qs, urlsplit
from unittest.mock import AsyncMock, patch

import admin_loss_diagnostics as diagnostics
from loss_history import r96_manager_fbs_contract as r96


class FakeManagerCabinet:
    history_source_kind = "manager_cabinet"
    access_token = "qa-token"
    language = "ru"

    def __init__(self) -> None:
        self.calls: list[tuple[str, str, object, object, object]] = []

    async def request(
        self,
        method: str,
        path: str,
        payload=None,
        *,
        audit_shop_id=None,
        accept_language=None,
        **kwargs,
    ):
        del kwargs
        self.calls.append(
            (method, path, payload, audit_shop_id, accept_language)
        )
        return {"payload": {"orders": [], "totalElements": 0, "totalPages": 0}}


class ManagerFbsContractTests(unittest.IsolatedAsyncioTestCase):
    async def test_exact_v2_contract_has_required_scheme_status_and_no_places(self) -> None:
        cabinet = FakeManagerCabinet()
        proxy = r96.ManagerLossFbsClient(cabinet)

        await proxy.get_fbs_orders(
            41000,
            page=2,
            size=50,
            scheme="FBS",
            status="COMPLETED",
        )

        self.assertEqual(len(cabinet.calls), 1)
        method, path, payload, audit_shop_id, language = cabinet.calls[0]
        self.assertEqual(method, "GET")
        self.assertIsNone(payload)
        self.assertEqual(audit_shop_id, 41000)
        self.assertEqual(language, "ru")
        parsed = urlsplit(path)
        self.assertEqual(parsed.path, "/seller/fbs/v2/orders")
        query = parse_qs(parsed.query)
        self.assertEqual(query["page"], ["2"])
        self.assertEqual(query["size"], ["50"])
        self.assertEqual(query["shopIds"], ["41000"])
        self.assertEqual(query["scheme"], ["FBS"])
        self.assertEqual(query["statuses"], ["COMPLETED"])
        self.assertEqual(query["sortBy"], ["CREATED_DATE"])
        self.assertEqual(query["sortOrder"], ["DESC"])
        self.assertNotIn("places", query)
        self.assertNotIn("shopId", query)

    async def test_optional_place_must_be_one_documented_value(self) -> None:
        cabinet = FakeManagerCabinet()
        proxy = r96.ManagerLossFbsClient(cabinet)

        await proxy.get_fbs_orders(
            41000,
            scheme="DBS",
            status="CREATED",
            places="DROP_OFF",
        )
        query = parse_qs(urlsplit(cabinet.calls[0][1]).query)
        self.assertEqual(query["places"], ["DROP_OFF"])

        with self.assertRaisesRegex(ValueError, "compound_places_forbidden"):
            await proxy.get_fbs_orders(
                41000,
                scheme="DBS",
                status="CREATED",
                places=("STOCK", "DROP_OFF"),
            )

    async def test_scheme_and_status_are_fail_closed(self) -> None:
        proxy = r96.ManagerLossFbsClient(FakeManagerCabinet())
        with self.assertRaisesRegex(ValueError, "scheme_required"):
            await proxy.get_fbs_orders(41000, status="COMPLETED", scheme=None)
        with self.assertRaisesRegex(ValueError, "status_not_documented"):
            await proxy.get_fbs_orders(41000, status="MADE_UP", scheme="FBS")

    def test_full_documented_status_scope_is_used(self) -> None:
        self.assertEqual(
            r96.DOCUMENTED_FBS_STATUSES,
            (
                "CREATED",
                "PACKING",
                "PENDING_DELIVERY",
                "DELIVERING",
                "DELIVERED",
                "ACCEPTED_AT_DP",
                "DELIVERED_TO_CUSTOMER_DELIVERY_POINT",
                "COMPLETED",
                "CANCELED",
                "PENDING_CANCELLATION",
                "RETURNED",
            ),
        )
        proxy = r96.ManagerLossFbsClient(FakeManagerCabinet())
        self.assertEqual(proxy.history_fbs_statuses, r96.DOCUMENTED_FBS_STATUSES)

    def test_install_repairs_a_clobbered_runtime_hook(self) -> None:
        r96._r79._load_manager_auxiliary_snapshot = object()
        self.assertFalse(r96.manager_fbs_hook_active())

        r96.install_manager_fbs_contract()

        self.assertTrue(r96.manager_fbs_hook_active())
        self.assertIs(
            r96._r79._load_manager_auxiliary_snapshot,
            r96.load_manager_auxiliary_snapshot,
        )


class ManagerDiagnosticRoutingTests(unittest.IsolatedAsyncioTestCase):
    async def test_manager_route_only_overrides_history_merge_dependency(self) -> None:
        observed: dict[str, object] = {}
        runtime = {
            "sentinel": object(),
            "merge_historical_fbo_report": object(),
        }

        async def original_run(
            received_runtime,
            message,
            *,
            actor_id,
            shop_id,
            requested_owner_id=None,
            source_mode="hybrid",
        ):
            del message, requested_owner_id
            observed["runtime"] = received_runtime
            observed["actor_id"] = actor_id
            observed["shop_id"] = shop_id
            observed["source_mode"] = source_mode

        with patch(
            "admin_loss_diagnostics._ORIGINAL_RUN",
            new=original_run,
        ):
            await diagnostics._run(
                runtime,
                object(),
                actor_id=1,
                shop_id=41000,
                source_mode="manager",
            )

        received = observed["runtime"]
        self.assertIsNot(received, runtime)
        self.assertIs(received["sentinel"], runtime["sentinel"])
        self.assertIs(
            received["merge_historical_fbo_report"],
            r96.merge_manager_historical_fbo_report,
        )
        self.assertIsNot(
            runtime["merge_historical_fbo_report"],
            r96.merge_manager_historical_fbo_report,
        )
        self.assertEqual(observed["source_mode"], "manager")

    async def test_hybrid_route_is_not_overridden(self) -> None:
        runtime = {"merge_historical_fbo_report": object()}
        observed: list[object] = []

        async def original_run(received_runtime, *args, **kwargs):
            del args, kwargs
            observed.append(received_runtime)

        with patch(
            "admin_loss_diagnostics._ORIGINAL_RUN",
            new=original_run,
        ):
            await diagnostics._run(
                runtime,
                object(),
                actor_id=1,
                shop_id=41000,
                source_mode="hybrid",
            )

        self.assertEqual(observed, [runtime])

    async def test_manager_merge_reasserts_hook_and_sets_markers_before_source_read(self) -> None:
        scan_status: dict[str, object] = {}
        observed: dict[str, object] = {}
        r96._r79._load_manager_auxiliary_snapshot = object()

        async def fake_merge_flow(*args, **kwargs):
            del args, kwargs
            observed["hook_active"] = r96.manager_fbs_hook_active()
            observed["contract_version"] = scan_status.get(
                "history_manager_contract_version"
            )
            observed["contract"] = scan_status.get("history_manager_fbs_contract")
            return []

        with patch.object(
            r96._r79,
            "merge_flow_report",
            new=fake_merge_flow,
        ):
            result = await r96.merge_manager_historical_fbo_report(
                object(),
                41000,
                [],
                scan_status,
                {},
                lambda row: str(row),
                successful_filters=2,
                total_filters=2,
                unavailable_filters=[],
            )

        self.assertEqual(result, [])
        self.assertTrue(observed["hook_active"])
        self.assertEqual(observed["contract_version"], r96.POLICY_VERSION)
        self.assertEqual(observed["contract"], r96.SOURCE_MODE)
        self.assertTrue(scan_status["history_manager_fbs_hook_active"])

    async def test_manager_markers_survive_a_source_failure(self) -> None:
        scan_status: dict[str, object] = {}

        with patch.object(
            r96._r79,
            "merge_flow_report",
            new=AsyncMock(side_effect=RuntimeError("source failed")),
        ):
            with self.assertRaisesRegex(RuntimeError, "source failed"):
                await r96.merge_manager_historical_fbo_report(
                    object(),
                    41000,
                    [],
                    scan_status,
                    {},
                    lambda row: str(row),
                    successful_filters=2,
                    total_filters=2,
                    unavailable_filters=[],
                )

        self.assertEqual(
            scan_status["history_manager_contract_version"],
            r96.POLICY_VERSION,
        )
        self.assertEqual(scan_status["history_manager_fbs_contract"], r96.SOURCE_MODE)
        self.assertTrue(scan_status["history_manager_fbs_hook_active"])

    def test_left_out_report_is_not_a_loss_source_anymore(self) -> None:
        source = diagnostics.__file__
        self.assertTrue(source.endswith("admin_loss_diagnostics/__init__.py"))
        module_text = open(source, "r", encoding="utf-8").read()
        self.assertNotIn("fetch_left_out_report", module_text)
        self.assertNotIn("answer_document", module_text)
        self.assertIn("manager_left_out_report=False", module_text)


if __name__ == "__main__":
    unittest.main()
