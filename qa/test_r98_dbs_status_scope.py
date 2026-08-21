from __future__ import annotations

import unittest
from urllib.parse import parse_qs, urlsplit

import loss_history as loss_history_root
from loss_history import r96_manager_fbs_contract as r96
from loss_history import r98_dbs_status_scope as r98


class FakeCabinetError(RuntimeError):
    def __init__(self, status: int) -> None:
        super().__init__(f"status={status}")
        self.status = int(status)


class FakeManagerCabinet:
    history_source_kind = "manager_cabinet"
    access_token = "qa-token"
    language = "ru"

    def __init__(self) -> None:
        self.calls: list[str] = []
        self.single_orders: dict[int, object] = {}

    async def request(self, method: str, path: str, payload=None, **kwargs):
        del method, payload, kwargs
        self.calls.append(path)
        if path.startswith("/seller/fbs/order/"):
            order_id = int(path.rsplit("/", 1)[-1])
            value = self.single_orders.get(order_id)
            if isinstance(value, BaseException):
                raise value
            if value is None:
                raise FakeCabinetError(404)
            return value
        return {
            "payload": {
                "orders": [],
                "totalElements": 0,
                "totalPages": 0,
            }
        }


class R98DbsStatusScopeTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self) -> None:
        r98.install_dbs_status_scope()

    async def test_dbs_pending_cancellation_does_not_hit_rejected_list_scope(self) -> None:
        cabinet = FakeManagerCabinet()
        proxy = r96.ManagerLossFbsClient(cabinet)

        payload = await proxy.get_fbs_orders(
            41000,
            scheme="DBS",
            status="PENDING_CANCELLATION",
        )

        self.assertEqual(cabinet.calls, [])
        self.assertEqual(payload["payload"]["orders"], [])
        self.assertEqual(
            payload["r98ContractUnsupportedScope"],
            "DBS:PENDING_CANCELLATION",
        )

    async def test_fbs_pending_cancellation_still_uses_live_uzum(self) -> None:
        cabinet = FakeManagerCabinet()
        proxy = r96.ManagerLossFbsClient(cabinet)

        await proxy.get_fbs_orders(
            41000,
            scheme="FBS",
            status="PENDING_CANCELLATION",
        )

        self.assertEqual(len(cabinet.calls), 1)
        query = parse_qs(urlsplit(cabinet.calls[0]).query)
        self.assertEqual(query["scheme"], ["FBS"])
        self.assertEqual(query["statuses"], ["PENDING_CANCELLATION"])

    async def test_other_dbs_statuses_still_use_live_uzum(self) -> None:
        cabinet = FakeManagerCabinet()
        proxy = r96.ManagerLossFbsClient(cabinet)

        await proxy.get_fbs_orders(
            41000,
            scheme="DBS",
            status="CANCELED",
        )

        self.assertEqual(len(cabinet.calls), 1)
        query = parse_qs(urlsplit(cabinet.calls[0]).query)
        self.assertEqual(query["scheme"], ["DBS"])
        self.assertEqual(query["statuses"], ["CANCELED"])

    async def test_unknown_reverse_order_is_resolved_by_single_order_detail(self) -> None:
        cabinet = FakeManagerCabinet()
        cabinet.single_orders[9001] = {
            "payload": {
                "id": 9001,
                "scheme": "DBS",
                "status": "PENDING_CANCELLATION",
                "orderItems": [],
            }
        }
        finance = [
            {
                "orderId": 9001,
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(status["history_r98_reverse_candidates"], 1)
        self.assertEqual(status["history_r98_reverse_detail_resolved"], 1)
        self.assertEqual(status["history_r98_reverse_unresolved"], 0)
        self.assertEqual(rows[0]["id"], 9001)
        self.assertEqual(rows[0]["scheme"], "DBS")
        self.assertEqual(
            rows[0]["_r98_scheme_resolution"],
            "single_order_detail",
        )
        self.assertEqual(cabinet.calls, ["/seller/fbs/order/9001"])

    async def test_404_without_explicit_scheme_confirms_outside_fbs_dbs(self) -> None:
        cabinet = FakeManagerCabinet()
        finance = [
            {
                "orderId": 9002,
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(rows, [])
        self.assertEqual(
            status["history_r98_reverse_confirmed_non_fbs"],
            1,
        )
        self.assertEqual(status["history_r98_reverse_unresolved"], 0)

    async def test_non_404_single_order_failure_stays_fail_closed(self) -> None:
        cabinet = FakeManagerCabinet()
        cabinet.single_orders[9003] = FakeCabinetError(500)
        finance = [
            {
                "orderId": 9003,
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(rows, [])
        self.assertEqual(status["history_r98_reverse_unresolved"], 1)
        self.assertEqual(
            status["history_r98_reverse_detail_errors"],
            {"error:FakeCabinetError:500": 1},
        )

    async def test_explicit_finance_fbo_scheme_needs_no_detail_request(self) -> None:
        cabinet = FakeManagerCabinet()
        finance = [
            {
                "orderId": 9004,
                "scheme": "FBO",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(cabinet.calls, [])
        self.assertEqual(status["history_r98_reverse_explicit_fbo"], 1)
        self.assertEqual(status["history_r98_reverse_unresolved"], 0)
        self.assertEqual(rows, [])

    async def test_explicit_finance_dbs_still_requires_real_order_detail(self) -> None:
        cabinet = FakeManagerCabinet()
        cabinet.single_orders[9005] = {
            "payload": {
                "id": 9005,
                "scheme": "DBS",
                "status": "PENDING_CANCELLATION",
                "orderItems": [],
            }
        }
        finance = [
            {
                "orderId": 9005,
                "scheme": "DBS",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(
            status["history_r98_reverse_expected_fbs_dbs"],
            1,
        )
        self.assertEqual(status["history_r98_reverse_detail_resolved"], 1)
        self.assertEqual(status["history_r98_reverse_unresolved"], 0)
        self.assertEqual(cabinet.calls, ["/seller/fbs/order/9005"])
        self.assertEqual(rows[0]["id"], 9005)
        self.assertEqual(rows[0]["status"], "PENDING_CANCELLATION")

    async def test_explicit_dbs_plus_404_is_contradiction_and_fail_closed(self) -> None:
        cabinet = FakeManagerCabinet()
        finance = [
            {
                "orderId": 9006,
                "scheme": "DBS",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(rows, [])
        self.assertEqual(status["history_r98_reverse_unresolved"], 1)
        self.assertEqual(
            status["history_r98_reverse_detail_errors"],
            {"finance_detail_scheme_contradiction": 1},
        )

    async def test_detail_scheme_must_match_explicit_finance_scheme(self) -> None:
        cabinet = FakeManagerCabinet()
        cabinet.single_orders[9007] = {
            "payload": {
                "id": 9007,
                "scheme": "FBS",
                "status": "PENDING_CANCELLATION",
                "orderItems": [],
            }
        }
        finance = [
            {
                "orderId": 9007,
                "scheme": "DBS",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            }
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(rows, [])
        self.assertEqual(status["history_r98_reverse_unresolved"], 1)
        self.assertEqual(
            status["history_r98_reverse_detail_errors"],
            {"finance_detail_scheme_contradiction": 1},
        )

    async def test_conflicting_finance_scheme_rows_fail_closed(self) -> None:
        cabinet = FakeManagerCabinet()
        finance = [
            {
                "orderId": 9008,
                "scheme": "DBS",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            },
            {
                "orderId": 9008,
                "scheme": "FBS",
                "status": "CANCELED",
                "amount": 1,
                "cancelled": 1,
            },
        ]

        rows, status = await r98._resolve_reverse_schemes(
            loss_history_root._r75_flow_reconciliation,
            loss_history_root._legacy,
            cabinet,
            41000,
            [],
            finance,
        )

        self.assertEqual(rows, [])
        self.assertEqual(cabinet.calls, [])
        self.assertEqual(status["history_r98_reverse_unresolved"], 1)
        self.assertEqual(
            status["history_r98_reverse_detail_errors"],
            {"finance_scheme_conflict": 1},
        )

    def test_installation_reasserts_manager_hook_and_policy(self) -> None:
        r98.install_dbs_status_scope()
        self.assertTrue(r98.installed())
        self.assertEqual(r96.POLICY_VERSION, 98)
        self.assertEqual(r96.SOURCE_MODE, r98.SOURCE_MODE)
        self.assertTrue(r96.manager_fbs_hook_active())


if __name__ == "__main__":
    unittest.main()
