from __future__ import annotations

import unittest
from urllib.parse import parse_qs, urlsplit

import loss_history as loss_history_root
from loss_history import r96_manager_fbs_contract as r98


class FakeCabinet400(RuntimeError):
    status = 400
    code = "bad_request"


class BaseCabinet:
    history_source_kind = "manager_cabinet"
    access_token = "qa-token"
    language = "ru"

    def __init__(self) -> None:
        self.calls: list[str] = []


class StockRejectedCabinet(BaseCabinet):
    async def request(self, method, path, payload=None, **kwargs):
        del method, payload, kwargs
        self.calls.append(path)
        place = parse_qs(urlsplit(path).query).get("places", [""])[0]
        if place in {"", "STOCK"}:
            raise FakeCabinet400(f"rejected:{place or 'none'}")
        return {
            "payload": {
                "orders": [{"id": 202, "scheme": "DBS"}],
                "totalElements": 1,
                "totalPages": 1,
            }
        }


class BothRejectedCabinet(BaseCabinet):
    async def request(self, method, path, payload=None, **kwargs):
        del method, payload, kwargs
        self.calls.append(path)
        raise FakeCabinet400("rejected")


class R98ManagerScopeDiagnosticTests(unittest.IsolatedAsyncioTestCase):
    async def test_stock_400_still_probes_dropoff_and_fails_closed(self) -> None:
        cabinet = StockRejectedCabinet()
        proxy = r98.ManagerLossFbsClient(cabinet)

        with self.assertRaises(r98.ManagerFbsStockRejected):
            await r98._load_manager_fbs_scope(
                loss_history_root._legacy,
                proxy,
                41000,
                scheme="DBS",
                status="PENDING_CANCELLATION",
            )

        places = [
            parse_qs(urlsplit(path).query).get("places", [""])[0]
            for path in cabinet.calls
        ]
        self.assertEqual(places, ["", "STOCK", "DROP_OFF"])

    async def test_both_single_places_400_gets_exact_error_class(self) -> None:
        cabinet = BothRejectedCabinet()
        proxy = r98.ManagerLossFbsClient(cabinet)

        with self.assertRaises(r98.ManagerFbsBothPlacesRejected) as captured:
            await r98._load_manager_fbs_scope(
                loss_history_root._legacy,
                proxy,
                41000,
                scheme="DBS",
                status="PENDING_CANCELLATION",
            )

        self.assertEqual(captured.exception.status, 400)
        places = [
            parse_qs(urlsplit(path).query).get("places", [""])[0]
            for path in cabinet.calls
        ]
        self.assertEqual(places, ["", "STOCK", "DROP_OFF"])


if __name__ == "__main__":
    unittest.main()
