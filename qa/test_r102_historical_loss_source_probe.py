from __future__ import annotations

import unittest

from app.loss_source_probe import (
    REPORT_JOB_TYPES,
    REPORT_REQUEST_PATH,
    probe_existing_historical_sources,
    render_probe_text,
)


class FakeCabinet:
    def __init__(self) -> None:
        self.calls: list[tuple[str, str]] = []
        self.fbs_calls = 0

    async def request(self, method, path, payload=None, **kwargs):
        del payload, kwargs
        self.calls.append((str(method), str(path)))
        if str(path).startswith(REPORT_REQUEST_PATH):
            return {
                "payload": {
                    "requests": [
                        {
                            "requestId": 41,
                            "status": "CREATED",
                            "jobType": "LEFT_OUT_REPORT",
                            "result": {
                                "id": 99,
                                "fileName": "left-out.xlsx",
                                "link": "https://signed.example.invalid/SECRET?token=abc",
                            },
                            "params": {"shopIds": [41000], "language": "ru"},
                        },
                        {
                            "requestId": 42,
                            "status": "CREATED",
                            "jobType": "SELLS_REPORT",
                            "result": None,
                        },
                    ]
                }
            }
        raise AssertionError(f"unexpected generic request: {path}")

    async def get_seller_returns(self, shop_id, *, page, size, language):
        self.calls.append(("GET_RETURN_LIST", f"{shop_id}:{page}:{size}:{language}"))
        return {
            "payload": {
                "returns": [
                    {
                        "id": 7,
                        "type": "DEFECTED",
                        "status": "COMPLETED",
                        "customerPhone": "+998000000000",
                    },
                    {
                        "id": 8,
                        "type": "FBS",
                        "status": "COMPLETED",
                    },
                ]
            }
        }

    async def get_return(self, shop_id, return_id, *, language):
        self.calls.append(("GET_RETURN", f"{shop_id}:{return_id}:{language}"))
        if int(return_id) == 8:
            raise AssertionError("explicit FBS return must be filtered before detail call")
        return {
            "id": return_id,
            "type": "DEFECTED",
            "items": [{"skuId": 123, "amount": 2}],
        }

    async def get_finance_orders(self, **kwargs):
        self.calls.append(("GET_FINANCE", str(kwargs.get("shop_id"))))
        return {
            "payload": {
                "orders": [
                    {
                        "skuId": 123,
                        "scheme": "FBO",
                        "operationType": "COMPENSATION",
                        "status": "COMPLETED",
                    },
                    {
                        "skuId": 777,
                        "scheme": "DBS",
                        "operationType": "SALE",
                        "status": "COMPLETED",
                    },
                ]
            }
        }

    async def get_fbs_orders(self, *args, **kwargs):
        del args, kwargs
        self.fbs_calls += 1
        raise AssertionError("R102 source probe must never call FBS/DBS")


class R102HistoricalLossSourceProbeTests(unittest.IsolatedAsyncioTestCase):
    async def test_probe_is_fbo_only_and_finds_left_out_report(self):
        cabinet = FakeCabinet()
        result = await probe_existing_historical_sources(cabinet, 41000)

        self.assertTrue(result["read_only"])
        self.assertTrue(result["fbo_only"])
        self.assertEqual(result["fbs_dbs_requests"], 0)
        self.assertEqual(cabinet.fbs_calls, 0)
        self.assertEqual(result["reports"]["matched_rows"], 1)
        self.assertEqual(
            result["reports"]["job_counts"],
            {"LEFT_OUT_REPORT": 1},
        )
        self.assertEqual(
            result["reports"]["ready_result_counts"],
            {"LEFT_OUT_REPORT": 1},
        )
        self.assertTrue(
            any(
                method == "GET" and path.startswith(REPORT_REQUEST_PATH)
                for method, path in cabinet.calls
            )
        )
        self.assertFalse(
            any("/fbs/" in path.lower() for _method, path in cabinet.calls)
        )

    async def test_explicit_non_fbo_rows_are_filtered_before_profiling(self):
        cabinet = FakeCabinet()
        result = await probe_existing_historical_sources(cabinet, 41000)

        self.assertEqual(result["returns"]["headers"], 1)
        self.assertEqual(result["returns"]["ignored_non_fbo"], 1)
        self.assertEqual(result["finance"]["rows"], 1)
        self.assertEqual(result["finance"]["ignored_non_fbo"], 1)
        self.assertFalse(any(":8:" in value for _method, value in cabinet.calls))

        finance_enums = result["finance"]["profile"].get("enum_counts") or {}
        rendered = str(finance_enums)
        self.assertNotIn("DBS", rendered)

    async def test_signed_report_link_is_never_rendered(self):
        cabinet = FakeCabinet()
        result = await probe_existing_historical_sources(cabinet, 41000)
        text = render_probe_text(result)

        self.assertNotIn("signed.example", text)
        self.assertNotIn("SECRET", text)
        self.assertNotIn("token=", text)
        self.assertNotIn("left-out.xlsx", text)
        self.assertIn("LEFT_OUT_REPORT", text)
        self.assertIn("не выводятся", text)

    async def test_sensitive_return_fields_are_not_profiled(self):
        cabinet = FakeCabinet()
        result = await probe_existing_historical_sources(cabinet, 41000)
        profile = result["returns"]["profile"]
        paths = " ".join(profile.get("field_paths") or []).lower()

        self.assertNotIn("customerphone", paths)
        self.assertNotIn("phone", paths)

    def test_only_left_out_jobs_are_historical_candidates(self):
        self.assertEqual(
            REPORT_JOB_TYPES,
            frozenset({"LEFT_OUT_REPORT", "LEFT_OUT_REPORT_2024"}),
        )


if __name__ == "__main__":
    unittest.main()
