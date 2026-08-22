from __future__ import annotations

import unittest

from app.loss_report_link_probe import (
    probe_left_out_file_metadata,
    render_left_out_file_metadata,
)


class FakeCabinet:
    def __init__(self) -> None:
        self.calls: list[str] = []

    async def request(self, method, path, **kwargs):
        del method, kwargs
        self.calls.append(str(path))
        if "LEFT_OUT_REPORT_2024" in str(path):
            return {
                "payload": {
                    "requests": [
                        {
                            "requestId": 22,
                            "status": "COMPLETED",
                            "jobType": "LEFT_OUT_REPORT_2024",
                            "params": {"shopIds": [41000]},
                            "result": {
                                "id": 222,
                                "fileName": "warehouse-left-out.xlsx",
                                "link": "https://reports.example.uz/path/file.xlsx?X-Amz-Signature=SECRET",
                            },
                        }
                    ]
                }
            }
        return {
            "payload": {
                "requests": [
                    {
                        "requestId": 21,
                        "status": "COMPLETED",
                        "jobType": "LEFT_OUT_REPORT",
                        "params": {"shopIds": [41000]},
                        "result": {
                            "id": 221,
                            "fileName": "left-out.csv",
                            "link": "https://reports.example.uz/another.csv?token=TOPSECRET",
                        },
                    },
                    {
                        "requestId": 99,
                        "status": "COMPLETED",
                        "jobType": "SELLS_REPORT",
                        "result": {
                            "id": 999,
                            "fileName": "sales.xlsx",
                            "link": "https://evil.invalid/should-not-appear",
                        },
                    },
                ]
            }
        }


class R103LossReportLinkProbeTests(unittest.IsolatedAsyncioTestCase):
    async def test_probe_returns_only_safe_metadata(self):
        result = await probe_left_out_file_metadata(FakeCabinet(), 41000)
        self.assertEqual(len(result["reports"]), 2)
        self.assertEqual(result["downloads"], 0)
        self.assertFalse(result["signed_links_exposed"])
        hosts = {row["host"] for row in result["reports"]}
        self.assertEqual(hosts, {"reports.example.uz"})
        extensions = {row["extension"] for row in result["reports"]}
        self.assertEqual(extensions, {"xlsx", "csv"})

    async def test_render_never_exposes_signed_path_query_or_filename(self):
        result = await probe_left_out_file_metadata(FakeCabinet(), 41000)
        text = render_left_out_file_metadata(result)
        self.assertIn("reports.example.uz", text)
        self.assertNotIn("X-Amz-Signature", text)
        self.assertNotIn("TOPSECRET", text)
        self.assertNotIn("warehouse-left-out", text)
        self.assertNotIn("another.csv", text)
        self.assertNotIn("/path/", text)
        self.assertIn("скачиваний: <b>0</b>", text)

    async def test_non_left_out_jobs_are_ignored(self):
        result = await probe_left_out_file_metadata(FakeCabinet(), 41000)
        self.assertTrue(all(row["job_type"].startswith("LEFT_OUT_REPORT") for row in result["reports"]))
        self.assertTrue(all(row["host"] != "evil.invalid" for row in result["reports"]))


if __name__ == "__main__":
    unittest.main()
