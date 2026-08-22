from __future__ import annotations

import io
import unittest

from openpyxl import Workbook

from app.left_out_report_reader import (
    ALLOWED_REPORT_HOST,
    LeftOutReportReadError,
    inspect_ready_left_out_reports,
    inspect_xlsx_structure,
    render_left_out_structure,
)


def _xlsx_bytes() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Выбывшие товары"
    sheet.append(["Отчёт Uzum"])
    sheet.append(["SKU", "Количество", "Причина", "Дата", "Компенсация"])
    sheet.append(["SECRET-SKU-123", 7, "Утеря на складе", "2026-01-10", 700000])
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


class FakeCabinet:
    def __init__(self, *, host: str = ALLOWED_REPORT_HOST) -> None:
        self.host = host
        self.calls: list[str] = []
        self.fbs_calls = 0

    async def request(self, method, path, payload=None, **kwargs):
        del payload, kwargs
        self.calls.append(f"{method} {path}")
        job = "LEFT_OUT_REPORT_2024" if "LEFT_OUT_REPORT_2024" in path else "LEFT_OUT_REPORT"
        request_id = 102 if job.endswith("2024") else 101
        return {
            "payload": {
                "requests": [
                    {
                        "requestId": request_id,
                        "status": "COMPLETED",
                        "jobType": job,
                        "params": {"shopIds": [41000], "language": "ru"},
                        "result": {
                            "id": request_id + 1000,
                            "fileName": f"SECRET-{job}.xlsx",
                            "link": (
                                f"https://{self.host}/seller-reports/{request_id}.xlsx"
                                "?X-Amz-Signature=VERY-SECRET-SIGNATURE"
                            ),
                        },
                    }
                ]
            }
        }

    async def get_fbs_orders(self, *args, **kwargs):
        del args, kwargs
        self.fbs_calls += 1
        raise AssertionError("R104 must never call FBS/DBS orders")


class R104LeftOutReportReaderTests(unittest.IsolatedAsyncioTestCase):
    async def test_reads_only_allowlisted_completed_xlsx_and_hides_rows(self):
        cabinet = FakeCabinet()
        downloaded: list[str] = []

        async def downloader(url: str) -> bytes:
            downloaded.append(url)
            return _xlsx_bytes()

        result = await inspect_ready_left_out_reports(
            cabinet,
            41000,
            downloader=downloader,
        )
        self.assertTrue(result["read_only"])
        self.assertTrue(result["fbo_only"])
        self.assertEqual(result["fbs_dbs_requests"], 0)
        self.assertEqual(cabinet.fbs_calls, 0)
        self.assertEqual(result["ready_reports"], 2)
        self.assertEqual(result["downloaded_reports"], 2)
        self.assertEqual(len(downloaded), 2)
        self.assertTrue(all(ALLOWED_REPORT_HOST in url for url in downloaded))

        text = render_left_out_structure(result)
        self.assertIn("LEFT_OUT_REPORT", text)
        self.assertIn("SKU", text)
        self.assertIn("Количество", text)
        self.assertIn("Причина", text)
        self.assertIn("Компенсация", text)
        self.assertNotIn("SECRET-SKU-123", text)
        self.assertNotIn("VERY-SECRET-SIGNATURE", text)
        self.assertNotIn("SECRET-LEFT_OUT", text)
        self.assertNotIn("/seller-reports/", text)

    async def test_foreign_report_host_is_rejected_before_download(self):
        cabinet = FakeCabinet(host="evil.example.invalid")
        called = False

        async def downloader(url: str) -> bytes:
            nonlocal called
            called = True
            del url
            return _xlsx_bytes()

        with self.assertRaisesRegex(
            LeftOutReportReadError,
            "report_host_not_allowlisted",
        ):
            await inspect_ready_left_out_reports(
                cabinet,
                41000,
                downloader=downloader,
            )
        self.assertFalse(called)

    def test_xlsx_structure_classifies_loss_contract_without_row_values(self):
        structure = inspect_xlsx_structure(_xlsx_bytes())
        self.assertEqual(structure["format"], "xlsx")
        self.assertEqual(len(structure["sheets"]), 1)
        sheet = structure["sheets"][0]
        self.assertEqual(sheet["header_row"], 2)
        self.assertIn("SKU", sheet["roles"]["sku"])
        self.assertIn("Количество", sheet["roles"]["quantity"])
        self.assertIn("Причина", sheet["roles"]["reason_or_status"])
        self.assertIn("Дата", sheet["roles"]["date"])
        self.assertIn("Компенсация", sheet["roles"]["money_or_compensation"])
        self.assertNotIn("SECRET-SKU-123", " ".join(sheet["headers"]))


if __name__ == "__main__":
    unittest.main()
