from __future__ import annotations

import io
import unittest

from openpyxl import Workbook

from app.left_out_report_inspector import (
    inspect_ready_left_out_reports,
    render_report_inspection,
)


class FakeCabinet:
    def __init__(self) -> None:
        self.calls: list[str] = []
        self.fbs_calls = 0

    async def request(self, method, path, payload=None, **kwargs):
        del method, payload, kwargs
        self.calls.append(str(path))
        if "LEFT_OUT_REPORT_2024" in str(path):
            job = "LEFT_OUT_REPORT_2024"
            request_id = 102
        else:
            job = "LEFT_OUT_REPORT"
            request_id = 101
        return {
            "payload": {
                "requests": [
                    {
                        "requestId": request_id,
                        "status": "COMPLETED",
                        "jobType": job,
                        "dateStarted": request_id,
                        "params": {"shopIds": [41000], "language": "ru"},
                        "result": {
                            "link": f"https://signed.example.invalid/{request_id}?token=SECRET",
                            "fileName": "private-file.xlsx",
                        },
                    }
                ]
            }
        }

    async def get_fbs_orders(self, *args, **kwargs):
        del args, kwargs
        self.fbs_calls += 1
        raise AssertionError("R103 must not call FBS/DBS")


def build_report() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Потери"
    sheet.append(["Отчёт Uzum"])
    sheet.append(["SKU ID", "Barcode", "Количество утерянного товара", "Статус", "Дата"])
    sheet.append([3819206, "123456", 20, "LOST", "2026-01-01"])
    stream = io.BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()


class R103LeftOutReportInspectorTests(unittest.IsolatedAsyncioTestCase):
    async def test_ready_reports_are_downloaded_without_exposing_links(self):
        cabinet = FakeCabinet()
        downloaded: list[str] = []

        async def downloader(url: str) -> bytes:
            downloaded.append(url)
            return build_report()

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
        self.assertEqual(result["inspected_reports"], 2)
        self.assertEqual(len(downloaded), 2)
        self.assertNotIn("https://", str(result))
        self.assertNotIn("SECRET", str(result))
        self.assertNotIn("private-file.xlsx", str(result))

    async def test_xlsx_headers_and_loss_roles_are_detected(self):
        cabinet = FakeCabinet()

        async def downloader(_url: str) -> bytes:
            return build_report()

        result = await inspect_ready_left_out_reports(
            cabinet,
            41000,
            downloader=downloader,
        )
        sheet = result["reports"][0]["sheets"][0]
        self.assertEqual(sheet["title"], "Потери")
        self.assertEqual(sheet["header_row"], 2)
        self.assertIn("SKU ID", sheet["headers"])
        self.assertIn("Количество утерянного товара", sheet["headers"])
        self.assertIn("SKU ID", sheet["roles"]["sku"])
        self.assertIn(
            "Количество утерянного товара",
            sheet["roles"]["loss_quantity"],
        )

    async def test_render_never_contains_signed_url(self):
        cabinet = FakeCabinet()

        async def downloader(_url: str) -> bytes:
            return build_report()

        result = await inspect_ready_left_out_reports(
            cabinet,
            41000,
            downloader=downloader,
        )
        text = render_report_inspection(result)
        self.assertNotIn("signed.example", text)
        self.assertNotIn("SECRET", text)
        self.assertIn("R103", text)
        self.assertIn("Количество утерянного товара", text)


if __name__ == "__main__":
    unittest.main()
