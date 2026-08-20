from __future__ import annotations

import unittest
import uuid
from unittest.mock import AsyncMock, patch

import admin_loss_diagnostics as diagnostics
from uzum_left_out_report import LeftOutReport, fetch_left_out_report


_VALID_XLSX = b"PK\x03\x04" + (b"x" * 160)


class FakeCabinet:
    def __init__(self) -> None:
        self.calls: list[tuple[str, str, object, object, object]] = []
        self.created = False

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
        if method == "POST":
            self.created = True
            return {
                "payload": {
                    "requestId": 777,
                    "status": "CREATED",
                    "jobType": "LEFT_OUT_REPORT",
                    "result": None,
                    "params": {"shopIds": [41000], "language": "ru"},
                }
            }
        if not self.created:
            return {
                "payload": {
                    "requests": [
                        {
                            "requestId": 700,
                            "status": "FINISHED",
                            "failReason": None,
                            "jobType": "LEFT_OUT_REPORT",
                            "params": {
                                "shopIds": [41000],
                                "sellerId": 55,
                                "group": False,
                                "language": "ru",
                                "dateFrom": 1,
                                "dateTo": 2,
                            },
                            "result": {
                                "fileName": "old.xlsx",
                                "link": "https://files.example.test/old.xlsx",
                                "dateCreated": 1,
                            },
                        }
                    ],
                    "totalElements": 1,
                }
            }
        return {
            "payload": {
                "requests": [
                    {
                        "requestId": 777,
                        "status": "FINISHED",
                        "failReason": None,
                        "jobType": "LEFT_OUT_REPORT",
                        "params": {"shopIds": [41000], "language": "ru"},
                        "result": {
                            "fileName": "left-out-report-v2_1_shops.xlsx",
                            "link": "https://files.example.test/report.xlsx?sig=1",
                            "dateCreated": 1776729600000,
                        },
                    }
                ],
                "totalElements": 1,
            }
        }


class LeftOutReportSourceTests(unittest.IsolatedAsyncioTestCase):
    async def test_requests_exact_cabinet_left_out_report_and_downloads_xlsx(self) -> None:
        cabinet = FakeCabinet()
        downloaded: list[str] = []

        async def downloader(url: str) -> bytes:
            downloaded.append(url)
            return _VALID_XLSX

        report = await fetch_left_out_report(
            cabinet,
            41000,
            timeout_seconds=5,
            poll_interval_seconds=0.001,
            downloader=downloader,
        )

        self.assertEqual(report.request_id, "777")
        self.assertEqual(report.file_name, "left-out-report-v2_1_shops.xlsx")
        self.assertEqual(report.content, _VALID_XLSX)
        self.assertEqual(downloaded, ["https://files.example.test/report.xlsx?sig=1"])

        preflight = cabinet.calls[0]
        self.assertEqual(preflight[0], "GET")
        self.assertIn("/seller/documents/requests?", preflight[1])
        self.assertIn("jobFilter=LEFT_OUT_REPORT", preflight[1])
        self.assertIn("shopIds=41000", preflight[1])
        self.assertEqual(preflight[3], 41000)
        self.assertEqual(preflight[4], "ru-RU")

        create = cabinet.calls[1]
        self.assertEqual(create[0], "POST")
        self.assertEqual(create[1], "/seller/documents/create")
        self.assertEqual(create[3], 41000)
        self.assertEqual(create[4], "ru-RU")
        payload = create[2]
        self.assertEqual(payload["jobType"], "LEFT_OUT_REPORT")
        self.assertEqual(payload["contentType"], "MS_EXCEL")
        uuid.UUID(payload["idempotencyKey"])
        self.assertEqual(
            payload["params"],
            {
                "shopIds": [41000],
                "group": False,
                "sellerId": 55,
            },
        )
        self.assertNotIn("language", payload["params"])
        self.assertNotIn("dateFrom", payload["params"])
        self.assertNotIn("dateTo", payload["params"])
        self.assertNotIn("scheme", payload["params"])
        self.assertNotIn("statuses", payload["params"])

        poll = cabinet.calls[2]
        self.assertEqual(poll[0], "GET")
        self.assertIn("/seller/documents/requests?", poll[1])
        self.assertEqual(poll[4], "ru-RU")

    async def test_preflight_failure_does_not_replace_exact_create(self) -> None:
        class PreflightFails(FakeCabinet):
            async def request(self, method, path, payload=None, **kwargs):
                if method == "GET" and not self.created:
                    self.created = True
                    raise RuntimeError("preflight unavailable")
                if method == "POST":
                    self.created = True
                    return {
                        "payload": {
                            "requestId": 777,
                            "status": "CREATED",
                            "jobType": "LEFT_OUT_REPORT",
                            "result": {
                                "fileName": "report.xlsx",
                                "link": "https://files.example.test/report.xlsx",
                            },
                            "params": {"shopIds": [41000]},
                        }
                    }
                return await super().request(method, path, payload, **kwargs)

        cabinet = PreflightFails()
        report = await fetch_left_out_report(
            cabinet,
            41000,
            downloader=AsyncMock(return_value=_VALID_XLSX),
        )
        self.assertEqual(report.request_id, "777")

    async def test_rejects_non_https_result_link(self) -> None:
        class UnsafeCabinet(FakeCabinet):
            async def request(self, method, path, payload=None, **kwargs):
                if method == "POST":
                    return {
                        "payload": {
                            "requestId": 1,
                            "result": {
                                "fileName": "report.xlsx",
                                "link": "http://127.0.0.1/report.xlsx",
                            },
                        }
                    }
                return await super().request(method, path, payload, **kwargs)

        with self.assertRaisesRegex(ValueError, "safe_https"):
            await fetch_left_out_report(
                UnsafeCabinet(),
                41000,
                downloader=AsyncMock(return_value=_VALID_XLSX),
            )

    async def test_rejects_download_that_is_not_xlsx(self) -> None:
        cabinet = FakeCabinet()
        with self.assertRaisesRegex(ValueError, "not_xlsx"):
            await fetch_left_out_report(
                cabinet,
                41000,
                timeout_seconds=5,
                poll_interval_seconds=0.001,
                downloader=AsyncMock(return_value=b"not-an-xlsx"),
            )


class ManagerExactRouteTests(unittest.IsolatedAsyncioTestCase):
    async def test_manager_route_uses_left_out_report_not_r75(self) -> None:
        sent_texts: list[str] = []
        sent_documents: list[object] = []
        audits: list[dict[str, object]] = []

        class Message:
            async def answer_document(self, document, **kwargs):
                del kwargs
                sent_documents.append(document)

        class AccessControl:
            def audit(self, **kwargs):
                audits.append(dict(kwargs["details"]))

        async def answer_message(message, text, **kwargs):
            del message, kwargs
            sent_texts.append(text)

        runtime = {
            "answer_message": answer_message,
            "admin_menu_for_user": lambda actor_id: None,
            "cabinet_loss_access_enabled_for_shop": lambda owner_id, shop_id: True,
            "get_fbo_cabinet_client": lambda: object(),
            "access_control": AccessControl(),
            "redact_sensitive": lambda error, limit=220: str(error)[:limit],
        }
        target = {
            "telegram_id": 123456,
            "username": "seller",
            "first_name": "QA",
            "shop_title": "ZAKAZ.UZ",
        }
        report = LeftOutReport(
            request_id="777",
            file_name="left-out-report-v2.xlsx",
            content=_VALID_XLSX,
        )

        with (
            patch("admin_loss_diagnostics._targets", return_value=[target]),
            patch(
                "admin_loss_diagnostics.fetch_left_out_report",
                new=AsyncMock(return_value=report),
            ) as exact_source,
            patch(
                "admin_loss_diagnostics._load_manager_only_loss_rows",
                new=AsyncMock(side_effect=AssertionError("R75 must not run")),
            ) as old_loader,
        ):
            await diagnostics._run(
                runtime,
                Message(),
                actor_id=1,
                shop_id=41000,
                source_mode="manager",
            )

        exact_source.assert_awaited_once()
        old_loader.assert_not_awaited()
        self.assertEqual(len(sent_documents), 1)
        self.assertTrue(any("LEFT_OUT_REPORT" in text for text in sent_texts))
        self.assertEqual(audits[0]["source"], "LEFT_OUT_REPORT")
        self.assertEqual(audits[0]["request_id"], "777")


if __name__ == "__main__":
    unittest.main()
