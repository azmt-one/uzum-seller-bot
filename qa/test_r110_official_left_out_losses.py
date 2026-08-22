from __future__ import annotations

import asyncio
import io
import re
import unittest
import zipfile

from openpyxl import Workbook

from app.left_out_loss_source import (
    OFFICIAL_SOURCE,
    load_latest_left_out_losses,
    merge_latest_left_out_losses,
    merge_left_out_rows,
    parse_left_out_xlsx,
)
from app.left_out_report_reader import ALLOWED_REPORT_HOST
from admin_loss_diagnostics import loss_diagnostic_verdict
from seller_reports import prepare_compensation_rows


def _xlsx(
    rows: list[list[object]],
    *,
    headers: list[object] | None = None,
    title: str = "Выбывшие товары",
) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet.append(["Официальный отчёт Uzum"])
    sheet.append(headers or ["SKU", "Штрих-код", "Название товара", "Количество", "Компенсация"])
    for row in rows:
        sheet.append(row)
    stream = io.BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()


def _declare_a1_dimension(data: bytes) -> bytes:
    source = io.BytesIO(data)
    target = io.BytesIO()
    with zipfile.ZipFile(source) as archive, zipfile.ZipFile(
        target,
        "w",
        compression=zipfile.ZIP_DEFLATED,
    ) as output:
        for info in archive.infolist():
            payload = archive.read(info.filename)
            if info.filename.startswith("xl/worksheets/sheet"):
                payload = re.sub(
                    br'<dimension ref="[^"]+"\s*/>',
                    b'<dimension ref="A1"/>',
                    payload,
                    count=1,
                )
            output.writestr(info, payload)
    return target.getvalue()


def _report(request_id: int, job_type: str, *, bounded: bool = False) -> dict:
    params: dict[str, object] = {"shopIds": [41000], "language": "ru"}
    if bounded:
        params.update({"dateFrom": 1, "dateTo": 2})
    return {
        "requestId": request_id,
        "status": "COMPLETED",
        "jobType": job_type,
        "params": params,
        "result": {
            "fileName": f"left-out-{request_id}.xlsx",
            "link": f"https://{ALLOWED_REPORT_HOST}/reports/{request_id}.xlsx?signature=secret",
        },
    }


class ReadyCabinet:
    def __init__(self, reports: list[dict]) -> None:
        self.reports = reports
        self.calls: list[str] = []

    async def request(self, method: str, path: str, **kwargs):
        del kwargs
        self.calls.append(f"{method} {path}")
        assert method == "GET"
        assert path.startswith("/seller/documents/requests?")
        assert "/fbs/" not in path and "/dbs/" not in path
        return {"payload": {"requests": self.reports}}


class R110OfficialLeftOutLossTests(unittest.TestCase):
    def test_stock_report_with_generic_quantity_is_not_a_loss_register(self) -> None:
        parsed = parse_left_out_xlsx(
            _xlsx(
                [["SKU-1", 25]],
                headers=["SKU", "Количество"],
                title="Отчет по остаткам",
            ),
            job_type="LEFT_OUT_REPORT",
            request_id=109,
        )
        self.assertFalse(parsed["parse_complete"])
        self.assertEqual(parsed["positive_rows"], 0)
        self.assertEqual(parsed["reason"], "left_out_contract_not_found")
        self.assertFalse(parsed["dimension_repaired"])
        self.assertFalse(parsed["explicit_loss_context"])

    def test_read_only_parser_repairs_incorrect_a1_dimension(self) -> None:
        data = _declare_a1_dimension(
            _xlsx([["SKU-1", "4780001", "Товар", 2, 200_000]])
        )
        parsed = parse_left_out_xlsx(
            data,
            job_type="LEFT_OUT_REPORT",
            request_id=110,
        )
        self.assertTrue(parsed["parse_complete"])
        self.assertTrue(parsed["dimension_repaired"])
        self.assertTrue(parsed["explicit_loss_context"])
        self.assertEqual(parsed["positive_units"], 2)

    def test_noorza_stock_columns_remain_rejected_after_dimension_repair(self) -> None:
        data = _declare_a1_dimension(
            _xlsx(
                [
                    [
                        9885477,
                        "Товар",
                        "1000098854775",
                        "NOORZA-NRZ-ЧЕРН-M",
                        2700905,
                        0,
                        3,
                        2,
                        0,
                        3,
                    ]
                ],
                headers=[
                    "ID",
                    "Наименование",
                    "Штрихкод",
                    "SKU",
                    "ID товара",
                    "К отправке",
                    "В продаже",
                    "Возврат",
                    "Брак",
                    "Общий остаток",
                ],
                title="Отчет по остаткам",
            )
        )
        parsed = parse_left_out_xlsx(
            data,
            job_type="LEFT_OUT_REPORT",
            request_id=108,
        )
        self.assertFalse(parsed["parse_complete"])
        self.assertEqual(parsed["positive_rows"], 0)
        self.assertEqual(parsed["reason"], "left_out_contract_not_found")
        self.assertTrue(parsed["dimension_repaired"])
        self.assertFalse(parsed["explicit_loss_context"])

    def test_parses_positive_rows_and_groups_same_strong_sku(self) -> None:
        parsed = parse_left_out_xlsx(
            _xlsx(
                [
                    ["SKU-1", "4780001", "Товар 1", 2, 200_000],
                    ["SKU-1", "4780001", "Товар 1", 3, 300_000],
                    ["SKU-2", "4780002", "Товар 2", 1, 90_000],
                    ["Итого", "", "", 6, 590_000],
                ]
            ),
            job_type="LEFT_OUT_REPORT",
            request_id=111,
        )

        self.assertTrue(parsed["parse_complete"])
        self.assertEqual(parsed["positive_rows"], 2)
        self.assertEqual(parsed["positive_units"], 6)
        first = next(row for row in parsed["rows"] if row["sku_id"] == "SKU-1")
        self.assertEqual(first["missing"], 5)
        self.assertEqual(first["official_compensation_total"], 500_000)

    def test_formula_quantity_is_rejected_and_blocks_complete_parse(self) -> None:
        parsed = parse_left_out_xlsx(
            _xlsx([["SKU-1", "4780001", "Товар 1", "=1+1", 200_000]]),
            job_type="LEFT_OUT_REPORT",
            request_id=112,
        )
        self.assertFalse(parsed["parse_complete"])
        self.assertEqual(parsed["positive_rows"], 0)
        self.assertEqual(parsed["rejected_rows"], 1)

    def test_multiple_generic_quantity_columns_are_not_guessed(self) -> None:
        parsed = parse_left_out_xlsx(
            _xlsx(
                [["SKU-1", 2, 3]],
                headers=["SKU", "Количество", "Количество принято"],
            ),
            job_type="LEFT_OUT_REPORT",
            request_id=113,
        )
        self.assertFalse(parsed["parse_complete"])
        self.assertEqual(parsed["reason"], "left_out_contract_not_found")

    def test_positive_quantity_without_strong_identity_blocks_parse(self) -> None:
        parsed = parse_left_out_xlsx(
            _xlsx(
                [["Товар без SKU", 2]],
                headers=["Название товара", "Количество"],
            ),
            job_type="LEFT_OUT_REPORT",
            request_id=114,
        )
        self.assertFalse(parsed["parse_complete"])
        self.assertEqual(parsed["positive_rows"], 0)

    def test_only_newest_report_is_downloaded_and_never_authorizes_zero(self) -> None:
        reports = [
            _report(200, "LEFT_OUT_REPORT_2024"),
            _report(201, "LEFT_OUT_REPORT"),
        ]
        cabinet = ReadyCabinet(reports)
        downloaded: list[str] = []

        async def downloader(url: str) -> bytes:
            downloaded.append(url)
            return _xlsx([])

        result = asyncio.run(
            load_latest_left_out_losses(cabinet, 41000, downloader=downloader)
        )
        self.assertEqual(result["request_id"], 201)
        self.assertEqual(result["reports_downloaded"], 1)
        self.assertEqual(len(downloaded), 1)
        self.assertFalse(result["zero_authoritative"])
        self.assertFalse(result["scope_complete"])

    def test_date_bounded_report_preserves_positive_rows_but_blocks_total(self) -> None:
        cabinet = ReadyCabinet([_report(202, "LEFT_OUT_REPORT", bounded=True)])

        async def downloader(_url: str) -> bytes:
            return _xlsx([["SKU-1", "4780001", "Товар", 2, 200_000]])

        result = asyncio.run(
            load_latest_left_out_losses(cabinet, 41000, downloader=downloader)
        )
        self.assertEqual(result["positive_units"], 2)
        self.assertTrue(result["parse_complete"])
        self.assertTrue(result["bounded_dates"])
        self.assertFalse(result["scope_complete"])
        self.assertFalse(result["positive_authoritative"])

    def test_merge_replaces_weaker_missing_values_but_keeps_damage(self) -> None:
        merged = {
            "sku:SKU-1": {
                "sku_id": "SKU-1",
                "product_title": "Карточка товара",
                "missing": 99,
                "defected": 4,
                "missing_source": "historical_fbo_reconciliation",
            },
            "sku:OLD": {
                "sku_id": "OLD",
                "missing": 7,
                "defected": 1,
                "missing_source": "seller_openapi",
            },
        }
        result = {
            "rows": [{"sku_id": "SKU-1", "missing": 2}],
            "job_type": "LEFT_OUT_REPORT",
            "request_id": 203,
            "report_sha256": "a" * 64,
        }
        rows, units = merge_left_out_rows(
            result,
            merged=merged,
            row_key=lambda row: f"sku:{row.get('sku_id')}",
        )
        self.assertEqual((rows, units), (1, 2))
        self.assertEqual(merged["sku:SKU-1"]["missing"], 2)
        self.assertEqual(merged["sku:SKU-1"]["defected"], 4)
        self.assertEqual(merged["sku:SKU-1"]["missing_source"], OFFICIAL_SOURCE)
        self.assertTrue(merged["sku:SKU-1"]["confirmed_loss"])
        self.assertEqual(merged["sku:OLD"]["missing"], 0)
        self.assertEqual(merged["sku:OLD"]["defected"], 1)

    def test_full_official_report_sets_authoritative_positive_status(self) -> None:
        cabinet = ReadyCabinet([_report(204, "LEFT_OUT_REPORT")])
        merged: dict[str, dict[str, object]] = {}
        status: dict[str, object] = {}

        async def downloader(_url: str) -> bytes:
            return _xlsx([["SKU-1", "4780001", "Товар", 2, 287_427]])

        result = asyncio.run(
            merge_latest_left_out_losses(
                cabinet,
                41000,
                scan_status=status,
                merged=merged,
                row_key=lambda row: f"sku:{row.get('sku_id')}",
                downloader=downloader,
            )
        )
        self.assertTrue(result["positive_authoritative"])
        self.assertTrue(status["history_authoritative"])
        self.assertTrue(status["history_scope_complete"])
        self.assertFalse(status["history_zero_authoritative"])
        self.assertEqual(status["missing_source"], OFFICIAL_SOURCE)
        self.assertEqual(status["history_left_out_units"], 2)

        report_rows, summary = prepare_compensation_rows(
            list(merged.values()),
            kind="loss",
        )
        self.assertEqual(summary["quantity"], 2)
        self.assertEqual(summary["known_total"], 287_427)
        self.assertEqual(report_rows[0]["total"], 287_427)

    def test_admin_verdict_ignores_unrelated_product_filter_for_complete_report(self) -> None:
        status = {
            "missing_source": OFFICIAL_SOURCE,
            "missing_data_available": True,
            "history_left_out_available": True,
            "history_left_out_rows": 2,
            "history_left_out_units": 5,
            "history_left_out_parse_complete": True,
            "history_left_out_scope_complete": True,
            "history_left_out_positive_authoritative": True,
        }
        verdict = loss_diagnostic_verdict(
            lost_skus=2,
            status=status,
            unavailable_filters=["SELLER_ALL"],
        )
        self.assertEqual(verdict[0], "success")

        partial = dict(status)
        partial["history_left_out_scope_complete"] = False
        partial["history_left_out_positive_authoritative"] = False
        self.assertEqual(
            loss_diagnostic_verdict(
                lost_skus=2,
                status=partial,
                unavailable_filters=[],
            )[0],
            "warning",
        )

        self.assertEqual(
            loss_diagnostic_verdict(
                lost_skus=0,
                status=status,
                unavailable_filters=[],
            )[0],
            "failure",
        )


if __name__ == "__main__":
    unittest.main()
