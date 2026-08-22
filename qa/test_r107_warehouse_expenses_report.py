from __future__ import annotations

import asyncio
import io
from datetime import datetime, timezone

from openpyxl import Workbook

from app.warehouse_expenses_report_probe import (
    inspect_warehouse_expenses_report,
    render_warehouse_expenses_report,
)


def _xlsx() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Расходы склада"
    sheet.append(["Данные по часовому поясу Узбекистана"])
    sheet.append(["SKU", "Количество", "Причина", "Сумма"])
    sheet.append(["SECRET-SKU-777", 3, "SECRET-LOSS-TEXT", 150000])
    stream = io.BytesIO()
    workbook.save(stream)
    workbook.close()
    return stream.getvalue()


def _ready_report() -> dict:
    return {
        "requestId": 991,
        "status": "COMPLETED",
        "jobType": "EXPENSES_REPORT",
        "params": {
            "shopIds": [41000],
            "sources": ["Склад"],
        },
        "result": {
            "fileName": "warehouse.xlsx",
            "link": "https://um-seller-docs-prod.storage.yandexcloud.net/signed.xlsx?X-Amz-Signature=secret",
        },
    }


class ReadyCabinet:
    def __init__(self) -> None:
        self.calls: list[tuple[str, str, object]] = []

    async def request(self, method: str, path: str, payload=None, **kwargs):
        self.calls.append((method, path, payload))
        assert "/seller/fbs/" not in path
        assert "/seller/dbs/" not in path
        if method == "GET" and path.startswith("/seller/documents/requests?"):
            return {"payload": {"requests": [_ready_report()]}}
        raise AssertionError((method, path, payload))


async def _no_sleep(_seconds: float) -> None:
    return None


def test_r107_reuses_ready_warehouse_report_and_detects_contract() -> None:
    cabinet = ReadyCabinet()

    async def downloader(url: str) -> bytes:
        assert url.startswith("https://um-seller-docs-prod.storage.yandexcloud.net/")
        return _xlsx()

    result = asyncio.run(
        inspect_warehouse_expenses_report(
            cabinet,
            41000,
            downloader=downloader,
            sleep_fn=_no_sleep,
            poll_attempts=1,
            now=datetime(2026, 8, 22, 8, 0, tzinfo=timezone.utc),
        )
    )

    assert result["created_request"] is False
    assert result["ready"] is True
    assert result["has_sku"] is True
    assert result["has_quantity"] is True
    assert result["has_evidence"] is True
    assert result["loss_contract_candidate"] is True
    assert result["fbs_dbs_order_requests"] == 0
    assert result["client_loss_state_changed"] is False
    rendered = render_warehouse_expenses_report(result)
    assert "SECRET-SKU-777" not in rendered
    assert "SECRET-LOSS-TEXT" not in rendered
    assert "X-Amz-Signature" not in rendered


class CreateThenReadyCabinet:
    def __init__(self) -> None:
        self.get_count = 0
        self.calls: list[tuple[str, str, object]] = []

    async def request(self, method: str, path: str, payload=None, **kwargs):
        self.calls.append((method, path, payload))
        assert "/seller/fbs/" not in path
        assert "/seller/dbs/" not in path
        if method == "GET" and path.startswith("/seller/documents/requests?"):
            self.get_count += 1
            if self.get_count == 1:
                return {"payload": {"requests": []}}
            return {"payload": {"requests": [_ready_report()]}}
        if method == "POST" and path == "/seller/documents/create":
            assert payload["jobType"] == "EXPENSES_REPORT"
            assert payload["contentType"] == "MS_EXCEL"
            assert payload["selectedRadio"] == "30 days"
            assert payload["params"]["shopIds"] == [41000]
            assert payload["params"]["sources"] == ["Склад"]
            assert payload["params"]["dateFrom"] < payload["params"]["dateTo"]
            return {"payload": {"requestId": 991, "status": "CREATED"}}
        raise AssertionError((method, path, payload))


def test_r107_creates_only_warehouse_expenses_export_then_reads_structure() -> None:
    cabinet = CreateThenReadyCabinet()

    async def downloader(_url: str) -> bytes:
        return _xlsx()

    result = asyncio.run(
        inspect_warehouse_expenses_report(
            cabinet,
            41000,
            downloader=downloader,
            sleep_fn=_no_sleep,
            poll_attempts=1,
            now=datetime(2026, 8, 22, 8, 0, tzinfo=timezone.utc),
        )
    )

    assert result["created_request"] is True
    assert result["ready"] is True
    assert result["loss_contract_candidate"] is True
    posts = [call for call in cabinet.calls if call[0] == "POST"]
    assert len(posts) == 1


class WrongSourceCabinet:
    def __init__(self) -> None:
        self.get_count = 0

    async def request(self, method: str, path: str, payload=None, **kwargs):
        assert "/seller/fbs/" not in path
        assert "/seller/dbs/" not in path
        if method == "GET":
            self.get_count += 1
            wrong = _ready_report()
            wrong["params"] = {"shopIds": [41000], "sources": ["Маркетинг"]}
            return {"payload": {"requests": [wrong]}}
        if method == "POST":
            return {"payload": {"requestId": 992, "status": "CREATED"}}
        raise AssertionError(method)


def test_r107_does_not_treat_non_warehouse_report_as_ready() -> None:
    cabinet = WrongSourceCabinet()

    async def downloader(_url: str) -> bytes:
        raise AssertionError("wrong-source report must not be downloaded")

    result = asyncio.run(
        inspect_warehouse_expenses_report(
            cabinet,
            41000,
            downloader=downloader,
            sleep_fn=_no_sleep,
            poll_attempts=1,
            now=datetime(2026, 8, 22, 8, 0, tzinfo=timezone.utc),
        )
    )

    assert result["created_request"] is True
    assert result["ready"] is False
    assert result["loss_contract_candidate"] is False
