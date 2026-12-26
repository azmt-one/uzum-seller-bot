"""Protect report readers from partial snapshots and duplicate in-flight work."""

from __future__ import annotations

import asyncio
import copy
import hashlib
from dataclasses import dataclass
from functools import wraps
from typing import Any

from .data_integrity import CONFIRMED_STATUSES, DataValidationError


class FinanceCoverageError(DataValidationError):
    """The number of unique lines does not support a complete finance report."""


def check_finance_coverage(shop_id, raw, unique, evidence):
    if unique != raw and (
        evidence.expected_total is not None or evidence.pages_fetched > 1
    ):
        raise FinanceCoverageError(
            "Finance page overlap prevents verification of unique order lines",
            endpoint="/v1/finance/orders",
            shop_id=shop_id,
            details={"raw": raw, "unique": unique, "expected": evidence.expected_total},
        )


@dataclass
class Pending:
    task: asyncio.Task
    readers: int = 0


def share_finance_read(fetch):
    """Only share exact simultaneous seller reads. Never retain a completed result."""
    pending: dict[tuple[Any, ...], Pending] = {}

    @wraps(fetch)
    async def read(
        client, shop_id, date_from_ms, date_to_ms, *, max_pages=None, page_size=100
    ):
        headers = getattr(client, "headers", None)
        args = (client, shop_id, date_from_ms, date_to_ms)
        if not isinstance(headers, dict) or not headers.get("Authorization"):
            return await fetch(*args, max_pages=max_pages, page_size=page_size)
        scope = hashlib.sha256(repr(sorted(headers.items())).encode()).digest()
        key = (
            asyncio.get_running_loop(),
            type(client),
            getattr(client, "base_url", None),
            scope,
            shop_id,
            date_from_ms,
            date_to_ms,
            max_pages,
            page_size,
        )
        item = pending.get(key)
        if item is None or item.task.done():
            item = Pending(
                asyncio.create_task(
                    fetch(*args, max_pages=max_pages, page_size=page_size)
                )
            )
            pending[key] = item
        item.readers += 1
        try:
            result = await asyncio.shield(item.task)
            return copy.deepcopy(result) if item.readers > 1 else result
        finally:
            item.readers -= 1
            if item.readers == 0:
                if pending.get(key) is item:
                    pending.pop(key)
                if not item.task.done():
                    item.task.cancel()
                    await asyncio.gather(item.task, return_exceptions=True)

    return read


def watcher_needs_scan(cache, status, now, interval):
    if not cache or not status or cache[2] or now - cache[0] >= min(300, interval / 2):
        return True
    return any(
        getattr(status.get(name), "status", None) not in CONFIRMED_STATUSES
        for name in ("loss_truth_snapshot", "damage_truth_snapshot")
    )


def constrain_movement(rows, status):
    """Keep calculated discrepancies available for review without certifying a claim."""
    if status.get("history_r97_registry_exact_ready") is True:
        return
    if (
        status.get("history_zero_authoritative")
        and status.get("history_r97_registry_exact_ready") is False
    ):
        status["unverified_history_zero"] = True
    blocked = 0
    for row in rows:
        source = row.get("missing_source") or row.get("data_source")
        if source not in (
            "historical_fbo_reconciliation",
            "historical_fbo_verified_lower_bound",
        ):
            continue
        row.update(
            confirmed_loss=False,
            claim_eligible=False,
            reconciliation_complete=False,
            unverified_movement=True,
        )
        blocked += 1
    if blocked:
        status["unverified_movement_rows"] = blocked
        status["history_authoritative"] = False
        status["history_zero_authoritative"] = False
    if status.get("history_r97_registry_exact_ready") is False and not status.get(
        "history_left_out_positive_authoritative"
    ):
        status["history_zero_authoritative"] = False
        status["history_authoritative"] = False


def movement_blocked(status):
    if status.get("unverified_movement_rows"):
        return True
    if not status.get("unverified_history_zero"):
        return False
    for prefix in ("seller", "cabinet"):
        count = int(
            status.get(
                "sku_rows_scanned" if prefix == "seller" else "cabinet_sku_rows_scanned"
            )
            or 0
        )
        if count > 0 and count == int(status.get(prefix + "_missing_field_rows") or 0):
            return False
    return True
