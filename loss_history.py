from __future__ import annotations

import asyncio
import hashlib
import logging
import os
import time
from collections import OrderedDict
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from typing import Any

LOGGER = logging.getLogger(__name__)
LOGGER.info(
    "LOSS_MONITOR_R46_SAFETY_PATCH_LOADED: historical reconciliation is diagnostic-only"
)


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    raw = str(os.getenv(name, default)).strip()
    try:
        value = int(raw)
    except (TypeError, ValueError):
        LOGGER.warning("Invalid integer environment value name=%s; using default", name)
        value = default
    return max(minimum, min(maximum, value))


HISTORY_PAGE_SIZE = 50
HISTORY_MAX_PAGES = _env_int("LOSS_HISTORY_MAX_PAGES", 100, 1, 200)
HISTORY_CACHE_TTL_SECONDS = _env_int(
    "LOSS_HISTORY_CACHE_TTL_SECONDS", 300, 0, 3600
)
HISTORY_CACHE_MAX_ENTRIES = _env_int(
    "LOSS_HISTORY_CACHE_MAX_ENTRIES", 64, 1, 256
)


@dataclass(frozen=True)
class HistoricalLossResult:
    """Historical movement diagnostics.

    Rows are deliberately never returned as confirmed losses because Uzum's
    invoice/return history and current SKU counters do not constitute an
    authoritative lost-goods register.
    """

    rows: list[dict[str, Any]]
    status: dict[str, Any]


_CACHE: OrderedDict[
    tuple[str, int, int], tuple[float, dict[str, Any]]
] = OrderedDict()
_LOCKS: dict[tuple[str, int, int], asyncio.Lock] = {}


def clear_history_cache() -> None:
    _CACHE.clear()
    _LOCKS.clear()


def _client_scope(client: Any) -> str:
    for name in ("token", "_token", "api_key", "_api_key"):
        value = getattr(client, name, None)
        if value:
            return hashlib.sha256(str(value).encode("utf-8")).hexdigest()[:16]
    return f"object:{id(client)}"


def _first(source: Mapping[str, Any], *names: str) -> Any:
    lower = {str(key).casefold(): key for key in source}
    for name in names:
        key = name if name in source else lower.get(name.casefold())
        if key is not None:
            return source.get(key)
    return None


def _top_rows(payload: Any) -> list[dict[str, Any]]:
    current = payload
    for _ in range(5):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        nested = _first(
            current,
            "payload",
            "data",
            "content",
            "items",
            "invoices",
            "returns",
        )
        if nested is None or nested is current:
            return []
        current = nested
    return []


async def _load_pages(
    request: Any,
    *,
    max_pages: int,
) -> tuple[list[dict[str, Any]], bool, int]:
    rows: list[dict[str, Any]] = []
    pages = 0
    for page in range(max_pages):
        payload = await request(page=page, size=HISTORY_PAGE_SIZE)
        page_rows = _top_rows(payload)
        pages += 1
        if not page_rows:
            return rows, False, pages
        rows.extend(page_rows)
        if len(page_rows) < HISTORY_PAGE_SIZE:
            return rows, False, pages
    return rows, True, pages


def _cache_get(key: tuple[str, int, int]) -> dict[str, Any] | None:
    value = _CACHE.get(key)
    if value is None:
        return None
    created_at, status = value
    if (
        HISTORY_CACHE_TTL_SECONDS <= 0
        or time.monotonic() - created_at > HISTORY_CACHE_TTL_SECONDS
    ):
        _CACHE.pop(key, None)
        return None
    _CACHE.move_to_end(key)
    return dict(status)


def _cache_put(key: tuple[str, int, int], status: Mapping[str, Any]) -> None:
    if HISTORY_CACHE_TTL_SECONDS <= 0:
        return
    _CACHE[key] = (time.monotonic(), dict(status))
    _CACHE.move_to_end(key)
    while len(_CACHE) > HISTORY_CACHE_MAX_ENTRIES:
        _CACHE.popitem(last=False)


def reconcile_historical_fbo(
    products: Iterable[Any],
    invoices: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
) -> HistoricalLossResult:
    """Return counts for /debug without producing lost-goods rows."""

    del language
    product_count = sum(1 for product in products if isinstance(product, Mapping))
    invoice_count = sum(1 for row in invoices if isinstance(row, Mapping))
    return_count = sum(1 for row in returns if isinstance(row, Mapping))
    return HistoricalLossResult(
        [],
        {
            "history_attempted": True,
            "history_available": True,
            "history_authoritative": False,
            "history_error": "diagnostic_only",
            "history_current_products": product_count,
            "history_invoices": invoice_count,
            "history_returns": return_count,
            "history_candidate_rows": 0,
            "history_candidate_units": 0,
            "history_diagnostic_rows": 0,
            "history_diagnostic_units": 0,
            "history_shop_id": int(shop_id),
        },
    )


async def _load_status(
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
) -> dict[str, Any]:
    invoice_task = _load_pages(
        lambda *, page, size: client.get_seller_invoices(
            shop_id,
            page=page,
            size=size,
        ),
        max_pages=max_pages,
    )
    return_task = _load_pages(
        lambda *, page, size: client.get_seller_returns(
            shop_id,
            page=page,
            size=size,
        ),
        max_pages=max_pages,
    )
    invoice_result, return_result = await asyncio.gather(invoice_task, return_task)
    invoices, invoice_truncated, invoice_pages = invoice_result
    returns, return_truncated, return_pages = return_result
    truncated = invoice_truncated or return_truncated
    return {
        "history_attempted": True,
        "history_available": not truncated,
        "history_authoritative": False,
        "history_error": "history_page_limit" if truncated else "diagnostic_only",
        "history_truncated": truncated,
        "history_invoices": len(invoices),
        "history_returns": len(returns),
        "history_invoice_pages": invoice_pages,
        "history_return_pages": return_pages,
        "history_invoice_detail_requests": 0,
        "history_candidate_rows": 0,
        "history_candidate_units": 0,
        "history_diagnostic_rows": 0,
        "history_diagnostic_units": 0,
    }


async def load_historical_fbo_losses(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    *,
    max_pages: int = HISTORY_MAX_PAGES,
) -> HistoricalLossResult:
    """Load bounded movement counts for diagnostics only.

    No invoice detail fan-out is performed and no result is exposed as a loss.
    """

    product_count = sum(1 for product in products if isinstance(product, Mapping))
    key = (_client_scope(client), int(shop_id), int(max_pages))
    status = _cache_get(key)
    cache_hit = status is not None
    try:
        if status is None:
            lock = _LOCKS.setdefault(key, asyncio.Lock())
            async with lock:
                status = _cache_get(key)
                cache_hit = status is not None
                if status is None:
                    status = await _load_status(
                        client,
                        int(shop_id),
                        max_pages=max_pages,
                    )
                    _cache_put(key, status)
    except Exception as error:  # noqa: BLE001 - external API must fail closed
        LOGGER.warning(
            "Historical FBO diagnostic unavailable shop=%s error_type=%s",
            shop_id,
            type(error).__name__,
        )
        return HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_authoritative": False,
                "history_error": type(error).__name__,
                "history_truncated": False,
                "history_cache_hit": False,
                "history_current_products": product_count,
            },
        )

    assert status is not None
    final_status = dict(status)
    final_status["history_cache_hit"] = cache_hit
    final_status["history_current_products"] = product_count
    LOGGER.info(
        "Historical FBO diagnostic completed shop=%s invoices=%s returns=%s "
        "invoice_pages=%s return_pages=%s cache_hit=%s available=%s error=%s",
        shop_id,
        int(final_status.get("history_invoices") or 0),
        int(final_status.get("history_returns") or 0),
        int(final_status.get("history_invoice_pages") or 0),
        int(final_status.get("history_return_pages") or 0),
        bool(final_status.get("history_cache_hit")),
        bool(final_status.get("history_available")),
        str(final_status.get("history_error") or "none"),
    )
    return HistoricalLossResult([], final_status)


async def merge_historical_fbo_fallback(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
) -> HistoricalLossResult:
    """Update /debug status and never merge diagnostics into claim rows."""

    del merged, row_key
    result = await load_historical_fbo_losses(client, shop_id, products)
    scan_status.update(result.status)
    return result
