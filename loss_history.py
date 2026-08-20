from __future__ import annotations

import asyncio
import hashlib
import logging
import math
import os
import time
import unicodedata
from collections import OrderedDict, defaultdict
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from typing import Any

from formatters import flatten_sku_rows

LOGGER = logging.getLogger(__name__)
LOGGER.info(
    "LOSS_RECONCILIATION_R65_LOADED: formula_version=7 "
    "balance=accepted-(total_sold-terminal_fbs+stock+seller_returns+pending_returns+compensation)"
)


def _env_int(name: str, default: int, minimum: int, maximum: int) -> int:
    raw = str(os.getenv(name, default)).strip()
    try:
        value = int(raw)
    except (TypeError, ValueError):
        LOGGER.warning("Invalid integer environment value name=%s; using default", name)
        value = default
    return max(minimum, min(maximum, value))


HISTORY_INVOICE_PAGE_SIZE = _env_int(
    "LOSS_HISTORY_INVOICE_PAGE_SIZE", 200, 20, 500
)
HISTORY_RETURN_PAGE_SIZE = _env_int(
    "LOSS_HISTORY_RETURN_PAGE_SIZE", 50, 20, 200
)
HISTORY_FBS_PAGE_SIZE = _env_int("LOSS_HISTORY_FBS_PAGE_SIZE", 50, 20, 50)
HISTORY_FINANCE_PAGE_SIZE = _env_int(
    "LOSS_HISTORY_FINANCE_PAGE_SIZE", 100, 20, 1_000
)
HISTORY_MAX_PAGES = _env_int("LOSS_HISTORY_MAX_PAGES", 100, 1, 300)
HISTORY_FBS_MAX_PAGES = _env_int("LOSS_HISTORY_FBS_MAX_PAGES", 300, 1, 500)
HISTORY_FINANCE_MAX_PAGES = _env_int(
    "LOSS_HISTORY_FINANCE_MAX_PAGES", 300, 1, 1_000
)
HISTORY_DETAIL_CONCURRENCY = _env_int(
    "LOSS_HISTORY_DETAIL_CONCURRENCY", 4, 1, 12
)
HISTORY_CABINET_RETRIES = _env_int(
    "LOSS_HISTORY_CABINET_RETRIES", 3, 0, 6
)
HISTORY_CACHE_TTL_SECONDS = _env_int(
    "LOSS_HISTORY_CACHE_TTL_SECONDS", 21_600, 0, 86_400
)
HISTORY_CACHE_MAX_ENTRIES = _env_int(
    "LOSS_HISTORY_CACHE_MAX_ENTRIES", 32, 1, 128
)
HISTORY_FINANCE_KEEP_DAYS = _env_int(
    "LOSS_HISTORY_FINANCE_KEEP_DAYS", 400, 30, 1000
)
BUYER_RETURN_GRACE_DAYS = _env_int(
    "LOSS_BUYER_RETURN_GRACE_DAYS", 25, 1, 90
)
FBS_SCHEMES = ("FBS", "DBS")
FBS_STATUSES = (
    "CREATED",
    "PACKING",
    "PENDING_DELIVERY",
    "DELIVERING",
    "DELIVERED",
    "ACCEPTED_AT_DP",
    "DELIVERED_TO_CUSTOMER_DELIVERY_POINT",
    "COMPLETED",
    "CANCELED",
    "PENDING_CANCELLATION",
    "RETURNED",
)
FBS_NET_SALE_STATUSES = {"COMPLETED"}
RETURN_TYPES = {"RETURN", "DEFECTED"}

# The R65 reconciler uses all-time accepted FBO invoice quantities and the
# documented all-time quantitySold counter.  Finance orders are support data
# only (recent returns in transit, compensation and price), never the sales
# baseline.
HISTORICAL_FBO_REPORT_ENABLED = True


@dataclass(frozen=True)
class HistoricalLossResult:
    """Calculated FBO shortages and the completeness evidence for the scan."""

    rows: list[dict[str, Any]]
    status: dict[str, Any]


@dataclass(frozen=True)
class _MovementSnapshot:
    invoices: tuple[dict[str, Any], ...]
    returns: tuple[dict[str, Any], ...]
    fbs_orders: tuple[dict[str, Any], ...]
    finance_orders: tuple[dict[str, Any], ...]
    status: dict[str, Any]


class _HistorySourceError(RuntimeError):
    """Identify the exact external source that made the ledger incomplete."""

    def __init__(self, source: str, error: Exception) -> None:
        self.source = source
        self.error_type = type(error).__name__
        self.status = int(getattr(error, "status", 0) or 0)
        parts = [self.source, self.error_type]
        if self.status:
            parts.append(str(self.status))
        self.code = ":".join(parts)
        super().__init__(self.code)


_CacheKey = tuple[str, str, int, int, str]
_CACHE: OrderedDict[_CacheKey, tuple[float, _MovementSnapshot]] = OrderedDict()
_LOCKS: dict[_CacheKey, asyncio.Lock] = {}


def clear_history_cache() -> None:
    _CACHE.clear()
    _LOCKS.clear()


def _client_scope(client: Any) -> str:
    for name in (
        "token",
        "_token",
        "api_key",
        "_api_key",
        "access_token",
    ):
        value = getattr(client, name, None)
        if value:
            return hashlib.sha256(str(value).encode("utf-8")).hexdigest()[:16]
    headers = getattr(client, "headers", None)
    if isinstance(headers, Mapping):
        value = _first(headers, "Authorization")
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
    """Read common Uzum list envelopes without treating nested item lists as pages."""

    current = payload
    for _ in range(7):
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
            "invoiceList",
            "returns",
            "returnList",
            "orders",
            "orderItems",
            "productList",
            "rows",
        )
        if nested is None or nested is current:
            return []
        current = nested
    return []


def _pagination_has_more(
    payload: Any,
    *,
    page: int,
    loaded_rows: int,
) -> bool | None:
    """Use server pagination metadata when an endpoint clamps page size."""

    for mapping in _walk_mappings(payload, max_depth=4):
        has_next = _first(mapping, "hasNext", "has_next")
        if isinstance(has_next, bool):
            return has_next
        last = _first(mapping, "last", "isLast", "is_last")
        if isinstance(last, bool):
            return not last
        total_pages = _quantity(mapping, "totalPages", "pageCount", "pages")
        if total_pages is not None:
            return page + 1 < total_pages
        total_rows = _quantity(
            mapping,
            "totalElements",
            "totalItems",
            "totalCount",
            "totalAmount",
            "totalProductsAmount",
            "totalInvoicesAmount",
            "totalReturnsAmount",
            "totalOrdersAmount",
        )
        if total_rows is not None:
            return loaded_rows < total_rows
    return None


async def _load_pages(
    request: Any,
    *,
    page_size: int,
    max_pages: int,
) -> tuple[list[dict[str, Any]], bool, int]:
    rows: list[dict[str, Any]] = []
    pages = 0
    for page in range(max_pages):
        payload = await request(page=page, size=page_size)
        page_rows = _top_rows(payload)
        pages += 1
        if not page_rows:
            return rows, False, pages
        rows.extend(page_rows)
        has_more = _pagination_has_more(
            payload,
            page=page,
            loaded_rows=len(rows),
        )
        if has_more is False:
            return rows, False, pages
        if has_more is None and len(page_rows) < page_size:
            return rows, False, pages
    return rows, True, pages


async def _load_source(source: str, request: Callable[[], Any]) -> Any:
    """Preserve source identity while keeping API response bodies out of logs."""

    started = time.monotonic()
    LOGGER.info("Historical source scan started source=%s", source)
    try:
        result = await request()
    except asyncio.CancelledError:
        LOGGER.warning(
            "Historical source scan cancelled source=%s elapsed_seconds=%.1f",
            source,
            time.monotonic() - started,
        )
        raise
    except Exception as error:  # noqa: BLE001 - external APIs must fail closed
        if isinstance(error, _HistorySourceError):
            raise
        raise _HistorySourceError(source, error) from error

    if isinstance(result, tuple) and len(result) == 3:
        rows, truncated, pages = result
        row_count = len(rows) if isinstance(rows, list) else 0
        LOGGER.info(
            "Historical source scan completed source=%s pages=%s rows=%s "
            "truncated=%s elapsed_seconds=%.1f",
            source,
            pages,
            row_count,
            bool(truncated),
            time.monotonic() - started,
        )
    else:
        LOGGER.info(
            "Historical source scan completed source=%s elapsed_seconds=%.1f",
            source,
            time.monotonic() - started,
        )
    return result


def _cache_get(key: _CacheKey) -> _MovementSnapshot | None:
    value = _CACHE.get(key)
    if value is None:
        return None
    created_at, snapshot = value
    if (
        HISTORY_CACHE_TTL_SECONDS <= 0
        or time.monotonic() - created_at > HISTORY_CACHE_TTL_SECONDS
    ):
        _CACHE.pop(key, None)
        return None
    _CACHE.move_to_end(key)
    return snapshot


def _cache_put(key: _CacheKey, snapshot: _MovementSnapshot) -> None:
    if HISTORY_CACHE_TTL_SECONDS <= 0:
        return
    _CACHE[key] = (time.monotonic(), snapshot)
    _CACHE.move_to_end(key)
    while len(_CACHE) > HISTORY_CACHE_MAX_ENTRIES:
        stale_key, _value = _CACHE.popitem(last=False)
        _LOCKS.pop(stale_key, None)


def _status_code(value: Any) -> str:
    if isinstance(value, Mapping):
        value = _first(value, "value", "code", "status", "name")
    return str(value or "").strip().upper()


def _is_canceled(source: Mapping[str, Any]) -> bool:
    status = _status_code(
        _first(source, "invoiceStatus", "returnStatus", "status", "state")
    )
    return status in {"CANCELED", "CANCELLED"} or bool(
        _first(source, "canceledDate", "cancelledDate")
    )


async def _cabinet_call(request: Callable[[], Any]) -> Any:
    """Retry transient manager-session reads without relaxing fail-closed rules."""

    for attempt in range(HISTORY_CABINET_RETRIES + 1):
        try:
            return await request()
        except Exception as error:
            status = int(getattr(error, "status", 0) or 0)
            retryable = bool(getattr(error, "retryable", False)) or status == 429
            if not retryable or attempt >= HISTORY_CABINET_RETRIES:
                raise
            delay = min(30.0, 2.0 * (2**attempt))
            LOGGER.warning(
                "Historical cabinet read retry attempt=%s/%s status=%s delay=%.1fs",
                attempt + 1,
                HISTORY_CABINET_RETRIES,
                status,
                delay,
            )
            await asyncio.sleep(delay)
    raise RuntimeError("unreachable cabinet retry state")


def _row_id(source: Mapping[str, Any], *names: str) -> int | None:
    value = _first(source, *names)
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip())
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        return None
    return int(number)


async def _load_details(
    headers: Iterable[Mapping[str, Any]],
    request: Any,
    *,
    id_names: tuple[str, ...],
    semaphore: asyncio.Semaphore | None = None,
) -> tuple[list[dict[str, Any]], int]:
    limiter = semaphore or asyncio.Semaphore(HISTORY_DETAIL_CONCURRENCY)
    selected: list[tuple[dict[str, Any], int]] = []
    seen_ids: set[int] = set()
    for source in headers:
        header = dict(source)
        row_id = _row_id(header, *id_names)
        if row_id is None:
            raise ValueError("history_header_id_missing")
        if row_id in seen_ids:
            continue
        seen_ids.add(row_id)
        selected.append((header, row_id))

    async def load_one(header: dict[str, Any], row_id: int) -> dict[str, Any]:
        async with limiter:
            detail = await request(row_id)
        return {"header": header, "detail": detail}

    if not selected:
        return [], 0
    rows = await asyncio.gather(
        *(load_one(header, row_id) for header, row_id in selected)
    )
    return rows, len(selected)


async def _load_movement_snapshot(
    client: Any,
    shop_id: int,
    *,
    max_pages: int,
    language: str,
    cabinet_client: Any | None = None,
) -> _MovementSnapshot:
    warehouse_client = cabinet_client or client

    async def load_invoice_page(*, page: int, size: int) -> Any:
        if cabinet_client is not None:
            return await _cabinet_call(
                lambda: warehouse_client.get_seller_invoices(
                    shop_id,
                    page=page,
                    size=size,
                    language=language,
                )
            )
        return await warehouse_client.get_seller_invoices(
            shop_id,
            page=page,
            size=size,
        )

    async def load_return_page(*, page: int, size: int) -> Any:
        if cabinet_client is not None:
            return await _cabinet_call(
                lambda: warehouse_client.get_seller_returns(
                    shop_id,
                    page=page,
                    size=size,
                    language=language,
                )
            )
        return await warehouse_client.get_seller_returns(
            shop_id,
            page=page,
            size=size,
        )

    invoice_pages = _load_source(
        "invoices",
        lambda: _load_pages(
            load_invoice_page,
            page_size=HISTORY_INVOICE_PAGE_SIZE,
            max_pages=max_pages,
        ),
    )
    return_pages = _load_source(
        "returns",
        lambda: _load_pages(
            load_return_page,
            page_size=HISTORY_RETURN_PAGE_SIZE,
            max_pages=max_pages,
        ),
    )

    async def load_fbs_status(
        scheme: str,
        status: str,
    ) -> tuple[list[dict[str, Any]], bool, int]:
        return await _load_pages(
            lambda *, page, size: client.get_fbs_orders(
                shop_id,
                page=page,
                size=size,
                status=status,
                scheme=scheme,
            ),
            page_size=HISTORY_FBS_PAGE_SIZE,
            max_pages=HISTORY_FBS_MAX_PAGES,
        )

    fbs_sources = [
        (scheme, status)
        for scheme in FBS_SCHEMES
        for status in FBS_STATUSES
    ]
    fbs_pages = [
        _load_source(
            f"fbs:{scheme}:{status}",
            lambda scheme=scheme, status=status: load_fbs_status(scheme, status),
        )
        for scheme, status in fbs_sources
    ]
    finance_pages = _load_source(
        "finance",
        lambda: _load_pages(
            lambda *, page, size: client.get_finance_orders(
                shop_id=shop_id,
                page=page,
                size=size,
                group=False,
            ),
            page_size=HISTORY_FINANCE_PAGE_SIZE,
            max_pages=HISTORY_FINANCE_MAX_PAGES,
        ),
    )
    loaded = await asyncio.gather(
        invoice_pages,
        return_pages,
        *fbs_pages,
        finance_pages,
    )
    invoices, invoices_truncated, invoice_page_count = loaded[0]
    returns, returns_truncated, return_page_count = loaded[1]
    fbs_results = loaded[2 : 2 + len(fbs_sources)]
    finance, finance_truncated, finance_page_count = loaded[-1]
    fbs_orders: list[dict[str, Any]] = []
    fbs_truncated = False
    fbs_page_count = 0
    for (scheme, status), result in zip(fbs_sources, fbs_results, strict=True):
        scheme_rows, scheme_truncated, scheme_pages = result
        for row in scheme_rows:
            copied = dict(row)
            copied.setdefault("scheme", scheme)
            copied.setdefault("status", status)
            fbs_orders.append(copied)
        fbs_truncated = fbs_truncated or scheme_truncated
        fbs_page_count += scheme_pages

    truncated_sources = [
        name
        for name, truncated in (
            ("invoices", invoices_truncated),
            ("returns", returns_truncated),
            ("fbs", fbs_truncated),
            ("finance", finance_truncated),
        )
        if truncated
    ]
    base_status: dict[str, Any] = {
        "history_attempted": True,
        "history_available": not truncated_sources,
        "history_authoritative": not truncated_sources,
        "history_error": (
            "history_page_limit:" + ",".join(truncated_sources)
            if truncated_sources
            else ""
        ),
        "history_truncated": bool(truncated_sources),
        "history_truncated_sources": truncated_sources,
        "history_invoices": len(invoices),
        "history_returns": len(returns),
        "history_fbs_orders": len(fbs_orders),
        "history_finance_orders": len(finance),
        "history_invoice_pages": invoice_page_count,
        "history_return_pages": return_page_count,
        "history_fbs_pages": fbs_page_count,
        "history_finance_pages": finance_page_count,
        "history_invoice_detail_requests": 0,
        "history_return_detail_requests": 0,
    }
    if truncated_sources:
        return _MovementSnapshot((), (), (), (), base_status)

    active_invoices = [row for row in invoices if not _is_canceled(row)]
    uncategorized_returns = [
        row
        for row in returns
        if not _is_canceled(row)
        and not _status_code(_first(row, "type", "returnType"))
    ]
    if uncategorized_returns:
        raise ValueError("history_return_type_missing")
    active_returns = [
        row
        for row in returns
        if not _is_canceled(row)
        and _status_code(_first(row, "type", "returnType")) in RETURN_TYPES
    ]
    detail_semaphore = asyncio.Semaphore(HISTORY_DETAIL_CONCURRENCY)
    async def load_invoice_detail(invoice_id: int) -> Any:
        if cabinet_client is not None:
            return await _cabinet_call(
                lambda: warehouse_client.get_fbo_invoice_products(
                    shop_id,
                    invoice_id,
                    language=language,
                )
            )
        return await warehouse_client.get_fbo_invoice_products(
            shop_id,
            invoice_id,
        )

    async def load_return_detail(return_id: int) -> Any:
        if cabinet_client is not None:
            return await _cabinet_call(
                lambda: warehouse_client.get_return(
                    shop_id,
                    return_id,
                    language=language,
                )
            )
        return await warehouse_client.get_return(shop_id, return_id)

    invoice_details, return_details = await asyncio.gather(
        _load_details(
            active_invoices,
            load_invoice_detail,
            id_names=("id", "invoiceId"),
            semaphore=detail_semaphore,
        ),
        _load_details(
            active_returns,
            load_return_detail,
            id_names=("id", "returnId"),
            semaphore=detail_semaphore,
        ),
    )
    invoice_rows, invoice_requests = invoice_details
    return_rows, return_requests = return_details
    base_status["history_invoice_detail_requests"] = invoice_requests
    base_status["history_return_detail_requests"] = return_requests
    return _MovementSnapshot(
        tuple(invoice_rows),
        tuple(return_rows),
        tuple(fbs_orders),
        tuple(finance),
        base_status,
    )


def _walk_mappings(value: Any, *, max_depth: int = 8) -> Iterable[Mapping[str, Any]]:
    seen: set[int] = set()

    def walk(current: Any, depth: int) -> Iterable[Mapping[str, Any]]:
        if depth > max_depth:
            return
        if isinstance(current, Mapping):
            marker = id(current)
            if marker in seen:
                return
            seen.add(marker)
            yield current
            for nested in current.values():
                if isinstance(nested, (Mapping, list, tuple)):
                    yield from walk(nested, depth + 1)
        elif isinstance(current, (list, tuple)):
            marker = id(current)
            if marker in seen:
                return
            seen.add(marker)
            for nested in current:
                if isinstance(nested, (Mapping, list, tuple)):
                    yield from walk(nested, depth + 1)

    yield from walk(value, 0)


def _quantity(source: Mapping[str, Any], *names: str) -> int | None:
    value = _first(source, *names)
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if (
        not number.is_finite()
        or number < 0
        or number != number.to_integral_value()
    ):
        return None
    return int(number)


def _number(source: Mapping[str, Any], *names: str) -> float | None:
    value = _first(source, *names)
    if value is None or isinstance(value, bool):
        return None
    try:
        result = float(str(value).strip().replace(" ", "").replace(",", "."))
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) and result >= 0 else None


def _normal_text(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    return " ".join(text.split()).strip().casefold()


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    text = str(value).strip()
    try:
        number = Decimal(text)
    except (InvalidOperation, TypeError, ValueError):
        return text
    if number.is_finite() and number == number.to_integral_value():
        return str(int(number))
    return text


def _photo_key(value: Any) -> str:
    if isinstance(value, Mapping):
        value = _first(value, "photoKey", "key", "url", "src", "path")
    text = str(value or "").strip()
    if not text:
        return ""
    text = text.split("?", 1)[0].rstrip("/")
    if "images.uzum.uz/" in text:
        text = text.split("images.uzum.uz/", 1)[1]
    return text.split("/", 1)[0] if "/" in text else text


def _aliases(source: Mapping[str, Any]) -> tuple[str, ...]:
    aliases: list[str] = []

    def add(prefix: str, value: Any, *, normalize: bool = False) -> None:
        text = _normal_text(value) if normalize else _identifier(value)
        if text and text not in {"-", "—"}:
            alias = f"{prefix}:{text}"
            if alias not in aliases:
                aliases.append(alias)

    add("sku", _first(source, "skuId", "sku_id"))
    add("barcode", _first(source, "barcode", "barCode"))
    add(
        "seller",
        _first(source, "sellerItemCode", "seller_item_code", "article"),
        normalize=True,
    )
    photo = _first(source, "photoKey", "photo", "previewImage", "image")
    add("photo", _photo_key(photo), normalize=True)
    add(
        "title",
        _first(
            source,
            "skuFullTitle",
            "sku_full_title",
            "skuTitle",
            "sku_title",
            "c",
        ),
        normalize=True,
    )
    return tuple(aliases)


def _invoice_items(record: Mapping[str, Any]) -> Iterable[Mapping[str, Any]]:
    header = _first(record, "header", "inv")
    if isinstance(header, Mapping) and _is_canceled(header):
        return
    if not isinstance(header, Mapping) and _is_canceled(record):
        return
    detail = _first(record, "detail", "prods")
    root = detail if detail is not None else record
    yielded: set[int] = set()
    for mapping in _walk_mappings(root):
        nested = _first(mapping, "skuForInvoiceDtoList")
        if isinstance(nested, list):
            for item in nested:
                if isinstance(item, Mapping) and id(item) not in yielded:
                    yielded.add(id(item))
                    yield item
            continue
        if _first(mapping, "quantityAccepted") is not None and _aliases(mapping):
            if id(mapping) not in yielded:
                yielded.add(id(mapping))
                yield mapping


def _return_items(record: Mapping[str, Any]) -> Iterable[Mapping[str, Any]]:
    header = _first(record, "header", "ret")
    if isinstance(header, Mapping) and _is_canceled(header):
        return
    if not isinstance(header, Mapping) and _is_canceled(record):
        return
    detail = _first(record, "detail")
    root = detail if detail is not None else record
    yielded: set[int] = set()
    for mapping in _walk_mappings(root):
        nested = _first(mapping, "returnItems")
        if isinstance(nested, list):
            for item in nested:
                if isinstance(item, Mapping) and id(item) not in yielded:
                    yielded.add(id(item))
                    yield item
            continue
        if (
            _first(mapping, "packedAmount", "amount", "quantity") is not None
            and _aliases(mapping)
            and id(mapping) not in yielded
        ):
            yielded.add(id(mapping))
            yield mapping


def _order_items(order: Mapping[str, Any]) -> Iterable[Mapping[str, Any]]:
    nested = _first(order, "orderItems", "items")
    if isinstance(nested, list):
        for item in nested:
            if isinstance(item, Mapping):
                yield item
        return
    if _first(order, "amount", "quantity") is not None and _aliases(order):
        yield order


def _catalog(
    products: Iterable[Any],
    *,
    language: str,
) -> tuple[dict[str, dict[str, Any]], dict[str, set[str]], int]:
    catalog: dict[str, dict[str, Any]] = {}
    alias_index: dict[str, set[str]] = defaultdict(set)
    conflicts = 0
    for row in flatten_sku_rows(
        [item for item in products if isinstance(item, dict)],
        lang=language,
    ):
        raw = row.get("raw") if isinstance(row.get("raw"), Mapping) else {}
        combined = dict(raw)
        combined.update(
            {
                "sku_id": row.get("sku_id"),
                "barcode": row.get("barcode"),
                "seller_item_code": row.get("seller_item_code"),
                "sku_full_title": row.get("sku_full_title"),
                "sku_title": row.get("sku_title"),
            }
        )
        aliases = list(_aliases(combined))
        if not aliases:
            continue
        key = next(
            (
                alias
                for prefix in ("sku:", "barcode:", "seller:")
                for alias in aliases
                if alias.startswith(prefix)
            ),
            "",
        )
        if not key:
            product_id = _identifier(row.get("product_id")) or "unknown"
            title_alias = next(
                (alias for alias in aliases if alias.startswith("title:")),
                aliases[0],
            )
            key = f"product:{product_id}:{title_alias}"

        counters: dict[str, int | None] = {}
        required = {
            "sold": ("quantitySold",),
            "active": ("quantityActive",),
            "photo_studio": ("quantityOnPhotoStudio",),
            "archived": ("quantityArchived",),
            "returned": ("quantityReturned",),
            "defected": ("quantityDefected",),
        }
        for name, names in required.items():
            counters[name] = _quantity(raw, *names)
        for name, names in {
            "additional": ("quantityAdditional",),
            "pending": ("quantityPending",),
        }.items():
            value = _first(raw, *names)
            counters[name] = 0 if value is None else _quantity(raw, *names)
        complete = all(value is not None for value in counters.values())
        item = {
            **row,
            "raw": dict(raw),
            "aliases": aliases,
            "counters": counters,
            "complete": complete,
            "duplicate_conflict": False,
        }
        previous = catalog.get(key)
        if previous is None:
            catalog[key] = item
        else:
            if previous.get("counters") != counters:
                previous["duplicate_conflict"] = True
                previous["complete"] = False
                conflicts += 1
            merged_aliases = list(previous.get("aliases") or [])
            for alias in aliases:
                if alias not in merged_aliases:
                    merged_aliases.append(alias)
            previous["aliases"] = merged_aliases
            for field in (
                "product_id",
                "product_title",
                "sku_id",
                "sku_title",
                "sku_full_title",
                "barcode",
                "seller_item_code",
                "price",
                "commission",
            ):
                if previous.get(field) in (None, "", "—") and item.get(field) not in (
                    None,
                    "",
                    "—",
                ):
                    previous[field] = item.get(field)
        for alias in aliases:
            alias_index[alias].add(key)
    return catalog, alias_index, conflicts


def _resolve_alias(
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
) -> tuple[str | None, bool]:
    aliases = _aliases(source)
    for prefix_group in (
        ("sku:", "barcode:", "seller:"),
        ("photo:",),
        ("title:",),
    ):
        candidates: set[str] = set()
        for alias in aliases:
            if alias.startswith(prefix_group):
                candidates.update(alias_index.get(alias, set()))
        if len(candidates) == 1:
            return next(iter(candidates)), False
        if len(candidates) > 1:
            return None, True
    return None, False


def _timestamp(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        result = float(value)
    else:
        text = str(value).strip()
        try:
            result = float(text)
        except ValueError:
            try:
                parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
            except ValueError:
                return None
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=timezone.utc)
            return parsed.timestamp()
    if not math.isfinite(result) or result <= 0:
        return None
    return result / 1000.0 if result > 10_000_000_000 else result


def _compensated_status(source: Mapping[str, Any]) -> bool:
    status = _status_code(_first(source, "status", "orderStatus", "state"))
    return any(
        marker in status
        for marker in ("COMPENSAT", "REIMBURS", "REDEEM", "ВОЗМЕЩ")
    )


def reconcile_historical_fbo(
    products: Iterable[Any],
    invoices: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
    fbs_orders: Iterable[Mapping[str, Any]] = (),
    finance_orders: Iterable[Mapping[str, Any]] = (),
    movement_complete: bool = True,
    catalog_complete: bool = True,
    status_seed: Mapping[str, Any] | None = None,
    now: float | None = None,
) -> HistoricalLossResult:
    """Reconcile accepted FBO units against every known outbound/current state.

    A row is claim-eligible only when the four movement sources were loaded in
    full and every outbound line that can affect a current SKU was mapped.
    Stable IDs absent from the current catalogue are scoped out; ambiguous or
    identity-free movements still fail closed.
    """

    product_rows = [item for item in products if isinstance(item, Mapping)]
    invoice_rows = [dict(item) for item in invoices if isinstance(item, Mapping)]
    return_rows = [dict(item) for item in returns if isinstance(item, Mapping)]
    fbs_rows = [dict(item) for item in fbs_orders if isinstance(item, Mapping)]
    finance_rows = [dict(item) for item in finance_orders if isinstance(item, Mapping)]
    catalog, alias_index, duplicate_conflicts = _catalog(
        product_rows, language=language
    )

    accepted: defaultdict[str, int] = defaultdict(int)
    seller_returns: defaultdict[str, int] = defaultdict(int)
    fbs_sold: defaultdict[str, int] = defaultdict(int)
    buyer_returns: defaultdict[str, int] = defaultdict(int)
    compensated: defaultdict[str, int] = defaultdict(int)
    finance_prices: dict[str, tuple[float, float]] = {}
    invoice_unmatched: set[str] = set()
    invoice_orphans: set[str] = set()
    invoice_unmatched_samples: list[str] = []
    invoice_orphan_samples: list[str] = []
    outbound_unmatched = 0
    outbound_orphans = 0
    ambiguous_movements = 0
    invalid_movements = 0
    unmatched_sources: defaultdict[str, int] = defaultdict(int)
    orphan_sources: defaultdict[str, int] = defaultdict(int)
    unmatched_samples: list[str] = []
    orphan_samples: list[str] = []

    def movement_key(source: Mapping[str, Any]) -> str:
        return next(iter(_aliases(source)), "unknown")

    def stable_identity_state(source: Mapping[str, Any]) -> tuple[bool, bool]:
        aliases = [
            alias
            for alias in _aliases(source)
            if alias.startswith(
                ("sku:", "barcode:", "seller:", "product:", "productsku:")
            )
        ]
        candidates: set[str] = set()
        for alias in aliases:
            candidates.update(alias_index.get(alias, set()))
        return bool(aliases), bool(candidates)

    def movement_sample(source: Mapping[str, Any], source_name: str) -> str:
        parts = [source_name]
        for label, fields in (
            ("sku", ("skuId", "sku_id")),
            ("product", ("productId", "product_id")),
            ("barcode", ("barcode", "barCode")),
            ("seller", ("sellerItemCode", "seller_item_code", "article")),
        ):
            value = _identifier(_first(source, *fields))
            if value:
                parts.append(f"{label}={value[:60]}")
        title = _normal_text(
            _first(
                source,
                "skuFullTitle",
                "skuTitle",
                "skuCharValue",
                "characteristics",
            )
        )
        if title:
            parts.append(f"title={title[:80]}")
        return ",".join(parts)

    def resolve_outbound(
        source: Mapping[str, Any],
        source_name: str,
        *,
        required: bool = True,
    ) -> str | None:
        nonlocal outbound_unmatched, outbound_orphans, ambiguous_movements
        key, ambiguous = _resolve_alias(source, alias_index)
        if ambiguous:
            ambiguous_movements += 1
        if key is not None or not required:
            return key
        sample = movement_sample(source, source_name)
        stable_present, stable_matches = stable_identity_state(source)
        if stable_present and not stable_matches:
            # A stable identity missing from the current catalogue takes
            # precedence over weak title ambiguity caused by reused names.
            outbound_orphans += 1
            orphan_sources[source_name] += 1
            if len(orphan_samples) < 8:
                orphan_samples.append(sample)
        elif source_name == "finance" and not ambiguous:
            # Finance is optional support data (pending returns, compensation,
            # price), not the sales ledger. A title-only row that belongs to a
            # removed SKU must not invalidate every current SKU.
            outbound_orphans += 1
            orphan_sources[source_name] += 1
            if len(orphan_samples) < 8:
                orphan_samples.append(sample)
        elif ambiguous or not stable_present:
            outbound_unmatched += 1
            unmatched_sources[source_name] += 1
            if len(unmatched_samples) < 8:
                unmatched_samples.append(sample)
        else:
            outbound_unmatched += 1
            unmatched_sources[source_name] += 1
            if len(unmatched_samples) < 8:
                unmatched_samples.append(sample)
        return None

    for record in invoice_rows:
        for item in _invoice_items(record):
            amount = _quantity(item, "quantityAccepted")
            if amount is None:
                invalid_movements += 1
                continue
            if amount <= 0:
                continue
            key, ambiguous = _resolve_alias(item, alias_index)
            if ambiguous:
                ambiguous_movements += 1
            if key is None:
                sample = movement_sample(item, "invoices")
                stable_present, stable_matches = stable_identity_state(item)
                identity = movement_key(item)
                if stable_present and not stable_matches:
                    invoice_orphans.add(identity)
                    if len(invoice_orphan_samples) < 8:
                        invoice_orphan_samples.append(sample)
                else:
                    invoice_unmatched.add(identity)
                    if len(invoice_unmatched_samples) < 8:
                        invoice_unmatched_samples.append(sample)
                continue
            accepted[key] += amount

    for record in return_rows:
        for item in _return_items(record):
            packed = _quantity(item, "packedAmount")
            requested = _quantity(item, "amount", "quantity")
            amount = packed if packed is not None and packed > 0 else requested
            if amount is None:
                invalid_movements += 1
                outbound_unmatched += 1
                continue
            if amount <= 0:
                continue
            key = resolve_outbound(item, "returns")
            if key is None:
                continue
            seller_returns[key] += amount

    seen_fbs_orders: set[str] = set()
    fbs_order_ids: set[str] = set()
    for order_index, order in enumerate(fbs_rows):
        order_id = _identifier(
            _first(order, "id", "orderId", "customerOrderId")
        ) or f"row:{order_index}"
        scheme = _status_code(_first(order, "scheme"))
        dedupe_key = f"{scheme}:{order_id}"
        if dedupe_key in seen_fbs_orders:
            continue
        seen_fbs_orders.add(dedupe_key)
        if not order_id.startswith("row:"):
            fbs_order_ids.add(order_id)
        order_status = _status_code(_first(order, "status", "state"))
        if _is_canceled(order) or order_status not in FBS_NET_SALE_STATUSES:
            continue
        for item in _order_items(order):
            amount = _quantity(item, "amount", "quantity")
            if amount is None:
                invalid_movements += 1
                outbound_unmatched += 1
                continue
            if amount <= 0:
                continue
            key = resolve_outbound(item, "fbs")
            if key is None:
                continue
            fbs_sold[key] += amount

    current_time = float(now if now is not None else time.time())
    grace_cutoff = current_time - BUYER_RETURN_GRACE_DAYS * 86_400
    finance_cutoff = current_time - HISTORY_FINANCE_KEEP_DAYS * 86_400
    seen_finance_rows: set[str] = set()
    finance_support_rows = 0
    finance_return_units = 0
    finance_cancelled_rows = 0
    for index, item in enumerate(finance_rows):
        row_id = _identifier(_first(item, "id"))
        if row_id:
            dedupe_key = f"id:{row_id}"
        else:
            dedupe_key = "row:" + "|".join(
                (
                    _identifier(_first(item, "orderId", "order_id")),
                    _identifier(_first(item, "productId", "product_id")),
                    _normal_text(_first(item, "skuTitle", "skuFullTitle")),
                    _identifier(_first(item, "dateIssued", "date")),
                    _identifier(_first(item, "amount", "quantity")),
                    _identifier(_first(item, "amountReturns", "returnAmount")),
                    str(index) if not item else "",
                )
            )
        if dedupe_key in seen_finance_rows:
            continue
        seen_finance_rows.add(dedupe_key)
        if _is_canceled(item):
            finance_cancelled_rows += 1
            continue
        amount_returns = _quantity(item, "amountReturns", "returnAmount")
        amount = _quantity(item, "amount", "quantity")
        price = _number(item, "sellerPrice", "sellPrice", "price")
        event_time = _timestamp(_first(item, "dateIssued", "date", "createdAt"))
        finance_order_id = _identifier(_first(item, "orderId", "order_id"))
        belongs_to_fbs = bool(
            finance_order_id and finance_order_id in fbs_order_ids
        )
        relevant_return = bool(
            amount_returns
            and not belongs_to_fbs
            and (event_time is None or event_time >= grace_cutoff)
        )
        relevant_compensation = _compensated_status(item) and bool(
            (amount or 0) > 0 or (amount_returns or 0) > 0
        )
        relevant_price = bool(
            price and (event_time is None or event_time >= finance_cutoff)
        )
        if not (relevant_return or relevant_compensation or relevant_price):
            continue
        key = resolve_outbound(
            item,
            "finance",
            required=bool(relevant_return or relevant_compensation),
        )
        if key is None:
            continue
        finance_support_rows += 1
        if relevant_return:
            buyer_returns[key] += int(amount_returns or 0)
            finance_return_units += int(amount_returns or 0)
        if relevant_compensation:
            compensated[key] += max(int(amount or 0), int(amount_returns or 0))
        if relevant_price and price is not None:
            timestamp = event_time or 0.0
            previous = finance_prices.get(key)
            if previous is None or timestamp >= previous[0]:
                finance_prices[key] = (timestamp, price)

    provisional_rows: list[dict[str, Any]] = []
    accepted_skus = len(accepted)
    complete_skus = 0
    inconsistent_skus = 0
    balance_reasons: defaultdict[str, int] = defaultdict(int)
    diagnostic_rows = 0
    diagnostic_units = 0
    for key, accepted_qty in accepted.items():
        item = catalog.get(key)
        if item is None:
            inconsistent_skus += 1
            balance_reasons["catalog_row_missing"] += 1
            continue
        if not item.get("complete"):
            inconsistent_skus += 1
            balance_reasons["stock_counters_incomplete"] += 1
            continue
        if item.get("duplicate_conflict"):
            inconsistent_skus += 1
            balance_reasons["duplicate_catalog_conflict"] += 1
            continue
        counters = item.get("counters") or {}
        sold = int(counters.get("sold") or 0)
        sku_fbs = int(fbs_sold.get(key) or 0)
        if sku_fbs > sold:
            inconsistent_skus += 1
            balance_reasons["terminal_fbs_gt_total_sold"] += 1
            continue
        # Uzum documents quantitySold as the total number of sold SKU units.
        # quantityReturned is a separate cumulative diagnostic counter; it is
        # not subtracted here because doing so counts returned units twice.
        # Completed FBS/DBS units are removed from the total to isolate FBO.
        fbo_sold = sold - sku_fbs
        current_stock = sum(
            int(counters.get(name) or 0)
            for name in (
                "active",
                "photo_studio",
                "archived",
                "defected",
                "additional",
                "pending",
            )
        )
        returned_qty = int(seller_returns.get(key) or 0)
        buyer_return_qty = int(buyer_returns.get(key) or 0)
        compensated_qty = int(compensated.get(key) or 0)
        accounted = (
            fbo_sold
            + current_stock
            + returned_qty
            + buyer_return_qty
            + compensated_qty
        )
        if accounted > accepted_qty:
            inconsistent_skus += 1
            balance_reasons["accounted_gt_accepted"] += 1
            continue
        complete_skus += 1
        balance_reasons["complete"] += 1
        gap = accepted_qty - accounted
        if gap <= 0:
            continue
        diagnostic_rows += 1
        diagnostic_units += gap
        price = finance_prices.get(key, (0.0, 0.0))[1] or item.get("price")
        provisional_rows.append(
            {
                "sku_key": key,
                "product_id": item.get("product_id"),
                "product_title": item.get("product_title"),
                "sku_id": item.get("sku_id"),
                "sku_title": item.get("sku_title"),
                "sku_full_title": item.get("sku_full_title"),
                "barcode": item.get("barcode"),
                "seller_item_code": item.get("seller_item_code"),
                "price": price,
                "commission": item.get("commission"),
                "accepted": accepted_qty,
                "sold": sold,
                "gross_sold": sold,
                "buyer_returned": int(counters.get("returned") or 0),
                "net_sold": sold,
                "fbs_sold": sku_fbs,
                "fbs_net_sold": sku_fbs,
                "fbo_sold": fbo_sold,
                "fbo_net_sold": fbo_sold,
                "current_stock": current_stock,
                "seller_returns": returned_qty,
                "buyer_returns_in_transit": buyer_return_qty,
                "compensated": compensated_qty,
                "accounted": accounted,
                "gap": gap,
                "missing": gap,
                "defected": 0,
                "confirmed_loss": False,
                "claim_eligible": True,
                "reconciliation_complete": True,
                "evidence_level": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "source_filters": ["HISTORICAL_FBO"],
                "loss_all_time": True,
                "loss_only": True,
            }
        )

    mapping_complete = (
        outbound_unmatched == 0
        and invalid_movements == 0
        and not invoice_unmatched
    )
    sku_diagnostics: list[dict[str, Any]] = []
    for key, item in catalog.items():
        counters = item.get("counters") or {}
        accepted_qty = int(accepted.get(key) or 0)
        sold_value = counters.get("sold")
        required_stock_values = [
            counters.get(name)
            for name in (
                "active",
                "photo_studio",
                "archived",
                "defected",
                "additional",
                "pending",
            )
        ]
        counters_complete = bool(
            sold_value is not None
            and all(value is not None for value in required_stock_values)
        )
        total_sold = int(sold_value or 0)
        terminal_fbs = int(fbs_sold.get(key) or 0)
        fbo_sold = total_sold - terminal_fbs
        current_stock = sum(int(value or 0) for value in required_stock_values)
        seller_returned = int(seller_returns.get(key) or 0)
        pending_return = int(buyer_returns.get(key) or 0)
        compensated_qty = int(compensated.get(key) or 0)
        accounted = (
            fbo_sold
            + current_stock
            + seller_returned
            + pending_return
            + compensated_qty
        )
        if accepted_qty <= 0:
            reason = "accepted_baseline_missing"
        elif not counters_complete:
            reason = "stock_counters_incomplete"
        elif item.get("duplicate_conflict"):
            reason = "duplicate_catalog_conflict"
        elif terminal_fbs > total_sold:
            reason = "terminal_fbs_gt_total_sold"
        elif accounted > accepted_qty:
            reason = "accounted_gt_accepted"
        elif not movement_complete:
            reason = "movement_incomplete"
        elif not catalog_complete:
            reason = "catalog_incomplete"
        elif not mapping_complete:
            reason = "movement_mapping_incomplete"
        else:
            reason = "complete"
        complete = reason == "complete"
        sku_diagnostics.append(
            {
                "sku_key": key,
                "product_id": item.get("product_id"),
                "sku_id": item.get("sku_id"),
                "barcode": item.get("barcode"),
                "seller_item_code": item.get("seller_item_code"),
                "product_title": item.get("product_title"),
                "sku_title": item.get("sku_title"),
                "accepted": accepted_qty,
                "total_sold": total_sold,
                "buyer_returned_counter": int(counters.get("returned") or 0),
                "terminal_fbs_dbs": terminal_fbs,
                "fbo_sold": fbo_sold,
                "current_stock": current_stock,
                "seller_returns": seller_returned,
                "buyer_returns_in_transit": pending_return,
                "compensated": compensated_qty,
                "accounted": accounted,
                "calculated_missing": (
                    max(0, accepted_qty - accounted) if complete else 0
                ),
                "complete": complete,
                "reason": reason,
            }
        )

    inputs_complete = bool(movement_complete and catalog_complete)
    scope_complete = bool(
        accepted_skus > 0
        and complete_skus == accepted_skus
        and inconsistent_skus == 0
    )
    # Positive rows from fully reconciled SKUs remain usable even when another
    # SKU is quarantined.  A zero is authoritative only for a complete scope.
    authoritative = bool(
        inputs_complete and mapping_complete and complete_skus > 0
    )
    zero_authoritative = bool(authoritative and scope_complete)
    if not movement_complete:
        error = str((status_seed or {}).get("history_error") or "movement_incomplete")
    elif not catalog_complete:
        error = "catalog_incomplete"
    elif invalid_movements:
        error = "invalid_movement_quantity"
    elif outbound_unmatched:
        error = "outbound_sku_mapping_incomplete"
    elif invoice_unmatched:
        error = "invoice_sku_mapping_incomplete"
    elif accepted_skus <= 0:
        error = "accepted_baseline_empty"
    elif not scope_complete:
        error = "accepted_sku_balance_incomplete"
    else:
        error = ""

    rows = provisional_rows if authoritative else []
    rows.sort(
        key=lambda row: (
            -int(row.get("missing") or 0),
            str(row.get("product_title") or "").casefold(),
            str(row.get("sku_id") or row.get("barcode") or ""),
        )
    )
    status = dict(status_seed or {})
    status.update(
        {
            "history_attempted": True,
            "history_sources_loaded": bool(movement_complete),
            "history_catalog_complete": bool(catalog_complete),
            "history_available": authoritative,
            "history_authoritative": authoritative,
            "history_zero_authoritative": zero_authoritative,
            "history_model_supported": True,
            "history_scan_skipped_reason": "",
            "history_error": error,
            "history_shop_id": int(shop_id),
            "history_formula_version": 7,
            "history_mapping_strategy": "r65_documented_counter_fbo_ledger",
            "history_current_products": len(product_rows),
            "history_current_skus": len(catalog),
            "history_accepted_skus": accepted_skus,
            "history_complete_skus": complete_skus,
            "history_inconsistent_skus": inconsistent_skus,
            "history_scope_complete": scope_complete,
            "history_catalog_duplicate_conflicts": duplicate_conflicts,
            "history_balance_reason_counts": dict(sorted(balance_reasons.items())),
            "history_missing_invoice_skus": len(invoice_unmatched),
            "history_orphan_invoice_skus": len(invoice_orphans),
            "history_invoice_unmatched_samples": invoice_unmatched_samples,
            "history_invoice_orphan_samples": invoice_orphan_samples,
            "history_unmatched_outbound_rows": outbound_unmatched,
            "history_orphan_outbound_rows": outbound_orphans,
            "history_unmatched_outbound_by_source": dict(
                sorted(unmatched_sources.items())
            ),
            "history_orphan_outbound_by_source": dict(
                sorted(orphan_sources.items())
            ),
            "history_unmatched_samples": unmatched_samples,
            "history_orphan_samples": orphan_samples,
            "history_ambiguous_movements": ambiguous_movements,
            "history_invalid_movements": invalid_movements,
            "history_finance_support_rows": finance_support_rows,
            "history_finance_return_units": finance_return_units,
            "history_finance_cancelled_rows": finance_cancelled_rows,
            "history_candidate_rows": len(rows),
            "history_candidate_units": sum(int(row["missing"]) for row in rows),
            "history_diagnostic_rows": diagnostic_rows,
            "history_diagnostic_units": diagnostic_units,
            "history_sku_diagnostics": sku_diagnostics,
        }
    )
    return HistoricalLossResult(rows, status)


async def load_historical_fbo_losses(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    *,
    max_pages: int = HISTORY_MAX_PAGES,
    catalog_complete: bool = True,
    cabinet_client: Any | None = None,
) -> HistoricalLossResult:
    """Load a cached movement snapshot and reconcile it with fresh SKU counters."""

    product_rows = list(products)
    language = str(getattr(client, "language", "ru") or "ru")
    key = (
        _client_scope(client),
        _client_scope(cabinet_client) if cabinet_client is not None else "none",
        int(shop_id),
        int(max_pages),
        language.lower(),
    )
    snapshot = _cache_get(key)
    cache_hit = snapshot is not None
    try:
        if snapshot is None:
            lock = _LOCKS.setdefault(key, asyncio.Lock())
            async with lock:
                snapshot = _cache_get(key)
                cache_hit = snapshot is not None
                if snapshot is None:
                    snapshot = await _load_movement_snapshot(
                        client,
                        int(shop_id),
                        max_pages=max_pages,
                        language=language,
                        cabinet_client=cabinet_client,
                    )
                    _cache_put(key, snapshot)
    except Exception as error:  # noqa: BLE001 - external APIs must fail closed
        source = error.source if isinstance(error, _HistorySourceError) else "unknown"
        error_type = (
            error.error_type if isinstance(error, _HistorySourceError) else type(error).__name__
        )
        status = error.status if isinstance(error, _HistorySourceError) else 0
        error_code = error.code if isinstance(error, _HistorySourceError) else error_type
        LOGGER.warning(
            "Historical FBO reconciliation unavailable shop=%s source=%s "
            "error_type=%s status=%s",
            shop_id,
            source,
            error_type,
            status or "none",
        )
        return HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_authoritative": False,
                "history_error": error_code,
                "history_error_source": source,
                "history_error_type": error_type,
                "history_error_status": status,
                "history_truncated": False,
                "history_cache_hit": False,
                "history_current_products": sum(
                    1 for item in product_rows if isinstance(item, Mapping)
                ),
                "history_candidate_rows": 0,
                "history_candidate_units": 0,
            },
        )

    assert snapshot is not None
    result = reconcile_historical_fbo(
        product_rows,
        snapshot.invoices,
        snapshot.returns,
        shop_id=int(shop_id),
        language=language,
        fbs_orders=snapshot.fbs_orders,
        finance_orders=snapshot.finance_orders,
        movement_complete=bool(snapshot.status.get("history_available")),
        catalog_complete=catalog_complete,
        status_seed=snapshot.status,
    )
    result.status["history_cache_hit"] = cache_hit
    LOGGER.info(
        "Historical FBO reconciliation completed shop=%s invoices=%s returns=%s "
        "fbs_orders=%s finance_orders=%s accepted_skus=%s complete_skus=%s "
        "inconsistent_skus=%s invoice_unmatched=%s invoice_orphans=%s "
        "rows=%s units=%s cache_hit=%s authoritative=%s formula_version=%s "
        "error=%s",
        shop_id,
        int(result.status.get("history_invoices") or 0),
        int(result.status.get("history_returns") or 0),
        int(result.status.get("history_fbs_orders") or 0),
        int(result.status.get("history_finance_orders") or 0),
        int(result.status.get("history_accepted_skus") or 0),
        int(result.status.get("history_complete_skus") or 0),
        int(result.status.get("history_inconsistent_skus") or 0),
        int(result.status.get("history_missing_invoice_skus") or 0),
        int(result.status.get("history_orphan_invoice_skus") or 0),
        len(result.rows),
        sum(int(row.get("missing") or 0) for row in result.rows),
        cache_hit,
        bool(result.status.get("history_authoritative")),
        int(result.status.get("history_formula_version") or 0),
        str(result.status.get("history_error") or "none"),
    )
    return result


async def merge_historical_fbo_fallback(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
    *,
    catalog_complete: bool = True,
    cabinet_client: Any | None = None,
) -> HistoricalLossResult:
    """Merge complete historical gaps while preserving stronger official rows."""

    result = await load_historical_fbo_losses(
        client,
        shop_id,
        products,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    scan_status.update(result.status)
    if not result.status.get("history_authoritative"):
        return result

    for source in result.rows:
        row = dict(source)
        key = row_key(row)
        current = merged.get(key)
        if current is None:
            merged[key] = row
            continue
        historical_gap = int(row.get("missing") or 0)
        official_gap = int(current.get("missing") or 0)
        current_evidence = str(
            current.get("missing_source")
            or current.get("data_source")
            or ""
        )
        current_balance_is_primary = bool(
            official_gap > 0
            and current_evidence
            in {
                "calculated_fbo_balance",
                "seller_openapi",
                "manager_cabinet",
            }
        )
        current["historical_gap"] = historical_gap
        current["historical_accepted"] = row.get("accepted")
        current["historical_accounted"] = row.get("accounted")
        if historical_gap > official_gap and not current_balance_is_primary:
            preserved_defected = int(current.get("defected") or 0)
            preserved_defected_source = current.get("defected_source")
            for field, value in row.items():
                if field != "source_filters":
                    current[field] = value
            current["missing"] = historical_gap
            if preserved_defected > int(current.get("defected") or 0):
                current["defected"] = preserved_defected
                current["defected_source"] = preserved_defected_source
        source_filters = list(current.get("source_filters") or [])
        if "HISTORICAL_FBO" not in source_filters:
            source_filters.append("HISTORICAL_FBO")
        current["source_filters"] = source_filters

    usable_result = bool(result.rows) or bool(
        result.status.get("history_zero_authoritative")
    )
    if not usable_result:
        return result

    # A complete zero is data too: it must clear stale snapshots and prevent
    # the caller from falling back to an older positive quantity.
    scan_status["missing_data_available"] = True
    current_source = str(scan_status.get("missing_source") or "unavailable")
    if current_source == "unavailable":
        scan_status["missing_source"] = "historical_fbo_reconciliation"
    elif current_source != "historical_fbo_reconciliation":
        scan_status["missing_source"] = "mixed"
    scan_status["cabinet_access_required"] = False
    return result


async def merge_historical_fbo_report(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Iterable[str],
    cabinet_client: Any | None = None,
) -> list[str]:
    """Merge the R65 documented-counter ledger into a production report."""

    remaining = [str(value) for value in unavailable_filters]
    catalog_complete = bool(
        successful_filters == total_filters
        and not scan_status.get("truncated_filters")
    )
    result = await merge_historical_fbo_fallback(
        client,
        shop_id,
        products,
        scan_status,
        merged,
        row_key,
        catalog_complete=catalog_complete,
        cabinet_client=cabinet_client,
    )
    usable_result = bool(result.rows) or bool(
        result.status.get("history_zero_authoritative")
    )
    return [] if usable_result else remaining
