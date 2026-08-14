from __future__ import annotations

"""R72 incremental cache for Seller OpenAPI invoice product details.

R71 reads accepted invoice headers first and then calls
``/v1/shop/{shop}/invoice/products`` for each accepted invoice.  On a large
shop that can legitimately take longer than the admin diagnostic deadline
because Seller API requests are throttled per token.  R71's snapshot cache is
only written after every invoice detail is loaded, so cancellation discarded
all completed work.

R72 caches each successful invoice detail immediately.  A retry or a second
report in the same process therefore resumes from the first unfinished invoice
instead of repeating hundreds of immutable accepted-invoice reads.
"""

import asyncio
import logging
import time
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any

FORMULA_VERSION = 14
MAPPING_STRATEGY = "r72_incremental_invoice_detail_cache"
DETAIL_CACHE_TTL_SECONDS = 24 * 60 * 60
DETAIL_CACHE_MAX_ENTRIES = 4096
PROGRESS_EVERY_CALLS = 25
PROGRESS_EVERY_SECONDS = 30.0
LOGGER = logging.getLogger("loss_history.r72")


@dataclass(frozen=True)
class _DetailCacheEntry:
    created: float
    payload: Any


_DetailKey = tuple[str, int, int, str]
_DETAIL_CACHE: dict[_DetailKey, _DetailCacheEntry] = {}
_DETAIL_LOCKS: dict[_DetailKey, asyncio.Lock] = {}


def _nonempty_payload(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, Mapping):
        return bool(value)
    if isinstance(value, (list, tuple, set, frozenset)):
        return bool(value)
    if isinstance(value, (bytes, bytearray, memoryview, str)):
        return bool(value)
    return True


def _prune() -> None:
    now = time.monotonic()
    expired = [
        key
        for key, entry in _DETAIL_CACHE.items()
        if now - entry.created > DETAIL_CACHE_TTL_SECONDS
    ]
    for key in expired:
        _DETAIL_CACHE.pop(key, None)
        _DETAIL_LOCKS.pop(key, None)
    while len(_DETAIL_CACHE) > DETAIL_CACHE_MAX_ENTRIES:
        oldest = min(_DETAIL_CACHE, key=lambda key: _DETAIL_CACHE[key].created)
        _DETAIL_CACHE.pop(oldest, None)
        _DETAIL_LOCKS.pop(oldest, None)


def clear_detail_cache() -> None:
    """Explicit maintenance hook; normal report force-refresh must not call it."""

    _DETAIL_CACHE.clear()
    _DETAIL_LOCKS.clear()


def detail_cache_size() -> int:
    _prune()
    return len(_DETAIL_CACHE)


class CachedInvoiceDetailClient:
    """Transparent UzumClient proxy with per-accepted-invoice detail caching."""

    def __init__(self, legacy: Any, client: Any, shop_id: int) -> None:
        self._legacy = legacy
        self._client = client
        self._shop_id = int(shop_id)
        self.cache_hits = 0
        self.cache_misses = 0
        self.api_calls = 0
        self.completed = 0
        self.started = time.monotonic()
        self._last_progress = self.started

    def __getattr__(self, name: str) -> Any:
        return getattr(self._client, name)

    def _key(self, shop_id: int, invoice_id: int) -> _DetailKey:
        scope = str(self._legacy._client_scope(self._client))
        language = str(getattr(self._client, "language", "ru") or "ru").lower()
        return (scope, int(shop_id), int(invoice_id), language)

    def _cached(self, key: _DetailKey) -> Any | None:
        entry = _DETAIL_CACHE.get(key)
        if entry is None:
            return None
        if time.monotonic() - entry.created > DETAIL_CACHE_TTL_SECONDS:
            _DETAIL_CACHE.pop(key, None)
            _DETAIL_LOCKS.pop(key, None)
            return None
        return entry.payload

    def _progress(self, shop_id: int) -> None:
        now = time.monotonic()
        if (
            self.completed % PROGRESS_EVERY_CALLS != 0
            and now - self._last_progress < PROGRESS_EVERY_SECONDS
        ):
            return
        self._last_progress = now
        LOGGER.info(
            "R72 invoice detail progress shop=%s completed=%s cache_hits=%s "
            "cache_misses=%s api_calls=%s elapsed_seconds=%.1f cache_size=%s",
            int(shop_id),
            self.completed,
            self.cache_hits,
            self.cache_misses,
            self.api_calls,
            now - self.started,
            len(_DETAIL_CACHE),
        )

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int) -> Any:
        normalized_shop = int(shop_id)
        normalized_invoice = int(invoice_id)
        key = self._key(normalized_shop, normalized_invoice)
        cached = self._cached(key)
        if cached is not None:
            self.cache_hits += 1
            self.completed += 1
            self._progress(normalized_shop)
            return cached

        self.cache_misses += 1
        lock = _DETAIL_LOCKS.setdefault(key, asyncio.Lock())
        async with lock:
            cached = self._cached(key)
            if cached is not None:
                self.cache_hits += 1
                self.completed += 1
                self._progress(normalized_shop)
                return cached

            self.api_calls += 1
            payload = await self._client.get_fbo_invoice_products(
                normalized_shop,
                normalized_invoice,
            )
            # Do not poison the cache with an empty/error-shaped response. R71
            # will fail closed and the next attempt is allowed to query Uzum
            # again instead of replaying a transient empty payload.
            if _nonempty_payload(payload):
                _DETAIL_CACHE[key] = _DetailCacheEntry(
                    created=time.monotonic(),
                    payload=payload,
                )
                _prune()
            self.completed += 1
            self._progress(normalized_shop)
            return payload


def _apply_metrics(status: dict[str, Any], proxy: CachedInvoiceDetailClient) -> None:
    status["history_formula_version"] = FORMULA_VERSION
    status["history_mapping_strategy"] = MAPPING_STRATEGY
    status["history_invoice_detail_cache_hits"] = int(proxy.cache_hits)
    status["history_invoice_detail_cache_misses"] = int(proxy.cache_misses)
    status["history_invoice_detail_api_calls"] = int(proxy.api_calls)
    status["history_invoice_detail_completed"] = int(proxy.completed)
    status["history_invoice_detail_cache_size"] = detail_cache_size()


async def merge_invoice_product_report(
    r67: Any,
    r70: Any,
    r71: Any,
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
) -> list[str]:
    proxy = CachedInvoiceDetailClient(legacy, client, int(shop_id))
    try:
        remaining = await r71.merge_invoice_product_report(
            r67,
            r70,
            legacy,
            identity,
            proxy,
            int(shop_id),
            products,
            scan_status,
            merged,
            row_key,
            successful_filters=successful_filters,
            total_filters=total_filters,
            unavailable_filters=unavailable_filters,
        )
    finally:
        # Even on cancellation/timeout, successful detail calls have already
        # been saved one-by-one. Emit progress so the next attempt can prove it
        # is resuming rather than starting from zero.
        _apply_metrics(scan_status, proxy)
        LOGGER.info(
            "R72 invoice detail cache shop=%s completed=%s cache_hits=%s "
            "cache_misses=%s api_calls=%s cache_size=%s elapsed_seconds=%.1f",
            int(shop_id),
            proxy.completed,
            proxy.cache_hits,
            proxy.cache_misses,
            proxy.api_calls,
            detail_cache_size(),
            time.monotonic() - proxy.started,
        )
    _apply_metrics(scan_status, proxy)
    return remaining
