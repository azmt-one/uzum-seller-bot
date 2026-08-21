from __future__ import annotations

"""R99 fail-safe Finance pagination accelerator for manager loss history only.

The live manager loss diagnostic has scanned more than 15k finance rows through
~150 sequential pages because the legacy loss loader requests 100 rows per
page. ``UzumCabinetClient.get_finance_orders`` already accepts up to 1000 rows,
but blindly changing the global page size is unsafe: a server may silently clamp
responses while omitting pagination metadata, which could make a short first
page look terminal and truncate history.

R99 therefore sits only under R98's manager-loss auxiliary loader. On the first
legacy Finance page request it tries to prove a complete fast scan with size
1000. If proof succeeds, the exact same rows are served back to the unchanged
legacy loader as synthetic 100-row pages. If proof is ambiguous or internally
contradictory, fast mode is discarded and every requested page is delegated to
the original 100-row transport. No seller/hybrid path or shared cabinet method
is modified.
"""

import asyncio
import logging
import math
from collections.abc import Mapping
from dataclasses import replace
from typing import Any

from . import r98_dbs_status_scope as _r98

POLICY_VERSION = 99
SOURCE_MODE = "manager_finance_adaptive_1000_with_safe_100_fallback"
FAST_PAGE_SIZE = 1000
SAFE_PAGE_SIZE_MAX = 100
LOGGER = logging.getLogger("loss_history.r99")

_ORIGINAL_MANAGER_AUXILIARY_LOADER = (
    _r98._ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT
)
_INSTALLED = False
_LOGGED = False


def _int_value(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = int(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if number >= 0 else None


def _pagination_metadata(legacy: Any, payload: Any) -> dict[str, Any]:
    """Read only explicit pagination evidence; do not infer from field names."""

    result: dict[str, Any] = {
        "has_next": None,
        "last": None,
        "total_pages": None,
        "total_rows": None,
    }
    for mapping in legacy._walk_mappings(payload, max_depth=4):
        if result["has_next"] is None:
            value = legacy._first(mapping, "hasNext", "has_next")
            if isinstance(value, bool):
                result["has_next"] = value
        if result["last"] is None:
            value = legacy._first(mapping, "last", "isLast", "is_last")
            if isinstance(value, bool):
                result["last"] = value
        if result["total_pages"] is None:
            value = legacy._quantity(mapping, "totalPages", "pageCount", "pages")
            parsed = _int_value(value)
            if parsed is not None:
                result["total_pages"] = parsed
        if result["total_rows"] is None:
            value = legacy._quantity(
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
            parsed = _int_value(value)
            if parsed is not None:
                result["total_rows"] = parsed
    return result


def _decision(
    *,
    metadata: Mapping[str, Any],
    page: int,
    page_rows: int,
    loaded_rows: int,
    fast_page_size_proven: bool,
) -> tuple[str, str]:
    """Return (continue|complete|fallback, reason)."""

    total_rows = _int_value(metadata.get("total_rows"))
    has_next = metadata.get("has_next")
    last = metadata.get("last")
    total_pages = _int_value(metadata.get("total_pages"))

    # A total row count is the strongest completeness evidence. Never accept a
    # result whose accumulated rows exceed the server's own total.
    if total_rows is not None:
        if loaded_rows > total_rows:
            return "fallback", "loaded_rows_exceed_total"
        if loaded_rows == total_rows:
            return "complete", "total_rows_reached"
        if page_rows <= 0:
            return "fallback", "empty_before_total_rows"
        return "continue", "total_rows_remaining"

    if isinstance(has_next, bool):
        if has_next:
            return (
                ("continue", "has_next_true")
                if page_rows > 0
                else ("fallback", "empty_with_has_next")
            )
        return "complete", "has_next_false"

    if isinstance(last, bool):
        if last:
            return "complete", "last_true"
        return (
            ("continue", "last_false")
            if page_rows > 0
            else ("fallback", "empty_not_last")
        )

    # totalPages is safe for a partial terminal page only after at least one
    # full 1000-row response proved that the server actually honours size=1000.
    if total_pages is not None:
        if total_pages == 0:
            return (
                ("complete", "total_pages_zero")
                if page_rows == 0
                else ("fallback", "rows_with_zero_total_pages")
            )
        if page + 1 < total_pages:
            if page_rows == FAST_PAGE_SIZE:
                return "continue", "total_pages_more_fast_size_proven"
            return "fallback", "short_nonterminal_total_pages"
        if page + 1 == total_pages:
            if page_rows == FAST_PAGE_SIZE or fast_page_size_proven:
                return "complete", "total_pages_terminal"
            return "fallback", "unproven_single_partial_total_pages"
        return "fallback", "page_exceeds_total_pages"

    # With no metadata, one full requested page proves only that another probe
    # is safe. A later partial page is terminal only if size=1000 was already
    # proven by an earlier full page. A short first page is ambiguous because
    # the server might have silently clamped to 100.
    if page_rows == FAST_PAGE_SIZE:
        return "continue", "full_fast_page_no_metadata"
    if page_rows == 0:
        return (
            ("complete", "empty_after_fast_size_proven")
            if fast_page_size_proven
            else ("fallback", "empty_unproven_fast_size")
        )
    if fast_page_size_proven:
        return "complete", "partial_after_fast_size_proven"
    return "fallback", "short_first_page_without_metadata"


class ManagerFinancePagingProxy:
    """Transparent manager proxy that accelerates only all-time Finance pages."""

    history_source_kind = "manager_cabinet"

    def __init__(self, legacy: Any, client: Any, shop_id: int) -> None:
        self._legacy = legacy
        self._client = client
        self._shop_id = int(shop_id)
        self._lock = asyncio.Lock()
        self._fast_rows: list[dict[str, Any]] | None = None
        self._fast_disabled = False
        self.mode = "not_used"
        self.fallback_reason = ""
        self.fast_network_pages = 0
        self.safe_network_pages = 0
        self.fast_rows = 0

    def __getattr__(self, name: str) -> Any:
        return getattr(self._client, name)

    async def _fast_scan(self) -> tuple[list[dict[str, Any]] | None, str]:
        rows: list[dict[str, Any]] = []
        fast_page_size_proven = False
        max_pages = int(self._legacy.HISTORY_FINANCE_MAX_PAGES)

        for page in range(max_pages):
            payload = await self._client.get_finance_orders(
                shop_id=self._shop_id,
                page=page,
                size=FAST_PAGE_SIZE,
                group=False,
            )
            self.fast_network_pages += 1
            page_rows = self._legacy._top_rows(payload)
            if len(page_rows) == FAST_PAGE_SIZE:
                fast_page_size_proven = True
            rows.extend(page_rows)
            metadata = _pagination_metadata(self._legacy, payload)
            action, reason = _decision(
                metadata=metadata,
                page=page,
                page_rows=len(page_rows),
                loaded_rows=len(rows),
                fast_page_size_proven=fast_page_size_proven,
            )
            if action == "complete":
                return rows, reason
            if action == "fallback":
                return None, reason

        return None, "fast_max_pages_reached"

    def _synthetic_page(self, *, page: int, size: int) -> dict[str, Any]:
        rows = self._fast_rows or []
        normalized_size = max(1, int(size))
        normalized_page = max(0, int(page))
        start = normalized_page * normalized_size
        end = start + normalized_size
        chunk = rows[start:end]
        total_pages = (
            math.ceil(len(rows) / normalized_size) if rows else 0
        )
        return {
            "payload": {
                "orders": [dict(row) for row in chunk],
                "totalElements": len(rows),
                "totalPages": total_pages,
                "page": normalized_page,
                "size": normalized_size,
            }
        }

    async def get_finance_orders(
        self,
        *,
        shop_id: int | None = None,
        shop_ids: list[int] | tuple[int, ...] | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
        page: int = 0,
        size: int = 1000,
        group: bool | None = False,
    ) -> Any:
        resolved_ids = [int(value) for value in (shop_ids or ())]
        if shop_id is not None and int(shop_id) not in resolved_ids:
            resolved_ids.append(int(shop_id))

        eligible = bool(
            resolved_ids == [self._shop_id]
            and date_from is None
            and date_to is None
            and group in {False, None}
        )
        if not eligible:
            return await self._client.get_finance_orders(
                shop_id=shop_id,
                shop_ids=shop_ids,
                date_from=date_from,
                date_to=date_to,
                page=page,
                size=size,
                group=group,
            )

        if self._fast_rows is not None:
            return self._synthetic_page(page=page, size=size)
        if self._fast_disabled:
            self.safe_network_pages += 1
            return await self._client.get_finance_orders(
                shop_id=self._shop_id,
                page=page,
                size=size,
                group=False,
            )

        async with self._lock:
            if self._fast_rows is None and not self._fast_disabled:
                fast_rows, reason = await self._fast_scan()
                if fast_rows is None:
                    self._fast_disabled = True
                    self.mode = "safe_passthrough"
                    self.fallback_reason = reason
                    LOGGER.warning(
                        "LOSS_R99_FINANCE_FAST_FALLBACK shop=%s reason=%s "
                        "probe_pages=%s",
                        self._shop_id,
                        reason,
                        self.fast_network_pages,
                    )
                else:
                    self._fast_rows = fast_rows
                    self.fast_rows = len(fast_rows)
                    self.mode = "fast_prefetch"
                    self.fallback_reason = ""
                    LOGGER.info(
                        "LOSS_R99_FINANCE_FAST_READY shop=%s rows=%s "
                        "network_pages=%s page_size=%s proof=%s",
                        self._shop_id,
                        len(fast_rows),
                        self.fast_network_pages,
                        FAST_PAGE_SIZE,
                        reason,
                    )

        if self._fast_rows is not None:
            return self._synthetic_page(page=page, size=size)

        self.safe_network_pages += 1
        return await self._client.get_finance_orders(
            shop_id=self._shop_id,
            page=page,
            size=size,
            group=False,
        )

    def status(self, *, cache_hit: bool) -> dict[str, Any]:
        mode = "aux_cache_hit" if cache_hit and self.mode == "not_used" else self.mode
        return {
            "history_r99_finance_pagination_version": POLICY_VERSION,
            "history_r99_finance_pagination_mode": mode,
            "history_r99_finance_fast_page_size": FAST_PAGE_SIZE,
            "history_r99_finance_fast_network_pages": int(self.fast_network_pages),
            "history_r99_finance_safe_network_pages": int(self.safe_network_pages),
            "history_r99_finance_fast_rows": int(self.fast_rows),
            "history_r99_finance_fallback_reason": str(self.fallback_reason or ""),
        }


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Wrap only R98's base manager loader with adaptive Finance transport."""

    proxy = ManagerFinancePagingProxy(legacy, client, int(shop_id))
    snapshot, cache_hit = await _ORIGINAL_MANAGER_AUXILIARY_LOADER(
        r75,
        legacy,
        proxy,
        int(shop_id),
    )
    status = dict(snapshot.status or {})
    status.update(proxy.status(cache_hit=bool(cache_hit)))
    upgraded = replace(snapshot, status=status)
    LOGGER.info(
        "LOSS_R99_FINANCE shop=%s mode=%s fast_pages=%s safe_pages=%s "
        "rows=%s fallback=%s aux_cache_hit=%s",
        int(shop_id),
        status["history_r99_finance_pagination_mode"],
        status["history_r99_finance_fast_network_pages"],
        status["history_r99_finance_safe_network_pages"],
        status["history_r99_finance_fast_rows"],
        status["history_r99_finance_fallback_reason"] or "none",
        bool(cache_hit),
    )
    return upgraded, bool(cache_hit)


def install_manager_finance_pagination() -> None:
    """Install under R98 without changing the public/shared cabinet client."""

    global _INSTALLED, _LOGGED
    _r98._ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT = load_manager_auxiliary_snapshot
    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R99_FINANCE_LOADED: page_size=%s "
            "safe_fallback_max=%s manager_only=True public=False "
            "shared_cabinet_unchanged=True",
            FAST_PAGE_SIZE,
            SAFE_PAGE_SIZE_MAX,
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and _r98._ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT
        is load_manager_auxiliary_snapshot
    )


__all__ = [
    "FAST_PAGE_SIZE",
    "POLICY_VERSION",
    "SAFE_PAGE_SIZE_MAX",
    "SOURCE_MODE",
    "ManagerFinancePagingProxy",
    "install_manager_finance_pagination",
    "installed",
    "load_manager_auxiliary_snapshot",
]
