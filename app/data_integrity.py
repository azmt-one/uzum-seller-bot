from __future__ import annotations

"""Fail-closed primitives for client-visible marketplace data.

The bot historically passed plain ``list[dict]`` values between API loaders,
workers and reports.  A plain empty list cannot distinguish a verified empty
response from a failed or truncated scan.  This module provides the small,
dependency-free contract used at those boundaries.
"""

import hashlib
import json
import math
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import StrEnum
from typing import Any


class DataStatus(StrEnum):
    SUCCESS_EMPTY = "SUCCESS_EMPTY"
    SUCCESS_WITH_DATA = "SUCCESS_WITH_DATA"
    API_ERROR = "API_ERROR"
    AUTH_ERROR = "AUTH_ERROR"
    RATE_LIMIT = "RATE_LIMIT"
    TIMEOUT = "TIMEOUT"
    PARSING_ERROR = "PARSING_ERROR"
    INCOMPLETE = "INCOMPLETE"
    STALE = "STALE"
    UNAVAILABLE = "UNAVAILABLE"
    LEGACY_UNVERIFIED = "LEGACY_UNVERIFIED"


CONFIRMED_STATUSES = frozenset(
    {DataStatus.SUCCESS_EMPTY, DataStatus.SUCCESS_WITH_DATA}
)


class DataIntegrityError(RuntimeError):
    """Base error carrying safe provenance without response bodies/secrets."""

    def __init__(
        self,
        message: str,
        *,
        status: DataStatus,
        endpoint: str = "",
        shop_id: int | None = None,
        details: Mapping[str, Any] | None = None,
    ) -> None:
        self.data_status = DataStatus(status)
        self.endpoint = str(endpoint or "").split("?", 1)[0][:240]
        self.shop_id = int(shop_id) if shop_id is not None else None
        self.details = dict(details or {})
        suffix = (
            f" status={self.data_status.value} endpoint={self.endpoint or 'unknown'}"
            f" shop={self.shop_id if self.shop_id is not None else 'unknown'}"
        )
        super().__init__(f"{message}{suffix}")


class IncompleteDataError(DataIntegrityError):
    def __init__(self, message: str, **kwargs: Any) -> None:
        super().__init__(message, status=DataStatus.INCOMPLETE, **kwargs)


class DataValidationError(DataIntegrityError):
    def __init__(self, message: str, **kwargs: Any) -> None:
        super().__init__(message, status=DataStatus.PARSING_ERROR, **kwargs)


def _finite_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
    except (TypeError, ValueError, OverflowError):
        return None
    if not math.isfinite(number) or number < 0 or not number.is_integer():
        return None
    return int(number)


def _walk_mappings(value: Any, *, max_depth: int = 4) -> Iterable[Mapping[str, Any]]:
    queue: list[tuple[Any, int]] = [(value, 0)]
    seen: set[int] = set()
    while queue:
        current, depth = queue.pop(0)
        if not isinstance(current, Mapping):
            continue
        identity = id(current)
        if identity in seen:
            continue
        seen.add(identity)
        yield current
        if depth >= max_depth:
            continue
        for nested in current.values():
            if isinstance(nested, Mapping):
                queue.append((nested, depth + 1))


def _first_metadata_value(
    payload: Any,
    names: Sequence[str],
) -> Any:
    normalized = {name.casefold() for name in names}
    for mapping in _walk_mappings(payload):
        for key, value in mapping.items():
            if str(key).casefold() in normalized:
                return value
    return None


_COLLECTION_KEYS = frozenset(
    {
        "payload",
        "content",
        "items",
        "data",
        "result",
        "results",
        "list",
        "records",
        "products",
        "productlist",
        "orders",
        "orderitems",
        "financeorders",
        "sellerorders",
        "invoices",
        "invoicelist",
        "returns",
        "returnlist",
        "skulist",
    }
)


def _has_collection_shape(payload: Any) -> bool:
    if isinstance(payload, list):
        return True
    for mapping in _walk_mappings(payload):
        for key, value in mapping.items():
            if str(key).casefold() in _COLLECTION_KEYS and isinstance(value, list):
                return True
    return False


@dataclass
class PaginationEvidence:
    endpoint: str
    shop_id: int | None
    page_size: int
    max_pages: int
    pages_fetched: int = 0
    raw_records: int = 0
    expected_total: int | None = None
    expected_pages: int | None = None
    server_has_next: bool | None = None
    stopped_on_empty: bool = False
    stopped_on_short_page: bool = False
    reached_limit: bool = False
    page_counts: list[int] = field(default_factory=list)

    def observe(self, payload: Any, *, page: int, records: int) -> None:
        metadata_present = any(
            _first_metadata_value(payload, names) is not None
            for names in (
                (
                    "totalElements",
                    "totalItems",
                    "totalCount",
                    "totalProductsAmount",
                    "totalOrdersAmount",
                    "totalRecords",
                ),
                ("totalPages", "pageCount", "pagesCount"),
                ("hasNext", "has_next"),
                ("last", "isLast", "is_last"),
            )
        )
        if not _has_collection_shape(payload) and not metadata_present:
            raise DataValidationError(
                "API response has no recognized collection shape",
                endpoint=self.endpoint,
                shop_id=self.shop_id,
                details={"page": int(page), "records": max(0, int(records))},
            )
        if int(page) != self.pages_fetched:
            raise DataValidationError(
                "Non-contiguous pagination sequence",
                endpoint=self.endpoint,
                shop_id=self.shop_id,
                details={"expected_page": self.pages_fetched, "actual_page": int(page)},
            )
        count = max(0, int(records))
        self.pages_fetched += 1
        self.raw_records += count
        self.page_counts.append(count)
        self.stopped_on_empty = count == 0
        self.stopped_on_short_page = 0 < count < self.page_size

        total = _finite_int(
            _first_metadata_value(
                payload,
                (
                    "totalElements",
                    "totalItems",
                    "totalCount",
                    "totalProductsAmount",
                    "totalOrdersAmount",
                    "totalRecords",
                ),
            )
        )
        # A nested "total" may be a monetary amount. Only consider the
        # count on the same envelope as the actual items collection.
        if total is None:
            for envelope in _walk_mappings(payload):
                if isinstance(envelope.get("items"), list) and "total" in envelope:
                    total = _finite_int(envelope["total"])
                    break
        pages = _finite_int(
            _first_metadata_value(
                payload,
                ("totalPages", "pageCount", "pagesCount"),
            )
        )
        has_next_raw = _first_metadata_value(payload, ("hasNext", "has_next"))
        last_raw = _first_metadata_value(payload, ("last", "isLast", "is_last"))
        has_next = (
            has_next_raw
            if isinstance(has_next_raw, bool)
            else (not last_raw if isinstance(last_raw, bool) else None)
        )

        if total is not None:
            if self.expected_total is not None and self.expected_total != total:
                raise DataValidationError(
                    "Pagination total changed between pages",
                    endpoint=self.endpoint,
                    shop_id=self.shop_id,
                    details={"before": self.expected_total, "after": total},
                )
            self.expected_total = total
        if pages is not None:
            if self.expected_pages is not None and self.expected_pages != pages:
                raise DataValidationError(
                    "Pagination page count changed between pages",
                    endpoint=self.endpoint,
                    shop_id=self.shop_id,
                    details={"before": self.expected_pages, "after": pages},
                )
            self.expected_pages = pages
        if has_next is not None:
            self.server_has_next = has_next

    def mark_limit(self) -> None:
        self.reached_limit = True

    def is_complete(self) -> bool:
        if self.expected_total is not None and self.raw_records != self.expected_total:
            return False
        if self.expected_pages is not None and self.pages_fetched < self.expected_pages:
            return False
        if self.server_has_next is True:
            return False
        if self.stopped_on_empty or self.stopped_on_short_page:
            return True
        if self.expected_total is not None and self.raw_records >= self.expected_total:
            return True
        if self.expected_pages is not None and self.pages_fetched >= self.expected_pages:
            return True
        if self.server_has_next is False:
            return True
        return not self.reached_limit

    def require_complete(self) -> None:
        if self.is_complete():
            return
        raise IncompleteDataError(
            "API pagination did not prove a complete result",
            endpoint=self.endpoint,
            shop_id=self.shop_id,
            details=self.as_dict(),
        )

    def as_dict(self) -> dict[str, Any]:
        return {
            "endpoint": self.endpoint,
            "shop_id": self.shop_id,
            "page_size": self.page_size,
            "max_pages": self.max_pages,
            "pages": self.pages_fetched,
            "raw_records": self.raw_records,
            "expected_total": self.expected_total,
            "expected_pages": self.expected_pages,
            "has_next": self.server_has_next,
            "reached_limit": self.reached_limit,
            "page_counts": list(self.page_counts),
            "complete": self.is_complete(),
        }


def utc_now_text() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def canonical_snapshot_id(
    *,
    kind: str,
    shop_id: int,
    rows: Sequence[Mapping[str, Any]],
    fetched_at: str,
) -> str:
    canonical = json.dumps(
        {
            "kind": str(kind),
            "shop_id": int(shop_id),
            "fetched_at": str(fetched_at),
            "rows": [dict(row) for row in rows],
        },
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
        default=str,
    )
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class TruthSnapshot:
    """One immutable source snapshot projected into every client surface."""

    kind: str
    shop_id: int
    status: DataStatus
    rows: tuple[dict[str, Any], ...]
    fetched_at: str
    snapshot_id: str
    source_endpoint: str
    source_scope: str
    notes: tuple[str, ...] = ()

    @classmethod
    def build(
        cls,
        *,
        kind: str,
        shop_id: int,
        status: DataStatus,
        rows: Sequence[Mapping[str, Any]],
        source_endpoint: str,
        source_scope: str,
        fetched_at: str | None = None,
        notes: Sequence[str] = (),
    ) -> TruthSnapshot:
        normalized_rows = tuple(dict(row) for row in rows)
        resolved_status = DataStatus(status)
        if resolved_status == DataStatus.SUCCESS_EMPTY and normalized_rows:
            raise DataValidationError(
                "SUCCESS_EMPTY snapshot contains rows",
                endpoint=source_endpoint,
                shop_id=shop_id,
            )
        if resolved_status == DataStatus.SUCCESS_WITH_DATA and not normalized_rows:
            raise DataValidationError(
                "SUCCESS_WITH_DATA snapshot has no rows",
                endpoint=source_endpoint,
                shop_id=shop_id,
            )
        timestamp = str(fetched_at or utc_now_text())
        return cls(
            kind=str(kind),
            shop_id=int(shop_id),
            status=resolved_status,
            rows=normalized_rows,
            fetched_at=timestamp,
            snapshot_id=canonical_snapshot_id(
                kind=kind,
                shop_id=shop_id,
                rows=normalized_rows,
                fetched_at=timestamp,
            ),
            source_endpoint=str(source_endpoint).split("?", 1)[0],
            source_scope=str(source_scope),
            notes=tuple(str(note) for note in notes),
        )

    def require_confirmed(self) -> TruthSnapshot:
        if self.status not in CONFIRMED_STATUSES:
            raise DataIntegrityError(
                "Client-visible value is not confirmed",
                status=self.status,
                endpoint=self.source_endpoint,
                shop_id=self.shop_id,
                details={"snapshot_id": self.snapshot_id},
            )
        return self

    def total(self, field: str) -> float:
        self.require_confirmed()
        total = 0.0
        for row in self.rows:
            value = row.get(field)
            if value is None or isinstance(value, bool):
                raise DataValidationError(
                    f"Snapshot row is missing numeric field {field}",
                    endpoint=self.source_endpoint,
                    shop_id=self.shop_id,
                    details={"snapshot_id": self.snapshot_id},
                )
            try:
                number = float(value)
            except (TypeError, ValueError, OverflowError) as error:
                raise DataValidationError(
                    f"Snapshot field {field} is not numeric",
                    endpoint=self.source_endpoint,
                    shop_id=self.shop_id,
                    details={"snapshot_id": self.snapshot_id},
                ) from error
            if not math.isfinite(number) or number < 0:
                raise DataValidationError(
                    f"Snapshot field {field} is invalid",
                    endpoint=self.source_endpoint,
                    shop_id=self.shop_id,
                    details={"snapshot_id": self.snapshot_id},
                )
            total += number
        return total

    def projection(self, surface: str, *, quantity_field: str) -> dict[str, Any]:
        """Return the same rows and total for Telegram, Excel, PDF or a worker."""

        return {
            "surface": str(surface),
            "kind": self.kind,
            "shop_id": self.shop_id,
            "data_status": self.status.value,
            "snapshot_id": self.snapshot_id,
            "fetched_at": self.fetched_at,
            "source_endpoint": self.source_endpoint,
            "source_scope": self.source_scope,
            "quantity": self.total(quantity_field),
            "rows": [dict(row) for row in self.rows],
        }


def structured_event(event: str, **payload: Any) -> str:
    """Serialize a redaction-safe structured diagnostic event."""

    safe = {
        "event": str(event),
        **{
            str(key): value
            for key, value in payload.items()
            if str(key).casefold()
            not in {
                "authorization",
                "token",
                "api_key",
                "cookie",
                "password",
                "refresh_token",
                "access_token",
            }
        },
    }
    return json.dumps(safe, ensure_ascii=False, sort_keys=True, default=str)


__all__ = [
    "CONFIRMED_STATUSES",
    "DataIntegrityError",
    "DataStatus",
    "DataValidationError",
    "IncompleteDataError",
    "PaginationEvidence",
    "TruthSnapshot",
    "canonical_snapshot_id",
    "structured_event",
    "utc_now_text",
]
