"""Bounded, durable positive-document scanning for logistics reminders only.

A window is NOT a complete inventory or financial snapshot. Never use this
loader for totals, losses, or absence-based decisions. Acceptance initialization
may save per-document baselines, but must wait for archive_end before declaring
the initial historical traversal finished.
The head is revisited every cycle; the archive cursor advances only after the
caller has durably enqueued notifications. Retries use the existing outbox key.
"""
from __future__ import annotations

import hashlib
import json
import logging
import sqlite3
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any

from app.data_integrity import DataValidationError, _finite_int, _first_metadata_value

LOGGER = logging.getLogger(__name__)


@dataclass(frozen=True)
class ReminderWindow:
    rows: list[dict[str, Any]]
    cursor_key: str
    next_page: int
    pages: tuple[int, ...]
    archive_end: bool = False


def _ensure_table(connection: sqlite3.Connection) -> None:
    connection.execute(
        """CREATE TABLE IF NOT EXISTS logistics_scan_cursor (
            cursor_key TEXT PRIMARY KEY,
            next_page INTEGER NOT NULL CHECK (next_page >= 1)
        )"""
    )


def _page_ended(payload: Any, page: int, count: int, size: int) -> bool:
    has_next = _first_metadata_value(payload, ("hasNext", "has_next"))
    last = _first_metadata_value(payload, ("last", "isLast", "is_last"))
    pages = _finite_int(_first_metadata_value(payload, ("totalPages", "pageCount", "pagesCount")))
    total = _finite_int(_first_metadata_value(payload, ("totalElements", "totalItems", "totalCount")))
    declares_more = (pages is not None and page + 1 < pages) or (total is not None and (page + 1) * size < total)
    if declares_more and (has_next is False or last is True or not count):
        raise DataValidationError("Contradictory logistics pagination metadata")
    # Contradictory metadata must never be treated as the end of an archive.
    if has_next is True or last is False:
        if not count:
            raise DataValidationError("Empty logistics page claims more documents")
        return False
    if has_next is False or last is True:
        return True
    if pages is not None:
        return page + 1 >= pages
    if total is not None:
        return (page + 1) * size >= total
    return count < size


async def scan_reminder_window(
    connect: Callable[[], sqlite3.Connection],
    *,
    watch_key: str,
    kind: str,
    request_page: Callable[[int, int], Awaitable[Any]],
    extract_rows: Callable[[Any], list[Any]],
    identity: Callable[[dict[str, Any]], Any],
    max_pages: int,
    page_size: int = 20,
) -> ReminderWindow:
    if kind not in {"supply", "return", "acceptance"}:
        raise ValueError("Unknown logistics scan kind")
    budget = max(1, min(20, int(max_pages)))
    cursor_key = hashlib.sha256(f"{kind}:{watch_key}".encode()).hexdigest()
    if budget == 1:
        cursor_key = "single:" + cursor_key
    with connect() as connection:
        _ensure_table(connection)
        row = connection.execute(
            "SELECT next_page FROM logistics_scan_cursor WHERE cursor_key = ?", (cursor_key,)
        ).fetchone()
    cursor = max(1, int(row[0])) if row else 1
    # Single-page mode stores page + 1 to respect the existing SQLite CHECK.
    requested = (cursor - 1,) if budget == 1 else (0, *range(cursor, cursor + budget - 1))
    seen: dict[str, dict[str, Any]] = {}
    conflicted: set[str] = set()
    signatures: set[str] = set()
    pages_read: list[int] = []
    next_page = cursor
    archive_end = False
    for page in requested:
        payload = await request_page(page, page_size)
        items = extract_rows(payload)
        if not isinstance(items, list):
            raise DataValidationError("Invalid logistics page shape")
        signature = hashlib.sha256(json.dumps(items, sort_keys=True, default=str).encode()).hexdigest()
        if items and signature in signatures:
            raise DataValidationError("Logistics pagination repeated a page")
        signatures.add(signature)
        pages_read.append(page)
        for item in items:
            if not isinstance(item, dict):
                if kind == "acceptance":
                    raise DataValidationError("Invalid acceptance baseline row")
                LOGGER.warning("Logistics reminder row skipped kind=%s reason=invalid_shape", kind)
                continue
            raw_id = identity(item)
            if raw_id in (None, "", "-", "—", 0):
                if kind == "acceptance":
                    raise DataValidationError("Acceptance baseline row lacks identity")
                LOGGER.warning("Logistics reminder row skipped kind=%s reason=missing_identity", kind)
                continue
            key = str(raw_id)
            if key in conflicted:
                continue
            if key in seen and seen[key] != item:
                if kind == "acceptance":
                    raise DataValidationError("Conflicting acceptance baseline document")
                # A changing document is not authoritative in this window.
                seen.pop(key)
                conflicted.add(key)
                LOGGER.warning("Logistics reminder row skipped kind=%s reason=conflicting_duplicate", kind)
                continue
            seen[key] = item
        if _page_ended(payload, page, len(items), page_size):
            next_page = 1
            archive_end = True
            break
        if budget == 1:
            next_page = page + 2
        elif page > 0:
            next_page = page + 1
    return ReminderWindow(list(seen.values()), cursor_key, next_page, tuple(pages_read), archive_end)


def commit_reminder_window(connect: Callable[[], sqlite3.Connection], window: ReminderWindow) -> None:
    """Call only after all events in this window are durable in the outbox."""
    with connect() as connection:
        _ensure_table(connection)
        connection.execute(
            """INSERT INTO logistics_scan_cursor (cursor_key, next_page) VALUES (?, ?)
               ON CONFLICT(cursor_key) DO UPDATE SET next_page = excluded.next_page""",
            (window.cursor_key, window.next_page),
        )
        connection.commit()
    LOGGER.info("Logistics window scanned pages=%s next_page=%s rows=%s complete_snapshot=False",
                window.pages, window.next_page, len(window.rows))
