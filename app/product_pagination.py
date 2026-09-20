"""Validated product scans shared by personal OpenAPI and manager reads."""
from __future__ import annotations

import hashlib
import json
from collections.abc import Awaitable, Callable
from typing import Any

from .data_integrity import DataValidationError, PaginationEvidence


async def load_product_pages(
    request_page: Callable[[int, int], Awaitable[Any]],
    extract_rows: Callable[[Any], list[Any]],
    *,
    endpoint: str,
    shop_id: int,
    max_pages: int,
    page_size: int,
) -> tuple[list[Any], PaginationEvidence]:
    if max_pages < 1 or page_size < 1:
        raise ValueError("Product pagination limits must be positive")
    evidence = PaginationEvidence(endpoint=endpoint, shop_id=shop_id,
                                  max_pages=max_pages, page_size=page_size)
    result: list[Any] = []
    seen: set[str] = set()
    for page in range(max_pages):
        data = await request_page(page, page_size)
        rows = extract_rows(data)
        evidence.observe(data, page=page, records=len(rows))
        for row in rows:
            if not isinstance(row, dict):
                raise DataValidationError("Product is not an object", endpoint=endpoint, shop_id=shop_id)
            identity = row.get("id", row.get("productId"))
            key = (f"id:{identity}" if identity is not None else "row:" + hashlib.sha256(
                json.dumps(row, sort_keys=True, ensure_ascii=False, default=str).encode()
            ).hexdigest())
            if key in seen:
                raise DataValidationError("Repeated product in pagination", endpoint=endpoint,
                                          shop_id=shop_id, details={"page": page})
            seen.add(key)
        result.extend(rows)
        if not rows or evidence.server_has_next is False:
            break
        if evidence.expected_total is not None and len(result) >= evidence.expected_total:
            break
        if evidence.expected_pages is not None and evidence.pages_fetched >= evidence.expected_pages:
            break
        # A server-side page-size cap is not the end when metadata says more.
        more_known = (evidence.server_has_next is True
                      or evidence.expected_total is not None
                      or evidence.expected_pages is not None)
        if len(rows) < page_size and not more_known:
            break
        if page + 1 >= max_pages:
            evidence.mark_limit()
    evidence.require_complete()
    return result, evidence
