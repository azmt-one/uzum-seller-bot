from __future__ import annotations

"""R111 bridge from manager LEFT_OUT documents to the shared loss model.

The historical module filename remains stable so older imports keep working.
R111 tightens the workbook semantics and exposes the direct official layer
separately from calculated FBO movement gaps.
"""

import logging
from collections.abc import Mapping
from typing import Any

from app.left_out_loss_source import (
    OFFICIAL_SOURCE,
    POLICY_VERSION,
    merge_latest_left_out_losses,
)

INCOMPLETE_FILTER = "LEFT_OUT_REPORT_INCOMPLETE"
LOGGER = logging.getLogger("loss_history.r111")


async def try_merge_official_left_out(
    cabinet: Any,
    shop_id: int,
    *,
    scan_status: dict[str, Any],
    merged: dict[Any, dict[str, Any]],
    row_key: Any,
) -> tuple[bool, dict[str, Any]]:
    """Return ``handled=True`` when positive official rows were projected.

    Download/list failures are recorded and allow the older fail-closed history
    diagnostic to continue.  A partially parsed positive report is handled too,
    but remains explicitly incomplete so no client total can be published.
    """

    try:
        result = await merge_latest_left_out_losses(
            cabinet,
            int(shop_id),
            scan_status=scan_status,
            merged=merged,
            row_key=row_key,
        )
    except Exception as error:  # noqa: BLE001 - fallback remains fail-closed
        scan_status.update(
            {
                "history_left_out_policy_version": POLICY_VERSION,
                "history_left_out_attempted": True,
                "history_left_out_available": False,
                "history_left_out_parse_complete": False,
                "history_left_out_scope_complete": False,
                "history_left_out_positive_authoritative": False,
                "history_left_out_zero_authoritative": False,
                "history_left_out_error": type(error).__name__,
            }
        )
        LOGGER.warning(
            "LOSS_R111_LEFT_OUT_UNAVAILABLE shop=%s error_type=%s zero_authoritative=False",
            int(shop_id),
            type(error).__name__,
        )
        return False, {"reason": type(error).__name__, "rows": []}

    rows = int(result.get("positive_rows") or 0)
    units = int(result.get("positive_units") or 0)
    handled = bool(rows > 0 and units > 0)
    LOGGER.info(
        "LOSS_R111_LEFT_OUT shop=%s request=%s job=%s rows=%s units=%s "
        "parse_complete=%s scope_complete=%s authoritative=%s "
        "zero_authoritative=False rejected=%s bounded_dates=%s",
        int(shop_id),
        int(result.get("request_id") or 0),
        str(result.get("job_type") or "none"),
        rows,
        units,
        bool(result.get("parse_complete")),
        bool(result.get("scope_complete")),
        bool(result.get("positive_authoritative")),
        int(result.get("rejected_rows") or 0),
        bool(result.get("bounded_dates")),
    )
    return handled, dict(result)


def result_filters(
    unavailable_filters: Any,
    result: Mapping[str, Any],
) -> list[str]:
    filters = [str(value) for value in (unavailable_filters or [])]
    if int(result.get("positive_rows") or 0) > 0 and not bool(
        result.get("positive_authoritative")
    ):
        if INCOMPLETE_FILTER not in filters:
            filters.append(INCOMPLETE_FILTER)
    return filters


__all__ = [
    "INCOMPLETE_FILTER",
    "OFFICIAL_SOURCE",
    "POLICY_VERSION",
    "result_filters",
    "try_merge_official_left_out",
]
