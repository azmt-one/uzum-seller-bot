from __future__ import annotations

"""R98 manager-only compatibility for an unsupported DBS status scope.

Live manager diagnostics on 2026-08-21 proved that Uzum accepts the current
FBS/DBS v2 contract for neighbouring scopes but rejects exactly
``DBS + PENDING_CANCELLATION`` with HTTP 400, including the R97 single-place
fallback contract.

Silently treating that rejected filter as an authoritative empty set would be
unsafe: R75 keeps FBS/DBS order ids so finance cancellation/return rows are not
mistaken for FBO reverse movements. R98 therefore suppresses only that proven
invalid list scope and reconstructs any relevant missing scheme evidence from
recent finance rows plus the documented single-order endpoint
``/seller/fbs/order/{id}``.

A finance row that explicitly says FBO is enough to classify it outside the
FBS/DBS namespace. Explicit FBS/DBS still requires single-order detail so R75
gets the real order status and item quantities; a synthetic scheme-only row
could otherwise undercount completed FBS/DBS sales. Any unresolved or
contradictory evidence marks the auxiliary snapshot incomplete.

Shared ``UzumCabinetClient``, order watchers, seller/hybrid loss paths and the
R75 reconciliation formula are not modified.
"""

import asyncio
import logging
import time
from collections.abc import Mapping
from dataclasses import replace
from typing import Any

from . import r96_manager_fbs_contract as _r96

POLICY_VERSION = 98
SOURCE_MODE = "manager_fbs_v2_scheme_scope_with_reverse_resolution"
UNSUPPORTED_SCOPES = frozenset({("DBS", "PENDING_CANCELLATION")})
REVERSE_RESOLUTION_CONCURRENCY = 6
LOGGER = logging.getLogger("loss_history.r98")

_ORIGINAL_GET_FBS_ORDERS = _r96.ManagerLossFbsClient.get_fbs_orders
_ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT = _r96.load_manager_auxiliary_snapshot
_INSTALLED = False
_LOGGED = False


def _normalized_scope(
    *,
    scheme: str | None,
    status: str | None,
    statuses: str | list[str] | tuple[str, ...] | None,
) -> tuple[str, str]:
    normalized_scheme = str(scheme or "").strip().upper()
    normalized_status = _r96._single_status(status=status, statuses=statuses)
    return normalized_scheme, normalized_status


def is_unsupported_scope(scheme: str, status: str) -> bool:
    return (
        str(scheme).strip().upper(),
        str(status).strip().upper(),
    ) in UNSUPPORTED_SCOPES


async def get_fbs_orders(
    self: Any,
    shop_id: int,
    *,
    status: str = "CREATED",
    statuses: str | list[str] | tuple[str, ...] | None = None,
    page: int = 0,
    size: int = 20,
    scheme: str | None = None,
    places: str | list[str] | tuple[str, ...] | None = None,
    sort_by: str | None = None,
    sort_order: str | None = None,
    date_from: int | None = None,
    date_to: int | None = None,
) -> Any:
    """Avoid only the live-proven invalid DBS/status combination."""

    normalized_scheme, normalized_status = _normalized_scope(
        scheme=scheme,
        status=status,
        statuses=statuses,
    )
    if (normalized_scheme, normalized_status) in UNSUPPORTED_SCOPES:
        # This is only a transport placeholder. The wrapper below independently
        # closes the relevant reverse-movement scheme evidence before allowing
        # the snapshot to remain complete.
        return {
            "payload": {
                "orders": [],
                "totalElements": 0,
                "totalPages": 0,
            },
            "r98ContractUnsupportedScope": (
                f"{normalized_scheme}:{normalized_status}"
            ),
        }

    return await _ORIGINAL_GET_FBS_ORDERS(
        self,
        int(shop_id),
        status=status,
        statuses=statuses,
        page=page,
        size=size,
        scheme=scheme,
        places=places,
        sort_by=sort_by,
        sort_order=sort_order,
        date_from=date_from,
        date_to=date_to,
    )


def _identifier(legacy: Any, source: Mapping[str, Any], *names: str) -> str:
    return legacy._identifier(legacy._first(source, *names))


def _known_fbs_order_ids(legacy: Any, rows: Any) -> set[str]:
    result: set[str] = set()
    for raw in rows or ():
        if not isinstance(raw, Mapping):
            continue
        value = _identifier(legacy, raw, "id", "orderId", "customerOrderId")
        if value:
            result.add(value)
    return result


def _explicit_finance_scheme(legacy: Any, row: Mapping[str, Any]) -> str:
    for name in (
        "scheme",
        "fulfillmentScheme",
        "fulfilmentScheme",
        "fulfillmentType",
        "fulfilmentType",
        "deliveryScheme",
        "logisticsScheme",
    ):
        value = legacy._status_code(legacy._first(row, name))
        if value in {"FBO", "FBS", "DBS"}:
            return value
    return ""


def _single_order_payload(legacy: Any, payload: Any) -> dict[str, Any] | None:
    current = payload
    for _ in range(5):
        if not isinstance(current, Mapping):
            return None
        if isinstance(current.get("payload"), Mapping):
            current = current["payload"]
            continue
        if (
            isinstance(current.get("data"), Mapping)
            and not _identifier(legacy, current, "id", "orderId")
        ):
            current = current["data"]
            continue
        if isinstance(current.get("order"), Mapping):
            current = current["order"]
            continue
        break
    return dict(current) if isinstance(current, Mapping) else None


def _reverse_candidate_order_ids(
    r75: Any,
    legacy: Any,
    finance_orders: Any,
    known_fbs_ids: set[str],
) -> dict[str, str]:
    """Return relevant unknown order ids mapped to explicit scheme if present."""

    cutoff = time.time() - int(r75.BUYER_REVERSE_GRACE_DAYS) * 86_400
    candidates: dict[str, str] = {}
    for raw in finance_orders or ():
        if not isinstance(raw, Mapping):
            continue
        order_id = _identifier(legacy, raw, "orderId", "order_id")
        if not order_id or order_id in known_fbs_ids:
            continue
        event_time = legacy._timestamp(
            legacy._first(raw, "date", "dateIssued", "createdAt")
        )
        if event_time is not None and event_time < cutoff:
            continue
        reverse_units, _cancelled, _returns = r75._finance_reverse_units(
            legacy, raw
        )
        if int(reverse_units or 0) <= 0:
            continue
        explicit = _explicit_finance_scheme(legacy, raw)
        previous = candidates.get(order_id)
        # Contradictory explicit schemes must never be silently collapsed.
        if previous and explicit and previous != explicit:
            candidates[order_id] = "CONFLICT"
        elif explicit:
            candidates[order_id] = explicit
        else:
            candidates.setdefault(order_id, "")
    return candidates


async def _read_single_fbs_order(
    client: Any,
    shop_id: int,
    order_id: str,
) -> tuple[str, dict[str, Any] | None]:
    if not str(order_id).isdigit():
        return "invalid_id", None
    request = getattr(client, "request", None)
    if not callable(request):
        return "transport_unavailable", None
    try:
        payload = await request(
            "GET",
            f"/seller/fbs/order/{int(order_id)}",
            audit_shop_id=int(shop_id),
            accept_language=str(getattr(client, "language", "ru") or "ru"),
        )
    except Exception as error:  # noqa: BLE001 - evidence resolution is fail-closed
        status = int(getattr(error, "status", 0) or 0)
        # For an order with no prior scheme evidence, a 404 on the dedicated
        # FBS/DBS detail namespace is evidence that it is outside that namespace.
        # If finance explicitly said FBS/DBS, the caller treats the same 404 as
        # a contradiction and therefore unresolved.
        if status == 404:
            return "not_fbs_dbs", None
        return f"error:{type(error).__name__}:{status}", None
    return "ok", payload if isinstance(payload, Mapping) else None


async def _resolve_reverse_schemes(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
    fbs_orders: list[dict[str, Any]],
    finance_orders: Any,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    known_ids = _known_fbs_order_ids(legacy, fbs_orders)
    candidates = _reverse_candidate_order_ids(
        r75,
        legacy,
        finance_orders,
        known_ids,
    )

    appended = list(fbs_orders)
    explicit_fbo = 0
    expected_fbs_dbs = 0
    resolved_detail = 0
    confirmed_non_fbs = 0
    unresolved = 0
    detail_errors: dict[str, int] = {}

    to_probe: list[tuple[str, str]] = []
    for order_id, expected_scheme in sorted(candidates.items()):
        if expected_scheme == "FBO":
            explicit_fbo += 1
            continue
        if expected_scheme == "CONFLICT":
            unresolved += 1
            detail_errors["finance_scheme_conflict"] = (
                detail_errors.get("finance_scheme_conflict", 0) + 1
            )
            continue
        if expected_scheme in {"FBS", "DBS"}:
            expected_fbs_dbs += 1
        to_probe.append((order_id, expected_scheme))

    semaphore = asyncio.Semaphore(REVERSE_RESOLUTION_CONCURRENCY)

    async def probe(
        order_id: str,
        expected_scheme: str,
    ) -> tuple[str, str, str, dict[str, Any] | None]:
        async with semaphore:
            outcome, payload = await _read_single_fbs_order(
                client,
                int(shop_id),
                order_id,
            )
        return order_id, expected_scheme, outcome, payload

    results = await asyncio.gather(
        *(probe(order_id, expected) for order_id, expected in to_probe)
    )
    for order_id, expected_scheme, outcome, payload in results:
        if outcome == "not_fbs_dbs":
            if expected_scheme in {"FBS", "DBS"}:
                unresolved += 1
                detail_errors["finance_detail_scheme_contradiction"] = (
                    detail_errors.get(
                        "finance_detail_scheme_contradiction", 0
                    )
                    + 1
                )
            else:
                confirmed_non_fbs += 1
            continue
        if outcome != "ok" or payload is None:
            unresolved += 1
            detail_errors[outcome] = detail_errors.get(outcome, 0) + 1
            continue

        order = _single_order_payload(legacy, payload)
        if not isinstance(order, Mapping):
            unresolved += 1
            detail_errors["invalid_payload"] = (
                detail_errors.get("invalid_payload", 0) + 1
            )
            continue

        scheme = legacy._status_code(legacy._first(order, "scheme"))
        resolved_id = (
            _identifier(legacy, order, "id", "orderId") or order_id
        )
        if resolved_id != order_id or scheme not in {"FBS", "DBS"}:
            unresolved += 1
            detail_errors["identity_or_scheme_mismatch"] = (
                detail_errors.get("identity_or_scheme_mismatch", 0) + 1
            )
            continue
        if expected_scheme in {"FBS", "DBS"} and scheme != expected_scheme:
            unresolved += 1
            detail_errors["finance_detail_scheme_contradiction"] = (
                detail_errors.get(
                    "finance_detail_scheme_contradiction", 0
                )
                + 1
            )
            continue

        copied = dict(order)
        copied.setdefault("id", order_id)
        copied["scheme"] = scheme
        copied["_r98_scheme_resolution"] = "single_order_detail"
        appended.append(copied)
        known_ids.add(order_id)
        resolved_detail += 1

    return appended, {
        "history_r98_reverse_candidates": len(candidates),
        "history_r98_reverse_explicit_fbo": int(explicit_fbo),
        "history_r98_reverse_expected_fbs_dbs": int(expected_fbs_dbs),
        "history_r98_reverse_detail_resolved": int(resolved_detail),
        "history_r98_reverse_confirmed_non_fbs": int(confirmed_non_fbs),
        "history_r98_reverse_unresolved": int(unresolved),
        "history_r98_reverse_detail_errors": dict(detail_errors),
    }


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Run R97 loading, then close the unsupported DBS scope through finance."""

    snapshot, cache_hit = await _ORIGINAL_LOAD_MANAGER_AUXILIARY_SNAPSHOT(
        r75,
        legacy,
        client,
        int(shop_id),
    )
    rows, resolution = await _resolve_reverse_schemes(
        r75,
        legacy,
        client,
        int(shop_id),
        [dict(row) for row in snapshot.fbs_orders if isinstance(row, Mapping)],
        snapshot.finance_orders,
    )
    unresolved = int(resolution.get("history_r98_reverse_unresolved") or 0)
    complete = bool(snapshot.complete and unresolved == 0)
    status = dict(snapshot.status or {})
    status.update(
        {
            "history_fbs_contract_version": POLICY_VERSION,
            "history_fbs_scope_policy": SOURCE_MODE,
            "history_fbs_contract_unsupported_scopes": [
                f"{scheme}:{state}"
                for scheme, state in sorted(UNSUPPORTED_SCOPES)
            ],
            "history_fbs_contract_unsupported_count": len(UNSUPPORTED_SCOPES),
            "history_r98_reverse_resolution_complete": unresolved == 0,
            **resolution,
            # Reuse the existing completeness signal consumed by R97. This
            # never claims pagination actually truncated; the explicit R98
            # fields above retain the precise reason.
            "history_aux_truncated": not complete,
        }
    )
    upgraded = replace(
        snapshot,
        fbs_orders=tuple(rows),
        complete=complete,
        status=status,
    )
    LOGGER.info(
        "LOSS_R98_DBS_SCOPE shop=%s unsupported=%s reverse_candidates=%s "
        "explicit_fbo=%s expected_fbs_dbs=%s detail_resolved=%s "
        "confirmed_non_fbs=%s unresolved=%s complete=%s cache_hit=%s",
        int(shop_id),
        ",".join(
            f"{scheme}:{state}" for scheme, state in sorted(UNSUPPORTED_SCOPES)
        ),
        int(resolution.get("history_r98_reverse_candidates") or 0),
        int(resolution.get("history_r98_reverse_explicit_fbo") or 0),
        int(resolution.get("history_r98_reverse_expected_fbs_dbs") or 0),
        int(resolution.get("history_r98_reverse_detail_resolved") or 0),
        int(resolution.get("history_r98_reverse_confirmed_non_fbs") or 0),
        int(resolution.get("history_r98_reverse_unresolved") or 0),
        bool(complete),
        bool(cache_hit),
    )

    # R97's loader may have cached the pre-resolution snapshot because the
    # transport placeholder itself no longer raises. Replace that cache only
    # with a resolved complete snapshot; otherwise evict it.
    proxy = _r96.ManagerLossFbsClient(client)
    key = r75._cache_key(legacy, proxy, int(shop_id))
    if complete:
        r75._cache_put(key, upgraded)
    else:
        r75._AUX_CACHE.pop(key, None)
    return upgraded, bool(cache_hit)


def install_dbs_status_scope() -> None:
    """Install the manager-loss-only R98 compatibility layer idempotently."""

    global _INSTALLED, _LOGGED
    _r96.ManagerLossFbsClient.get_fbs_orders = get_fbs_orders
    _r96.load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _r96.POLICY_VERSION = POLICY_VERSION
    _r96.SOURCE_MODE = SOURCE_MODE
    _r96.install_manager_fbs_contract()
    _INSTALLED = True
    if not _LOGGED:
        LOGGER.info(
            "LOSS_RECONCILIATION_R98_DBS_SCOPE_LOADED: unsupported=%s "
            "finance_reverse_resolution=True public=False "
            "shared_cabinet_unchanged=True",
            ",".join(
                f"{scheme}:{status}"
                for scheme, status in sorted(UNSUPPORTED_SCOPES)
            ),
        )
        _LOGGED = True


def installed() -> bool:
    return bool(
        _INSTALLED
        and _r96.ManagerLossFbsClient.get_fbs_orders is get_fbs_orders
        and _r96.load_manager_auxiliary_snapshot
        is load_manager_auxiliary_snapshot
        and _r96.manager_fbs_hook_active()
    )


__all__ = [
    "POLICY_VERSION",
    "SOURCE_MODE",
    "UNSUPPORTED_SCOPES",
    "get_fbs_orders",
    "install_dbs_status_scope",
    "installed",
    "is_unsupported_scope",
    "load_manager_auxiliary_snapshot",
]
