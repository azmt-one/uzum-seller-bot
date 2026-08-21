from __future__ import annotations

"""R96 exact manager FBS contract for loss reconciliation only.

The authenticated Uzum Dashboard contract for ``/seller/fbs/v2/orders``
requires ``scheme`` and ``statuses``.  ``places`` is optional and represents
one place value (``STOCK`` or ``DROP_OFF``); it must not be synthesized as the
comma-separated value ``STOCK,DROP_OFF``.

Older loss-only experiments either inherited that invalid compound ``places``
value from the shared cabinet helper or removed the required scheme/status
filters.  Both shapes are rejected by the live cabinet with HTTP 400.

This module deliberately does not modify ``UzumCabinetClient``.  It wraps a
manager client only while the historical loss reconciler loads FBS/DBS orders,
so order watching and every unrelated bot feature keep their existing code.
"""

from collections.abc import Sequence
from dataclasses import replace
from typing import Any
from urllib.parse import urlencode

from . import r79_hybrid_invoice_source as _r79

POLICY_VERSION = 96
SOURCE_MODE = "manager_sdk_fbs_v2_required_scheme_status_no_compound_places"

# Public Uzum Dashboard SDK status set. Keep the tuple explicit so a manager
# session cannot silently use the smaller legacy watcher subset.
DOCUMENTED_FBS_STATUSES = (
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
DOCUMENTED_SCHEMES = {"FBS", "DBS"}
DOCUMENTED_PLACES = {"STOCK", "DROP_OFF"}

_INSTALLED = False


def _single_status(
    *,
    status: str | None,
    statuses: str | Sequence[str] | None,
) -> str:
    value: Any = statuses if statuses not in (None, "") else status
    if isinstance(value, str):
        normalized = value.strip().upper()
    elif isinstance(value, Sequence):
        normalized_values = [
            str(item).strip().upper() for item in value if str(item).strip()
        ]
        if len(normalized_values) != 1:
            raise ValueError("manager_fbs_requires_single_status")
        normalized = normalized_values[0]
    else:
        normalized = ""
    if normalized not in DOCUMENTED_FBS_STATUSES:
        raise ValueError("manager_fbs_status_not_documented")
    return normalized


def _single_place(value: str | Sequence[str] | None) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, str):
        normalized = value.strip().upper()
    elif isinstance(value, Sequence):
        normalized_values = [
            str(item).strip().upper() for item in value if str(item).strip()
        ]
        if len(normalized_values) != 1:
            raise ValueError("manager_fbs_compound_places_forbidden")
        normalized = normalized_values[0]
    else:
        raise ValueError("manager_fbs_place_invalid")
    if normalized not in DOCUMENTED_PLACES:
        raise ValueError("manager_fbs_place_not_documented")
    return normalized


class ManagerLossFbsClient:
    """Loss-only proxy that applies the documented Dashboard FBS-v2 contract."""

    history_source_kind = "manager_cabinet"
    history_fbs_statuses = DOCUMENTED_FBS_STATUSES

    def __init__(self, client: Any) -> None:
        self._client = client

    def __getattr__(self, name: str) -> Any:
        return getattr(self._client, name)

    async def get_fbs_orders(
        self,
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
        resolved_scheme = str(scheme or "").strip().upper()
        if resolved_scheme not in DOCUMENTED_SCHEMES:
            raise ValueError("manager_fbs_scheme_required")
        resolved_status = _single_status(status=status, statuses=statuses)
        resolved_place = _single_place(places)
        # dateFrom/dateTo are not part of the public Dashboard v2 list contract.
        # The loss loader never supplies them; fail closed rather than inventing
        # an unsupported query shape if a future caller does.
        if date_from is not None or date_to is not None:
            raise ValueError("manager_fbs_date_filter_not_documented")

        params: dict[str, Any] = {
            "page": max(0, int(page)),
            "size": max(1, min(50, int(size))),
            "scheme": resolved_scheme,
            "statuses": resolved_status,
            "shopIds": str(int(shop_id)),
            "sortBy": str(sort_by or "CREATED_DATE"),
            "sortOrder": str(sort_order or "DESC").upper(),
        }
        if resolved_place is not None:
            params["places"] = resolved_place

        request = getattr(self._client, "request", None)
        if not callable(request):
            raise TypeError("manager_cabinet_request_unavailable")
        return await request(
            "GET",
            f"/seller/fbs/v2/orders?{urlencode(params)}",
            audit_shop_id=int(shop_id),
            accept_language=str(getattr(self._client, "language", "ru") or "ru"),
        )


async def load_manager_auxiliary_snapshot(
    r75: Any,
    legacy: Any,
    client: Any,
    shop_id: int,
) -> tuple[Any, bool]:
    """Reuse the existing R75 loader with only its FBS transport replaced."""

    proxy = ManagerLossFbsClient(client)
    snapshot, cache_hit = await r75.load_auxiliary_snapshot(
        legacy,
        proxy,
        int(shop_id),
    )
    status = dict(getattr(snapshot, "status", {}) or {})
    status.update(
        {
            "history_fbs_source_mode": SOURCE_MODE,
            "history_fbs_status_scope": list(DOCUMENTED_FBS_STATUSES),
            "history_fbs_compound_places": False,
            "history_fbs_contract_version": POLICY_VERSION,
        }
    )
    return replace(snapshot, status=status), bool(cache_hit)


def install_manager_fbs_contract() -> None:
    """Idempotently enforce the loss-only manager auxiliary hook.

    R96 used to return early after the first install.  The loss stack is built
    from several late monkey-patch policy layers, so a later import/reload can
    replace the hook while ``_INSTALLED`` remains true.  Reassigning the same
    function is harmless and guarantees that every manager diagnostic enters
    the documented FBS-v2 transport instead of the legacy broad-contract probe.
    """

    global _INSTALLED
    _r79._load_manager_auxiliary_snapshot = load_manager_auxiliary_snapshot
    _INSTALLED = True


def manager_fbs_hook_active() -> bool:
    """Return whether R79 currently points at the R96 manager loader."""

    return _r79._load_manager_auxiliary_snapshot is load_manager_auxiliary_snapshot


async def merge_manager_historical_fbo_report(
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
    cabinet_client: Any | None = None,
) -> list[str]:
    """Run the live movement pipeline directly for manager diagnostics.

    This intentionally bypasses the old control-reference selector in the
    package facade. Current R90/R92/R93 wrappers, when installed, still wrap
    ``r79.merge_flow_report`` and therefore keep their fail-closed publication
    policy. Market Plus remains QA evidence, never a production data source.
    """

    del cabinet_client
    # Reassert on every invocation. This is deliberately stronger than a
    # one-time import hook because the reconciliation stack installs multiple
    # wrappers and BotHost can reuse a long-lived interpreter between actions.
    install_manager_fbs_contract()
    hook_active = manager_fbs_hook_active()
    scan_status.update(
        {
            "history_manager_contract_version": POLICY_VERSION,
            "history_manager_fbs_contract": SOURCE_MODE,
            "history_manager_fbs_hook_active": hook_active,
        }
    )
    if not hook_active:  # pragma: no cover - assignment above is deterministic
        raise RuntimeError("manager_fbs_hook_not_active")

    # Import lazily to avoid a package-initialization cycle.
    import loss_history as root

    remaining = await _r79.merge_flow_report(
        root._r67_invoice_shortfall,
        root._r70_loss_reconciliation,
        root._r71_invoice_products_source,
        root._r72_invoice_detail_cache,
        root._r75_flow_reconciliation,
        root._legacy,
        root._identity,
        client,
        None,
        int(shop_id),
        list(products),
        scan_status,
        merged,
        row_key,
        successful_filters=int(successful_filters),
        total_filters=int(total_filters),
        unavailable_filters=list(unavailable_filters),
    )
    # Preserve the route markers even if an outer policy wrapper mutates other
    # history status fields after the core reconciliation returns.
    scan_status["history_manager_contract_version"] = POLICY_VERSION
    scan_status["history_manager_fbs_contract"] = SOURCE_MODE
    scan_status["history_manager_fbs_hook_active"] = manager_fbs_hook_active()
    return list(remaining)


__all__ = [
    "DOCUMENTED_FBS_STATUSES",
    "DOCUMENTED_PLACES",
    "DOCUMENTED_SCHEMES",
    "ManagerLossFbsClient",
    "POLICY_VERSION",
    "SOURCE_MODE",
    "install_manager_fbs_contract",
    "load_manager_auxiliary_snapshot",
    "manager_fbs_hook_active",
    "merge_manager_historical_fbo_report",
]
