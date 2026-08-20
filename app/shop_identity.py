from __future__ import annotations

"""Strict Uzum shop identity helpers.

A shop id is a routing/security boundary.  Seller, organisation, merchant and
arbitrary nested object ids must never be accepted as a shop id merely because
they are integers.  Callers that operate on a known shop object may use the
root ``id`` only as a fallback when an explicit ``shopId``/``shop_id`` field is
absent.
"""

from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True)
class ShopIdentity:
    shop_id: int | None
    source: str
    conflict: bool = False


def _positive_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError, OverflowError):
        return None
    return number if number > 0 else None


def resolve_shop_identity(shop: Any, *, allow_root_id: bool = True) -> ShopIdentity:
    """Resolve one known shop object without recursive generic-id guessing.

    Precedence is explicit shop id first.  ``sellerId``/``organizationId`` are
    deliberately ignored.  Known nested ``shop`` wrappers are supported, but
    arbitrary nested dictionaries are never scanned for an ``id`` field.
    """

    if not isinstance(shop, Mapping):
        return ShopIdentity(None, "invalid_source")

    explicit_values: list[tuple[str, int]] = []
    for key in ("shopId", "shop_id"):
        value = _positive_int(shop.get(key))
        if value is not None:
            explicit_values.append((key, value))

    if explicit_values:
        unique = {value for _, value in explicit_values}
        if len(unique) != 1:
            return ShopIdentity(None, "conflicting_explicit_shop_ids", True)
        selected = explicit_values[0][1]
        root_id = _positive_int(shop.get("id")) if allow_root_id else None
        # A root id can legitimately describe another entity in mixed DTOs.
        # Explicit shopId remains authoritative; record the conflict for
        # diagnostics rather than routing by the weaker field.
        return ShopIdentity(
            selected,
            explicit_values[0][0],
            bool(root_id is not None and root_id != selected),
        )

    for container_name in ("shop", "sellerShop", "seller_shop"):
        nested = shop.get(container_name)
        if isinstance(nested, Mapping):
            nested_identity = resolve_shop_identity(nested, allow_root_id=True)
            if nested_identity.shop_id is not None or nested_identity.conflict:
                return ShopIdentity(
                    nested_identity.shop_id,
                    f"{container_name}.{nested_identity.source}",
                    nested_identity.conflict,
                )

    if allow_root_id:
        root_id = _positive_int(shop.get("id"))
        if root_id is not None:
            return ShopIdentity(root_id, "id")

    return ShopIdentity(None, "shop_id_missing")


def extract_shop_id(shop: Any, *, allow_root_id: bool = True) -> int | None:
    return resolve_shop_identity(shop, allow_root_id=allow_root_id).shop_id


def shop_identity_diagnostic(shop: Any, *, allow_root_id: bool = True) -> dict[str, Any]:
    """Return safe structural diagnostics without raw payload values/secrets."""

    identity = resolve_shop_identity(shop, allow_root_id=allow_root_id)
    keys = sorted(str(key)[:80] for key in shop)[:24] if isinstance(shop, Mapping) else []
    return {
        "shop_id": identity.shop_id,
        "source": identity.source,
        "conflict": identity.conflict,
        "keys": keys,
        "has_seller_id": bool(isinstance(shop, Mapping) and any(key in shop for key in ("sellerId", "seller_id"))),
        "has_organization_id": bool(isinstance(shop, Mapping) and any(key in shop for key in ("organizationId", "organization_id"))),
    }


__all__ = [
    "ShopIdentity",
    "extract_shop_id",
    "resolve_shop_identity",
    "shop_identity_diagnostic",
]
