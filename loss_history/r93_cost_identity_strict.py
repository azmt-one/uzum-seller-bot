from __future__ import annotations

"""R93 strict cost identity: generic raw ``id`` is never a SKU alias.

The first R93 cost guard removed mutable title matching, but its helper still
accepted ``raw.id`` as a fallback for ``skuId``. A generic ``id`` is not enough
to prove SKU identity and may belong to a product/variant/container. Cost
attribution therefore uses only explicit SKU ID, seller item code/article and
barcode fields. Missing identity reduces coverage instead of guessing profit.
"""

from collections.abc import Mapping
from typing import Any

import uzum_finance as _uzum_finance
from . import r93_data_truth_boundaries as _truth

POLICY_VERSION = 93
_INSTALLED = False


def strict_stable_cost_aliases(row: Mapping[str, Any]) -> list[str]:
    raw = row.get("raw") if isinstance(row.get("raw"), Mapping) else {}
    candidates = (
        row.get("sku_id") or raw.get("skuId") or raw.get("sku_id"),
        row.get("seller_item_code")
        or raw.get("sellerItemCode")
        or raw.get("seller_item_code")
        or raw.get("article"),
        row.get("barcode") or raw.get("barcode") or raw.get("barCode"),
    )
    aliases: list[str] = []
    for value in candidates:
        key = _uzum_finance.normalize_key(value)
        if key and key not in {"-", "—"} and key not in aliases:
            aliases.append(key)
    return aliases


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _truth._stable_cost_aliases = strict_stable_cost_aliases
    _INSTALLED = True
    _truth.LOGGER.info(
        "COST_IDENTITY_STRICT_R93_LOADED: generic_raw_id_as_sku=False explicit_sku_barcode_article_only=True"
    )


__all__ = ["POLICY_VERSION", "install", "strict_stable_cost_aliases"]
