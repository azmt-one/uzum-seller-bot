from __future__ import annotations

"""R93 strict cost identity and legacy-cache provenance guard.

The first R93 cost guard removed mutable title matching, but its helper still
accepted ``raw.id`` as a fallback for ``skuId``. A generic ``id`` is not enough
to prove SKU identity and may belong to a product/variant/container.

Legacy cache rows need an additional boundary: before R93, ``uzum_finance`` also
persisted ``raw.id`` into the ``sku_id`` column. Therefore an old positive-cost
row whose only identifier is cached ``sku_id`` cannot prove that the value ever
came from an explicit Seller API ``skuId``. Reader-side cache attribution trusts
seller item code/article and barcode only; explicit SKU IDs remain safe for new
in-memory normalization, but skuId-only cached cost coverage fails closed until
a future schema stores identity provenance explicitly.
"""

from collections.abc import Mapping
from typing import Any, Callable

import uzum_finance as _uzum_finance
from . import r93_cost_cache_truth as _cache
from . import r93_data_truth_boundaries as _truth

POLICY_VERSION = 93
_INSTALLED = False
_ORIGINAL_TRUTH_FINANCE_STOCK_RECORD = _truth.finance_stock_record


def strict_stable_cost_aliases(row: Mapping[str, Any]) -> list[str]:
    """Use only explicit current-row SKU/barcode/article identity."""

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


def strict_finance_stock_record(row: dict[str, Any]) -> dict[str, Any]:
    """Prevent generic raw id from being persisted in the sku_id cache column."""

    record = _ORIGINAL_TRUTH_FINANCE_STOCK_RECORD(row)
    raw = row.get("raw") if isinstance(row.get("raw"), Mapping) else {}
    explicit_sku = row.get("sku_id") or raw.get("skuId") or raw.get("sku_id")
    if explicit_sku in (None, "", "-", "—"):
        record["sku_id"] = ""
    return record


def strict_cache_aliases_from_db(
    rows: list[Mapping[str, Any]],
    normalize: Callable[[Any], str],
) -> set[str]:
    """Trust only legacy DB columns whose provenance was never generic raw id."""

    aliases: set[str] = set()
    for row in rows:
        for field in ("barcode", "seller_item_code"):
            value = row.get(field)
            key = str(normalize(value) or "").strip()
            if key and key not in {"-", "—"}:
                aliases.add(key)
    return aliases


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _truth._stable_cost_aliases = strict_stable_cost_aliases
    _truth.finance_stock_record = strict_finance_stock_record
    _uzum_finance.stock_record = strict_finance_stock_record
    _cache.stable_cost_aliases_from_db = strict_cache_aliases_from_db
    _INSTALLED = True
    _truth.LOGGER.info(
        "COST_IDENTITY_STRICT_R93_LOADED: generic_raw_id_as_sku=False "
        "new_cache_generic_sku_id=False legacy_cached_sku_id_trusted=False "
        "cached_barcode_article_only=True"
    )


__all__ = [
    "POLICY_VERSION",
    "install",
    "strict_cache_aliases_from_db",
    "strict_finance_stock_record",
    "strict_stable_cost_aliases",
]
