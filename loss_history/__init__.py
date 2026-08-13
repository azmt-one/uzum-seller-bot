from __future__ import annotations

"""Compatibility layer for historical FBO loss reconciliation.

The legacy implementation remains in ``loss_history.py``. R55 added
documented SKU identity matching. R59 scopes stable IDs that no longer exist
in the current catalogue and maps documented SKU characteristics. R61 uses
net sales (sold minus buyer returns), scopes deleted invoice SKUs, and requires
the complete accepted-FBO SKU scope before a zero is trusted.
"""

import importlib.util
import sys
from collections import defaultdict
from collections.abc import Iterable, Mapping
from pathlib import Path
from typing import Any


_LEGACY_NAME = "_sellerpro_loss_history_legacy_r55"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "loss_history.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover - deployment guard
    raise ImportError("Unable to load historical loss implementation")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

_original_aliases = _legacy._aliases
_original_catalog = _legacy._catalog
_original_invoice_items = _legacy._invoice_items
_original_reconcile_historical_fbo = _legacy.reconcile_historical_fbo


def _append_alias(aliases: list[str], prefix: str, value: str) -> None:
    value = str(value or "").strip()
    if not value or value in {"-", "—"}:
        return
    alias = f"{prefix}:{value}"
    if alias not in aliases:
        aliases.append(alias)


def _title_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []
    for field in (
        "skuFullTitle",
        "sku_full_title",
        "skuTitle",
        "sku_title",
        "c",
    ):
        value = _legacy._first(source, field)
        normalized = _legacy._normal_text(value)
        if normalized and normalized not in values:
            values.append(normalized)
    return values


def _product_title_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []
    for field in ("productTitle", "product_title"):
        value = _legacy._first(source, field)
        normalized = _legacy._normal_text(value)
        if normalized and normalized not in values:
            values.append(normalized)
    return values


def _characteristic_values(source: Mapping[str, Any]) -> list[str]:
    values: list[str] = []

    def add(value: Any) -> None:
        if isinstance(value, Mapping):
            for nested in value.values():
                add(nested)
            return
        if isinstance(value, (list, tuple, set)):
            for nested in value:
                add(nested)
            return
        normalized = _legacy._normal_text(value)
        if not normalized:
            return
        candidates = [normalized]
        separated = normalized.replace(";", "|").replace(",", "|")
        candidates.extend(part.strip() for part in separated.split("|"))
        for part in list(candidates):
            for separator in (":", "="):
                if separator in part:
                    candidates.append(part.split(separator, 1)[1].strip())
        for candidate in candidates:
            if candidate and candidate not in values:
                values.append(candidate)

    for field in (
        "skuCharValue",
        "sku_char_value",
        "characteristics",
    ):
        add(_legacy._first(source, field))
    return values


def _enhanced_aliases(source: Mapping[str, Any]) -> tuple[str, ...]:
    aliases = list(_original_aliases(source))

    # Keep both short and full SKU titles because catalogue, invoice, FBS and
    # finance endpoints do not always use the same title representation.
    sku_titles = _title_values(source)
    for title in sku_titles:
        _append_alias(aliases, "title", title)

    product_id = _legacy._identifier(
        _legacy._first(source, "productId", "product_id")
    )
    if product_id:
        _append_alias(aliases, "product", product_id)
        for title in sku_titles:
            _append_alias(aliases, "productsku", f"{product_id}|{title}")
        for characteristic in _characteristic_values(source):
            _append_alias(
                aliases,
                "productchar",
                f"{product_id}|{characteristic}",
            )

    # Finance rows document productTitle + skuTitle and can lack skuId.
    for product_title in _product_title_values(source):
        for sku_title in sku_titles:
            _append_alias(
                aliases,
                "titlesku",
                f"{product_title}|{sku_title}",
            )

    return tuple(aliases)


def _candidate_keys(
    aliases: Iterable[str],
    alias_index: Mapping[str, set[str]],
    prefixes: tuple[str, ...],
) -> set[str]:
    candidates: set[str] = set()
    for alias in aliases:
        if alias.startswith(prefixes):
            candidates.update(alias_index.get(alias, set()))
    return candidates


def _enhanced_resolve_alias(
    source: Mapping[str, Any],
    alias_index: Mapping[str, set[str]],
) -> tuple[str | None, bool]:
    aliases = _enhanced_aliases(source)

    strong_aliases = [
        alias
        for alias in aliases
        if alias.startswith(("sku:", "barcode:", "seller:"))
    ]
    strong = _candidate_keys(
        aliases,
        alias_index,
        ("sku:", "barcode:", "seller:"),
    )
    if len(strong) == 1:
        return next(iter(strong)), False
    if len(strong) > 1:
        return None, True
    if strong_aliases:
        # A documented stable SKU identity that is absent from the current
        # catalogue is an old/deleted SKU. Never reattach it to a current SKU
        # merely because a reused title happens to match.
        return None, False

    product_aliases = [
        alias for alias in aliases if alias.startswith("product:")
    ]
    product_candidates = _candidate_keys(
        aliases,
        alias_index,
        ("product:",),
    )
    if product_aliases and not product_candidates:
        return None, False

    ambiguous = False
    for prefixes in (
        ("productsku:",),
        ("productchar:",),
        ("titlesku:",),
        ("photo:",),
        ("title:",),
        ("product:",),
    ):
        candidates = _candidate_keys(aliases, alias_index, prefixes)
        if len(candidates) == 1:
            return next(iter(candidates)), False
        if len(candidates) > 1:
            ambiguous = True
    return None, ambiguous


def _enhanced_catalog(
    products: Iterable[Any],
    *,
    language: str,
) -> tuple[dict[str, dict[str, Any]], dict[str, set[str]], int]:
    """Add product-scoped aliases that the legacy catalogue omitted.

    ``flatten_sku_rows`` keeps product_id on the flattened row but the legacy
    alias input was built from the raw SKU mapping only. Finance rows therefore
    had ``productId + skuTitle`` while the catalogue index had no matching
    product-scoped key. R55 augments the index after the tested legacy catalogue
    has been built; counters and duplicate-conflict semantics remain unchanged.
    """

    product_rows = [item for item in products if isinstance(item, dict)]
    catalog, alias_index, conflicts = _original_catalog(
        product_rows,
        language=language,
    )

    # Preserve defaultdict-like behaviour expected by the resolver while
    # copying the original sets so no caller-owned structure is mutated.
    enhanced_index: dict[str, set[str]] = defaultdict(set)
    for alias, keys in alias_index.items():
        enhanced_index[alias].update(keys)

    for key, item in catalog.items():
        source = dict(item.get("raw") or {})
        source.update(
            {
                "product_id": item.get("product_id"),
                "product_title": item.get("product_title"),
                "sku_id": item.get("sku_id"),
                "barcode": item.get("barcode"),
                "seller_item_code": item.get("seller_item_code"),
                "sku_full_title": item.get("sku_full_title"),
                "sku_title": item.get("sku_title"),
            }
        )
        extra_aliases = list(_enhanced_aliases(source))
        existing = list(item.get("aliases") or [])
        for alias in extra_aliases:
            enhanced_index[alias].add(key)
            if alias not in existing:
                existing.append(alias)
        item["aliases"] = existing

    return catalog, enhanced_index, conflicts


def _enhanced_invoice_items(
    record: Mapping[str, Any],
) -> Iterable[Mapping[str, Any]]:
    for item in _original_invoice_items(record):
        copied = dict(item)
        # SkuForInvoiceDto exposes the SKU identifier as `id` rather than
        # `skuId`. Translate that documented shape into the canonical resolver
        # field. If a deployment uses a different id semantic, no unique match
        # is made and the normal fail-closed path remains active.
        if _legacy._first(copied, "skuId", "sku_id") is None:
            invoice_sku_id = _legacy._first(copied, "id")
            if invoice_sku_id is not None:
                copied["skuId"] = invoice_sku_id
        yield copied


def _reconcile_historical_fbo_r61(*args: Any, **kwargs: Any) -> Any:
    result = _original_reconcile_historical_fbo(*args, **kwargs)
    result.status["history_formula_version"] = 5
    result.status["history_mapping_strategy"] = (
        "r61_net_sold_scoped_ledger"
    )
    return result


# Functions defined in the legacy module resolve these names from that module's
# globals at call time, so patching only the identity helpers leaves the rest of
# the reconciliation implementation untouched.
_legacy._aliases = _enhanced_aliases
_legacy._catalog = _enhanced_catalog
_legacy._resolve_alias = _enhanced_resolve_alias
_legacy._invoice_items = _enhanced_invoice_items
_legacy.reconcile_historical_fbo = _reconcile_historical_fbo_r61

for _name in dir(_legacy):
    if _name.startswith("__"):
        continue
    globals()[_name] = getattr(_legacy, _name)

reconcile_historical_fbo = _reconcile_historical_fbo_r61
HistoricalLossResult = _legacy.HistoricalLossResult
FBS_STATUSES = _legacy.FBS_STATUSES
HISTORY_FBS_PAGE_SIZE = _legacy.HISTORY_FBS_PAGE_SIZE
HISTORY_FINANCE_PAGE_SIZE = _legacy.HISTORY_FINANCE_PAGE_SIZE
HISTORY_INVOICE_PAGE_SIZE = _legacy.HISTORY_INVOICE_PAGE_SIZE
clear_history_cache = _legacy.clear_history_cache
load_historical_fbo_losses = _legacy.load_historical_fbo_losses
merge_historical_fbo_fallback = _legacy.merge_historical_fbo_fallback
merge_historical_fbo_report = _legacy.merge_historical_fbo_report

__all__ = [
    "HistoricalLossResult",
    "FBS_STATUSES",
    "HISTORY_FBS_PAGE_SIZE",
    "HISTORY_FINANCE_PAGE_SIZE",
    "HISTORY_INVOICE_PAGE_SIZE",
    "clear_history_cache",
    "load_historical_fbo_losses",
    "merge_historical_fbo_fallback",
    "merge_historical_fbo_report",
    "reconcile_historical_fbo",
]
