from __future__ import annotations

"""R55 compatibility layer for historical FBO loss reconciliation.

The legacy implementation remains in ``loss_history.py``.  This package is
preferred by Python's import machinery and loads that implementation under an
internal module name, then upgrades only the SKU identity resolver.

Why this exists:
- FBO invoice ``SkuForInvoiceDto`` exposes the SKU identifier as ``id``;
- finance rows do not expose ``skuId`` and instead expose ``productId`` plus
  ``skuTitle``;
- older/current catalogue titles can differ between ``skuFullTitle`` and
  ``skuTitle``.

The resolver stays fail-closed: a movement is accepted only when the available
identities point to one unique current SKU.
"""

import importlib.util
import sys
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


def _enhanced_aliases(source: Mapping[str, Any]) -> tuple[str, ...]:
    aliases = list(_original_aliases(source))

    # Keep both short and full SKU titles.  The product endpoint and invoice /
    # finance endpoints do not always return the same title representation.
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

    # Finance rows have productTitle + skuTitle even when a historic product ID
    # is unavailable in an older payload.  The combined title remains much
    # safer than matching a SKU title alone.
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

    # Direct market / seller identifiers must themselves be unique.  If the
    # catalogue contains a duplicate strong identity, do not guess.
    strong = _candidate_keys(
        aliases,
        alias_index,
        ("sku:", "barcode:", "seller:"),
    )
    if len(strong) == 1:
        return next(iter(strong)), False
    if len(strong) > 1:
        return None, True

    ambiguous = False
    # productId + SKU title is the documented bridge for finance rows which do
    # not contain skuId.  Product title + SKU title is a secondary bridge for
    # older payloads.  Plain title/product matches are last-resort and only
    # accepted when unique.
    for prefixes in (
        ("productsku:",),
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


def _enhanced_invoice_items(
    record: Mapping[str, Any],
) -> Iterable[Mapping[str, Any]]:
    for item in _original_invoice_items(record):
        copied = dict(item)
        # Uzum Seller OpenAPI documents SkuForInvoiceDto.id as the SKU
        # identifier inside an FBO invoice.  Translate it to the identity name
        # used by the catalogue resolver.  If it is not the same market SKU ID,
        # it simply produces no candidate and the resolver falls back safely.
        if _legacy._first(copied, "skuId", "sku_id") is None:
            invoice_sku_id = _legacy._first(copied, "id")
            if invoice_sku_id is not None:
                copied["skuId"] = invoice_sku_id
        yield copied


def _reconcile_historical_fbo_r55(*args: Any, **kwargs: Any) -> Any:
    result = _original_reconcile_historical_fbo(*args, **kwargs)
    result.status["history_formula_version"] = 2
    result.status["history_mapping_strategy"] = "r55_documented_sku_identity"
    return result


# Patch the globals used by functions defined in the legacy module.  This keeps
# the rest of the well-tested reconciliation code unchanged.
_legacy._aliases = _enhanced_aliases
_legacy._resolve_alias = _enhanced_resolve_alias
_legacy._invoice_items = _enhanced_invoice_items
_legacy.reconcile_historical_fbo = _reconcile_historical_fbo_r55

# Re-export the legacy module surface so existing imports remain compatible.
for _name in dir(_legacy):
    if _name.startswith("__"):
        continue
    globals()[_name] = getattr(_legacy, _name)

# Ensure the upgraded callables themselves are visible after the bulk export.
reconcile_historical_fbo = _reconcile_historical_fbo_r55

# Explicit public bindings help static analysis and document the supported API.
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
