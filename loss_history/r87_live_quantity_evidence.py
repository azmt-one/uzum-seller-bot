from __future__ import annotations

"""R87 evidence capture for zero-baseline FBO invoice lines.

The post-R86 live diagnostic for control shop 41000 still showed a precise but
insufficient state: Seller and manager-cabinet history were complete, invoice
identity mapping had no unmapped lines, yet all 2,840 union lines produced a
zero shipment baseline.  At that point adding more quantity aliases would be a
guess: the documented Seller OpenAPI already names the semantic fields
``quantityToStock`` and ``quantityAccepted``.

R87 therefore changes no loss quantity.  It captures the safe, non-secret
quantity shape that is otherwise discarded between the invoice-product DTO and
R75.  The next admin diagnostic can tell us whether zeros originate at the SKU
child, the product parent, the invoice header, or the Seller/cabinet union.

Only ids/titles, field names and numeric quantities are sampled. Authorization
headers, cookies, access tokens and raw response bodies are never captured.
"""

from collections.abc import Mapping
from typing import Any

from . import r73_invoice_quantity_recovery as _r73
from . import r79_hybrid_invoice_source as _r79
from . import r84_live_shadow_parity as _r84

FORMULA_VERSION = 22
MAPPING_STRATEGY = "r87_dual_source_quantity_recovery_with_live_evidence"
SAMPLE_LIMIT = 24

_ORIGINAL_NORMALIZE_DETAIL_ITEMS = _r73.normalize_detail_items
_ORIGINAL_INVOICE_SNAPSHOT = _r79._invoice_snapshot
_ORIGINAL_SHADOW_STATUS_PAYLOAD = _r84.shadow_status_payload
_INSTALLED = False


def _nonnegative_int(value: Any) -> int | None:
    parser = getattr(_r73, "_parse_int", None)
    if callable(parser):
        return parser(value)
    try:
        parsed = int(value)
    except (TypeError, ValueError, OverflowError):
        return None
    return parsed if parsed >= 0 else None


def _keys(value: Any, *, limit: int = 28) -> str:
    if not isinstance(value, Mapping):
        return ""
    names = sorted({str(key)[:80] for key in value.keys()}, key=str.casefold)
    return ",".join(names[: max(1, int(limit))])


def _first(source: Any, legacy: Any, *names: str) -> Any:
    if not isinstance(source, Mapping):
        return None
    return legacy._first(source, *names)


def _product_contexts(payload: Any, legacy: Any) -> list[dict[str, Any]]:
    """Mirror R73 product/child order so normalized rows can retain provenance."""

    contexts: list[dict[str, Any]] = []
    products = _r73._collect_products(payload, legacy)
    for product in products:
        children = _r73._sku_rows(product, legacy)
        if not children:
            continue
        parent_to = _r73._direct_quantity(product, _r73._TO_STOCK_KEYS)
        parent_accepted = _r73._direct_quantity(product, _r73._ACCEPTED_KEYS)
        parent_id = _first(product, legacy, "productId", "product_id", "id")
        parent_title = _first(
            product,
            legacy,
            "productTitle",
            "product_title",
            "title",
            "name",
        )
        parent_keys = _keys(product)
        for child in children:
            contexts.append(
                {
                    "raw_child_to_stock": _r73._direct_quantity(
                        child, _r73._TO_STOCK_KEYS
                    ),
                    "raw_child_accepted": _r73._direct_quantity(
                        child, _r73._ACCEPTED_KEYS
                    ),
                    "parent_to_stock": parent_to,
                    "parent_accepted": parent_accepted,
                    "sibling_count": len(children),
                    "parent_id": parent_id,
                    "parent_title": parent_title,
                    "parent_keys": parent_keys,
                    "child_keys": _keys(child),
                }
            )
    return contexts


def _annotate_normalized_rows(
    payload: Any,
    rows: list[dict[str, Any]],
    legacy: Any,
) -> None:
    contexts = _product_contexts(payload, legacy)
    exact = bool(contexts and len(contexts) == len(rows))
    for index, row in enumerate(rows):
        context = contexts[index] if exact and index < len(contexts) else {}
        row["_r87_context_exact"] = exact
        row["_r87_raw_child_quantityToStock"] = context.get(
            "raw_child_to_stock"
        )
        row["_r87_raw_child_quantityAccepted"] = context.get(
            "raw_child_accepted"
        )
        row["_r87_parent_quantityToStock"] = context.get("parent_to_stock")
        row["_r87_parent_quantityAccepted"] = context.get("parent_accepted")
        row["_r87_sibling_count"] = int(context.get("sibling_count") or 0)
        row["_r87_parent_id"] = context.get("parent_id")
        row["_r87_parent_title"] = context.get("parent_title")
        row["_r87_parent_keys"] = context.get("parent_keys") or ""
        row["_r87_child_keys"] = context.get("child_keys") or _keys(row)
        row["_r87_normalized_quantityToStock"] = _r73._direct_quantity(
            row, _r73._TO_STOCK_KEYS
        )
        row["_r87_normalized_quantityAccepted"] = _r73._direct_quantity(
            row, _r73._ACCEPTED_KEYS
        )


def _normalize_detail_items_r87(
    payload: Any,
    legacy: Any,
    *,
    fallback_extractor: Any | None = None,
):
    rows, stats = _ORIGINAL_NORMALIZE_DETAIL_ITEMS(
        payload,
        legacy,
        fallback_extractor=fallback_extractor,
    )
    normalized = [dict(row) for row in rows if isinstance(row, Mapping)]
    _annotate_normalized_rows(payload, normalized, legacy)
    return normalized, stats


def _quantity(item: Mapping[str, Any], key: str) -> int | None:
    return _nonnegative_int(item.get(key))


def _baseline(item: Mapping[str, Any]) -> int | None:
    to_stock = _quantity(item, "quantityToStock")
    accepted = _quantity(item, "quantityAccepted")
    values = [value for value in (to_stock, accepted) if value is not None]
    if not values:
        return None
    return max(values)


def _header_quantity(header: Mapping[str, Any], *names: str) -> int | None:
    folded = {str(key).casefold(): value for key, value in header.items()}
    for name in names:
        if name.casefold() not in folded:
            continue
        parsed = _nonnegative_int(folded[name.casefold()])
        if parsed is not None:
            return parsed
    return None


def _item_sample(
    wrapper: Mapping[str, Any],
    item: Mapping[str, Any],
    *,
    invoice_source: str,
) -> dict[str, Any]:
    header_raw = wrapper.get("header")
    header = header_raw if isinstance(header_raw, Mapping) else wrapper
    invoice_id = _r79._first_value(header, "id", "invoiceId", "invoice_id")
    header_to = _header_quantity(
        header,
        "totalToStock",
        "quantityToStock",
        "toStock",
        "plannedQuantity",
    )
    header_accepted = _header_quantity(
        header,
        "totalAccepted",
        "quantityAccepted",
        "acceptedQuantity",
        "accepted",
    )
    conflicts = item.get("_r86_quantity_conflicts")
    recovered = item.get("_r86_quantity_recovered_from_peer")
    return {
        "source": str(invoice_source or "unknown"),
        "invoice_id": str(invoice_id or ""),
        "sku_id": str(_r79._first_value(item, "skuId", "sku_id") or ""),
        "barcode": str(_r79._first_value(item, "barcode", "barCode", "ean") or ""),
        "sku_title": str(
            _r79._first_value(
                item,
                "skuFullTitle",
                "sku_full_title",
                "skuTitle",
                "sku_title",
                "title",
            )
            or ""
        )[:100],
        "parent_id": str(item.get("_r87_parent_id") or ""),
        "raw_child_to_stock": item.get("_r87_raw_child_quantityToStock"),
        "raw_child_accepted": item.get("_r87_raw_child_quantityAccepted"),
        "parent_to_stock": item.get("_r87_parent_quantityToStock"),
        "parent_accepted": item.get("_r87_parent_quantityAccepted"),
        "normalized_to_stock": _quantity(item, "quantityToStock"),
        "normalized_accepted": _quantity(item, "quantityAccepted"),
        "header_to_stock": header_to,
        "header_accepted": header_accepted,
        "sibling_count": int(item.get("_r87_sibling_count") or 0),
        "r73_origin": str(item.get("_r73_quantity_origin") or ""),
        "r86_peer_recovered": ",".join(str(value) for value in recovered)
        if isinstance(recovered, (list, tuple, set))
        else str(recovered or ""),
        "r86_conflicts": ",".join(str(value) for value in conflicts)
        if isinstance(conflicts, (list, tuple, set))
        else str(conflicts or ""),
        "header_keys": _keys(header),
        "parent_keys": str(item.get("_r87_parent_keys") or ""),
        "child_keys": str(item.get("_r87_child_keys") or _keys(item)),
    }


def _snapshot_evidence(snapshot: Any, *, invoice_source: str) -> dict[str, Any]:
    lines = 0
    positive_to = 0
    positive_accepted = 0
    positive_baseline = 0
    zero_baseline = 0
    missing_baseline = 0
    raw_child_positive = 0
    parent_positive_child_zero = 0
    peer_recovered = 0
    conflict_lines = 0
    context_mismatch = 0
    header_positive_invoices: set[str] = set()
    samples: list[dict[str, Any]] = []
    positive_samples: list[dict[str, Any]] = []

    for wrapper in getattr(snapshot, "invoices", ()) if snapshot is not None else ():
        if not isinstance(wrapper, Mapping):
            continue
        header_raw = wrapper.get("header")
        header = header_raw if isinstance(header_raw, Mapping) else wrapper
        invoice_id = str(
            _r79._first_value(header, "id", "invoiceId", "invoice_id") or ""
        )
        header_to = _header_quantity(
            header,
            "totalToStock",
            "quantityToStock",
            "toStock",
            "plannedQuantity",
        )
        header_accepted = _header_quantity(
            header,
            "totalAccepted",
            "quantityAccepted",
            "acceptedQuantity",
            "accepted",
        )
        if max(header_to or 0, header_accepted or 0) > 0:
            header_positive_invoices.add(invoice_id or f"row:{len(header_positive_invoices)}")

        raw_items = wrapper.get("_r70_items")
        items = raw_items if isinstance(raw_items, list) else []
        for raw in items:
            if not isinstance(raw, Mapping):
                continue
            item = dict(raw)
            lines += 1
            to_stock = _quantity(item, "quantityToStock")
            accepted = _quantity(item, "quantityAccepted")
            baseline = _baseline(item)
            positive_to += int((to_stock or 0) > 0)
            positive_accepted += int((accepted or 0) > 0)
            positive_baseline += int((baseline or 0) > 0)
            zero_baseline += int(baseline == 0)
            missing_baseline += int(baseline is None)
            raw_child_positive += int(
                max(
                    _nonnegative_int(item.get("_r87_raw_child_quantityToStock")) or 0,
                    _nonnegative_int(item.get("_r87_raw_child_quantityAccepted")) or 0,
                )
                > 0
            )
            parent_positive = max(
                _nonnegative_int(item.get("_r87_parent_quantityToStock")) or 0,
                _nonnegative_int(item.get("_r87_parent_quantityAccepted")) or 0,
            ) > 0
            if baseline == 0 and parent_positive:
                parent_positive_child_zero += 1
            peer = item.get("_r86_quantity_recovered_from_peer")
            peer_recovered += int(isinstance(peer, (list, tuple, set)) and bool(peer))
            conflicts = item.get("_r86_quantity_conflicts")
            conflict_lines += int(isinstance(conflicts, (list, tuple, set)) and bool(conflicts))
            context_mismatch += int(item.get("_r87_context_exact") is False)

            sample = _item_sample(
                wrapper,
                item,
                invoice_source=invoice_source,
            )
            if (baseline or 0) <= 0 and len(samples) < SAMPLE_LIMIT:
                samples.append(sample)
            elif (baseline or 0) > 0 and len(positive_samples) < 4:
                positive_samples.append(sample)

    if len(samples) < SAMPLE_LIMIT:
        samples.extend(positive_samples[: SAMPLE_LIMIT - len(samples)])

    return {
        "history_r87_formula_version": FORMULA_VERSION,
        "history_r87_union_lines": int(lines),
        "history_r87_union_positive_to_stock_lines": int(positive_to),
        "history_r87_union_positive_accepted_lines": int(positive_accepted),
        "history_r87_union_positive_baseline_lines": int(positive_baseline),
        "history_r87_union_zero_baseline_lines": int(zero_baseline),
        "history_r87_union_missing_baseline_lines": int(missing_baseline),
        "history_r87_union_raw_child_positive_lines": int(raw_child_positive),
        "history_r87_union_parent_positive_child_zero_lines": int(
            parent_positive_child_zero
        ),
        "history_r87_union_header_positive_invoices": len(header_positive_invoices),
        "history_r87_union_peer_recovered_lines": int(peer_recovered),
        "history_r87_union_conflict_lines": int(conflict_lines),
        "history_r87_context_mismatch_lines": int(context_mismatch),
        "history_r87_quantity_debug": samples,
    }


async def _invoice_snapshot_r87(*args: Any, **kwargs: Any):
    snapshot, proxies, invoice_source, cache_hit, diagnostics = (
        await _ORIGINAL_INVOICE_SNAPSHOT(*args, **kwargs)
    )
    payload = dict(diagnostics or {})
    payload.update(
        _snapshot_evidence(snapshot, invoice_source=str(invoice_source or "unknown"))
    )
    return snapshot, proxies, invoice_source, cache_hit, payload


def _compact_sample(value: Any) -> str:
    if not isinstance(value, Mapping):
        return "none"
    parts = [
        f"inv={str(value.get('invoice_id') or '')[:24]}",
        f"sku={str(value.get('sku_id') or '')[:24]}",
        f"child={value.get('raw_child_to_stock')}/{value.get('raw_child_accepted')}",
        f"parent={value.get('parent_to_stock')}/{value.get('parent_accepted')}",
        f"norm={value.get('normalized_to_stock')}/{value.get('normalized_accepted')}",
        f"header={value.get('header_to_stock')}/{value.get('header_accepted')}",
        f"siblings={int(value.get('sibling_count') or 0)}",
    ]
    return "|".join(parts)


def _shadow_status_payload_r87(
    live_status: Mapping[str, Any],
    parity: Mapping[str, Any],
) -> dict[str, Any]:
    payload = _ORIGINAL_SHADOW_STATUS_PAYLOAD(live_status, parity)
    for key, value in live_status.items():
        if not str(key).startswith("history_r87_"):
            continue
        payload[str(key)] = value
        suffix = str(key).removeprefix("history_")
        payload[f"history_live_shadow_{suffix}"] = value

    samples = live_status.get("history_r87_quantity_debug")
    first_sample = (
        samples[0]
        if isinstance(samples, list) and samples and isinstance(samples[0], Mapping)
        else {}
    )
    extra = (
        ";r87_v=22"
        f";r87_pos={int(live_status.get('history_r87_union_positive_baseline_lines') or 0)}"
        f";r87_zero={int(live_status.get('history_r87_union_zero_baseline_lines') or 0)}"
        f";r87_missing={int(live_status.get('history_r87_union_missing_baseline_lines') or 0)}"
        f";r87_raw_pos={int(live_status.get('history_r87_union_raw_child_positive_lines') or 0)}"
        f";r87_parent_pos_child_zero={int(live_status.get('history_r87_union_parent_positive_child_zero_lines') or 0)}"
        f";r87_header_pos={int(live_status.get('history_r87_union_header_positive_invoices') or 0)}"
        f";r87_peer={int(live_status.get('history_r87_union_peer_recovered_lines') or 0)}"
        f";r87_conflicts={int(live_status.get('history_r87_union_conflict_lines') or 0)}"
        f";r87_ctx_mismatch={int(live_status.get('history_r87_context_mismatch_lines') or 0)}"
        f";r87_sample={_compact_sample(first_sample)}"
        f";r87_child_keys={str(first_sample.get('child_keys') or '')[:500]}"
        f";r87_parent_keys={str(first_sample.get('parent_keys') or '')[:500]}"
        f";r87_header_keys={str(first_sample.get('header_keys') or '')[:500]}"
    )
    payload["history_error"] = str(payload.get("history_error") or "") + extra
    return payload


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _r73.normalize_detail_items = _normalize_detail_items_r87
    _r79._invoice_snapshot = _invoice_snapshot_r87
    _r84.shadow_status_payload = _shadow_status_payload_r87
    _INSTALLED = True


__all__ = [
    "FORMULA_VERSION",
    "MAPPING_STRATEGY",
    "install",
]
