from __future__ import annotations

"""Production glue for R73 resilient invoice quantity handling."""

from collections.abc import Iterable, Mapping
from typing import Any

FORMULA_VERSION = 15
MAPPING_STRATEGY = "r73_parent_child_quantity_recovery_partial_verified"
SOURCE_NAME = "seller_openapi_invoice_headers_plus_products_r73"


class ProductionR70Proxy:
    """Delegate R70 helpers but keep verified rows when only quantities are dirty."""

    def __init__(self, base: Any) -> None:
        self._base = base

    def __getattr__(self, name: str) -> Any:
        return getattr(self._base, name)

    def reconcile_invoice_shortfalls(
        self,
        r67: Any,
        legacy: Any,
        identity: Mapping[str, Any],
        products: Iterable[Any],
        invoices: Iterable[Mapping[str, Any]],
        *,
        shop_id: int,
        language: str = "ru",
        movement_complete: bool = True,
        catalog_complete: bool = True,
        status_seed: Mapping[str, Any] | None = None,
    ) -> Any:
        invoice_rows = [dict(row) for row in invoices if isinstance(row, Mapping)]
        clean_wrappers: list[dict[str, Any]] = []
        invalid_samples: list[str] = []
        invalid_lines = 0
        missing_to_stock = 0
        missing_accepted = 0
        conflicts = 0
        recovered_to_stock = 0
        recovered_accepted = 0

        for wrapper in invoice_rows:
            header = wrapper.get("header")
            record = header if isinstance(header, Mapping) else wrapper
            invoice_label = r67._invoice_label(legacy, {"header": record})
            raw_items = wrapper.get("_r70_items")
            items = raw_items if isinstance(raw_items, list) else self._base._extract_invoice_items(legacy, record)
            clean_items: list[dict[str, Any]] = []
            for raw in items:
                if not isinstance(raw, Mapping):
                    continue
                item = dict(raw)
                origin = str(item.get("_r73_quantity_origin") or "")
                recovered_to_stock += int("to_stock_parent_residual" in origin)
                recovered_accepted += int("accepted_parent_residual" in origin)
                to_stock, to_conflict, _ = self._base._quantity_from_tree(
                    item, self._base._TO_STOCK_KEYS
                )
                accepted, accepted_conflict, _ = self._base._quantity_from_tree(
                    item, self._base._ACCEPTED_KEYS
                )
                if to_conflict or accepted_conflict or to_stock is None or accepted is None:
                    invalid_lines += 1
                    conflicts += int(to_conflict or accepted_conflict)
                    missing_to_stock += int(to_stock is None and not to_conflict)
                    missing_accepted += int(accepted is None and not accepted_conflict)
                    if len(invalid_samples) < 20:
                        invalid_samples.append(
                            "invoice=%s;sku=%s;title=%s;reason=%s;parent_to=%s;parent_accepted=%s;siblings=%s"
                            % (
                                invoice_label or "unknown",
                                legacy._first(item, "skuId", "sku_id", "id") or "unknown",
                                str(legacy._first(item, "skuTitle", "skuFullTitle", "title") or "")[:70],
                                str(item.get("_r73_invalid_quantity") or (
                                    "quantity_conflict" if (to_conflict or accepted_conflict) else "quantity_missing"
                                )),
                                item.get("_r73_parent_quantityToStock"),
                                item.get("_r73_parent_quantityAccepted"),
                                item.get("_r73_sibling_count"),
                            )
                        )
                    continue
                clean_items.append(item)
            clean_wrapper = dict(wrapper)
            clean_wrapper["_r70_items"] = clean_items
            clean_wrappers.append(clean_wrapper)

        # No dirty quantities: preserve the exact R70/R71 behavior.
        if invalid_lines == 0:
            result = self._base.reconcile_invoice_shortfalls(
                r67,
                legacy,
                identity,
                products,
                invoice_rows,
                shop_id=shop_id,
                language=language,
                movement_complete=movement_complete,
                catalog_complete=catalog_complete,
                status_seed=status_seed,
            )
            result.status.update(
                history_r73_quantity_recovered_to_stock_rows=recovered_to_stock,
                history_r73_quantity_recovered_accepted_rows=recovered_accepted,
                history_r73_invalid_quantity_samples=[],
                history_r73_partial_verified=False,
            )
            return result

        # Compute an exact lower bound from every fully parseable line. A dirty
        # historical DTO must not erase unrelated proven loss events.
        result = self._base.reconcile_invoice_shortfalls(
            r67,
            legacy,
            identity,
            products,
            clean_wrappers,
            shop_id=shop_id,
            language=language,
            movement_complete=movement_complete,
            catalog_complete=catalog_complete,
            status_seed=status_seed,
        )

        # Only quantity dirtiness is eligible for the verified-lower-bound
        # mode. Mapping ambiguity, truncated history, etc. still fail closed.
        base_error = str(result.status.get("history_error") or "")
        can_surface_lower_bound = bool(
            movement_complete
            and base_error in {"", "invalid_invoice_quantity"}
            and not result.status.get("history_invoice_unmapped_lines")
            and not result.status.get("history_invoice_ambiguous_lines")
            and not result.status.get("history_invoice_conflicting_quantity_lines")
        )
        result.status.update(
            history_r73_quantity_recovered_to_stock_rows=recovered_to_stock,
            history_r73_quantity_recovered_accepted_rows=recovered_accepted,
            history_r73_invalid_quantity_lines=invalid_lines,
            history_r73_missing_to_stock_lines=missing_to_stock,
            history_r73_missing_accepted_lines=missing_accepted,
            history_r73_quantity_conflict_lines=conflicts,
            history_r73_invalid_quantity_samples=invalid_samples,
            history_r73_partial_verified=can_surface_lower_bound,
            history_r73_verified_lower_bound_units=sum(
                int(row.get("missing") or 0) for row in result.rows
            ),
        )
        if can_surface_lower_bound:
            # R71's merge layer only accepts authoritative results. Mark the
            # lower bound mergeable for that internal step, then the outer R73
            # wrapper restores the truthful non-authoritative status.
            result.status.update(
                history_authoritative=True,
                history_available=True,
                history_zero_authoritative=False,
                history_error="invalid_invoice_quantity_partial_verified",
                history_r73_partial_merge_pending=True,
            )
            for row in result.rows:
                row["claim_eligible"] = False
                row["reconciliation_complete"] = False
                row["evidence_level"] = "fbo_invoice_shortfall_verified_lower_bound"
                filters = list(row.get("source_filters") or [])
                if "R73_VERIFIED_LOWER_BOUND" not in filters:
                    filters.append("R73_VERIFIED_LOWER_BOUND")
                row["source_filters"] = filters
        return result


def install_detail_normalizer(
    r71: Any,
    r73_recovery: Any,
    legacy: Any,
) -> None:
    """Replace R71's flatten-first extractor with parent-aware normalization."""

    if getattr(r71, "_R73_NORMALIZER_INSTALLED", False):
        return
    original = r71._extract_detail_items

    def extract(r70: Any, legacy_arg: Any, payload: Any) -> list[dict[str, Any]]:
        rows, _stats = r73_recovery.normalize_detail_items(
            payload,
            legacy_arg,
            fallback_extractor=lambda value: original(r70, legacy_arg, value),
        )
        return rows

    r71._extract_detail_items = extract
    r71._R73_NORMALIZER_INSTALLED = True


async def merge_invoice_product_report(
    r67: Any,
    r70: Any,
    r71: Any,
    r72: Any,
    legacy: Any,
    identity: Mapping[str, Any],
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
) -> list[str]:
    proxy = ProductionR70Proxy(r70)
    remaining = await r72.merge_invoice_product_report(
        r67,
        proxy,
        r71,
        legacy,
        identity,
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=successful_filters,
        total_filters=total_filters,
        unavailable_filters=unavailable_filters,
    )

    partial = bool(scan_status.get("history_r73_partial_merge_pending"))
    scan_status["history_formula_version"] = FORMULA_VERSION
    scan_status["history_mapping_strategy"] = MAPPING_STRATEGY
    scan_status["history_invoice_source"] = SOURCE_NAME
    if partial:
        scan_status.update(
            history_authoritative=False,
            history_available=True,
            history_zero_authoritative=False,
            history_error="invalid_invoice_quantity_partial_verified",
            history_r73_partial_verified=True,
            missing_data_available=True,
            missing_source="historical_fbo_verified_lower_bound",
        )
        for row in merged.values():
            if not isinstance(row, dict):
                continue
            filters = {str(value) for value in (row.get("source_filters") or [])}
            if "R73_VERIFIED_LOWER_BOUND" not in filters:
                continue
            row["claim_eligible"] = False
            row["reconciliation_complete"] = False
            row["missing_source"] = "historical_fbo_verified_lower_bound"
    return remaining
