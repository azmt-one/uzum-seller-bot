from __future__ import annotations

"""Production glue for R73 resilient invoice quantity handling."""

from collections.abc import Iterable, Mapping
from typing import Any

FORMULA_VERSION = 15
MAPPING_STRATEGY = "r73_parent_child_quantity_recovery_partial_verified"
SOURCE_NAME = "seller_openapi_invoice_headers_plus_products_r73"
PARTIAL_FILTER = "HISTORICAL_QUANTITY_PARTIAL"


class ProductionR70Proxy:
    """Delegate R70 helpers but keep safe verified rows when quantities are dirty."""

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
        product_rows = [row for row in products if isinstance(row, dict)]
        invoice_rows = [dict(row) for row in invoices if isinstance(row, Mapping)]
        clean_wrappers: list[dict[str, Any]] = []
        invalid_samples: list[str] = []
        invalid_lines = 0
        missing_to_stock = 0
        missing_accepted = 0
        conflicts = 0
        recovered_to_stock = 0
        recovered_accepted = 0
        tainted_keys: set[str] = set()
        global_taint = False

        _catalog, alias_index, _duplicate_conflicts = identity["catalog"](
            product_rows, language=language
        )
        resolve = identity["resolve"]

        for wrapper in invoice_rows:
            header = wrapper.get("header")
            record = header if isinstance(header, Mapping) else wrapper
            invoice_label = r67._invoice_label(legacy, {"header": record})
            raw_items = wrapper.get("_r70_items")
            items = (
                raw_items
                if isinstance(raw_items, list)
                else self._base._extract_invoice_items(legacy, record)
            )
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
                if (
                    to_conflict
                    or accepted_conflict
                    or to_stock is None
                    or accepted is None
                ):
                    invalid_lines += 1
                    conflicts += int(to_conflict or accepted_conflict)
                    missing_to_stock += int(to_stock is None and not to_conflict)
                    missing_accepted += int(
                        accepted is None and not accepted_conflict
                    )

                    resolved, is_ambiguous = resolve(item, alias_index)
                    stable = self._base._stable_group_key(r67, legacy, item)
                    dirty_key = None if is_ambiguous else (resolved or stable)
                    if dirty_key:
                        tainted_keys.add(str(dirty_key))
                    else:
                        # Unknown SKU identity can affect recovery of any full
                        # reject. Valid partial shortfalls remain independent.
                        global_taint = True

                    if len(invalid_samples) < 20:
                        invalid_samples.append(
                            "invoice=%s;sku=%s;title=%s;reason=%s;"
                            "parent_to=%s;parent_accepted=%s;siblings=%s"
                            % (
                                invoice_label or "unknown",
                                legacy._first(
                                    item, "skuId", "sku_id", "id"
                                )
                                or "unknown",
                                str(
                                    legacy._first(
                                        item,
                                        "skuTitle",
                                        "skuFullTitle",
                                        "title",
                                    )
                                    or ""
                                )[:70],
                                str(
                                    item.get("_r73_invalid_quantity")
                                    or (
                                        "quantity_conflict"
                                        if (to_conflict or accepted_conflict)
                                        else "quantity_missing"
                                    )
                                ),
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

        if invalid_lines == 0:
            result = self._base.reconcile_invoice_shortfalls(
                r67,
                legacy,
                identity,
                product_rows,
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
                history_r73_invalid_quantity_lines=0,
                history_r73_partial_verified=False,
            )
            return result

        result = self._base.reconcile_invoice_shortfalls(
            r67,
            legacy,
            identity,
            product_rows,
            clean_wrappers,
            shop_id=shop_id,
            language=language,
            movement_complete=movement_complete,
            catalog_complete=catalog_complete,
            status_seed=status_seed,
        )

        # Dropping a dirty row can overstate a full reject if that dirty row was
        # actually its later acceptance. For tainted SKUs keep only valid
        # partial shortfalls. Untainted SKUs keep their full R70 reconciliation.
        verified_rows: list[dict[str, Any]] = []
        excluded_reject_units = 0
        for source in result.rows:
            row = dict(source)
            key = str(row.get("sku_key") or "")
            tainted = global_taint or key in tainted_keys
            if tainted:
                partial = max(
                    0, int(row.get("invoice_partial_shortfall") or 0)
                )
                original_missing = max(0, int(row.get("missing") or 0))
                excluded_reject_units += max(0, original_missing - partial)
                if partial <= 0:
                    continue
                row["missing"] = partial
                row["gap"] = partial
                row["invoice_shortfall_missing"] = partial
                row[
                    "invoice_verified_lower_bound_excluded_reject_units"
                ] = max(0, original_missing - partial)
            verified_rows.append(row)
        result.rows[:] = verified_rows

        base_error = str(result.status.get("history_error") or "")
        verified_units = sum(
            int(row.get("missing") or 0) for row in result.rows
        )
        can_surface_lower_bound = bool(
            movement_complete
            and verified_units > 0
            and base_error in {"", "invalid_invoice_quantity"}
            and not result.status.get("history_invoice_unmapped_lines")
            and not result.status.get("history_invoice_ambiguous_lines")
            and not result.status.get(
                "history_invoice_conflicting_quantity_lines"
            )
        )
        result.status.update(
            history_r73_quantity_recovered_to_stock_rows=recovered_to_stock,
            history_r73_quantity_recovered_accepted_rows=recovered_accepted,
            history_r73_invalid_quantity_lines=invalid_lines,
            history_r73_missing_to_stock_lines=missing_to_stock,
            history_r73_missing_accepted_lines=missing_accepted,
            history_r73_quantity_conflict_lines=conflicts,
            history_r73_invalid_quantity_samples=invalid_samples,
            history_r73_tainted_skus=len(tainted_keys),
            history_r73_global_taint=global_taint,
            history_r73_excluded_uncertain_reject_units=excluded_reject_units,
            history_r73_partial_verified=can_surface_lower_bound,
            history_r73_verified_lower_bound_units=verified_units,
        )
        if can_surface_lower_bound:
            # R71 merges only positive evidence marked authoritative. This flag
            # means every EMITTED row is verified, not that the history is
            # complete. ``history_zero_authoritative=False`` explicitly forbids
            # treating absence of additional rows as proof of zero loss.
            result.status.update(
                history_authoritative=True,
                history_available=True,
                history_zero_authoritative=False,
                history_error="invalid_invoice_quantity_partial_verified",
                history_r73_partial_merge_pending=True,
                history_scope_complete=False,
            )
            for row in result.rows:
                row["claim_eligible"] = False
                row["reconciliation_complete"] = False
                row[
                    "evidence_level"
                ] = "fbo_invoice_shortfall_verified_lower_bound"
                filters = list(row.get("source_filters") or [])
                if "R73_VERIFIED_LOWER_BOUND" not in filters:
                    filters.append("R73_VERIFIED_LOWER_BOUND")
                row["source_filters"] = filters
        else:
            result.rows.clear()
            result.status.update(
                history_authoritative=False,
                history_available=False,
                history_zero_authoritative=False,
                history_error="invalid_invoice_quantity",
                history_candidate_rows=0,
                history_candidate_units=0,
            )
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
            fallback_extractor=lambda value: original(
                r70, legacy_arg, value
            ),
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
            # Positive rows are individually verified and may be shown. The
            # separate zero flag remains false so this partial history can
            # NEVER certify that no other losses exist.
            history_authoritative=True,
            history_available=True,
            history_zero_authoritative=False,
            history_error="invalid_invoice_quantity_partial_verified",
            history_r73_partial_verified=True,
            history_scope_complete=False,
            missing_data_available=True,
            missing_source="historical_fbo_reconciliation",
        )
        for row in merged.values():
            if not isinstance(row, dict):
                continue
            filters = {str(value) for value in (row.get("source_filters") or [])}
            if "R73_VERIFIED_LOWER_BOUND" not in filters:
                continue
            row["claim_eligible"] = False
            row["reconciliation_complete"] = False
            row["missing_source"] = "historical_fbo_reconciliation"
        if PARTIAL_FILTER not in remaining:
            remaining.append(PARTIAL_FILTER)

    invalid = int(scan_status.get("history_r73_invalid_quantity_lines") or 0)
    samples = list(scan_status.get("history_r73_invalid_quantity_samples") or [])
    legacy.LOGGER.info(
        "R73 quantity reconciliation shop=%s recovered_to_stock=%s "
        "recovered_accepted=%s invalid_lines=%s tainted_skus=%s "
        "excluded_uncertain_reject_units=%s verified_units=%s partial=%s "
        "history_error=%s samples=%s",
        int(shop_id),
        int(scan_status.get("history_r73_quantity_recovered_to_stock_rows") or 0),
        int(scan_status.get("history_r73_quantity_recovered_accepted_rows") or 0),
        invalid,
        int(scan_status.get("history_r73_tainted_skus") or 0),
        int(scan_status.get("history_r73_excluded_uncertain_reject_units") or 0),
        int(scan_status.get("history_r73_verified_lower_bound_units") or 0),
        partial,
        str(scan_status.get("history_error") or "none"),
        " | ".join(str(value) for value in samples[:5]) or "none",
    )
    return remaining
