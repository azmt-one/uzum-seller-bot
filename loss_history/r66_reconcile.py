from __future__ import annotations

from collections.abc import Iterable, Mapping
from typing import Any


def install_reconciler(legacy: Any, identity: Mapping[str, Any]) -> Any:
    """Wrap R65 so unmatched inbound invoices do not hide safe positives."""
    original = legacy.reconcile_historical_fbo
    catalog = identity["catalog"]
    resolve = identity["resolve"]
    invoice_items = identity["invoice_items"]

    def mapped_baseline(
        products: list[Mapping[str, Any]],
        invoices: list[Mapping[str, Any]],
        language: str,
    ) -> list[dict[str, Any]]:
        _rows, index, _conflicts = catalog(products, language=language)
        mapped: list[dict[str, Any]] = []
        for record in invoices:
            for item in invoice_items(record):
                key, _ambiguous = resolve(item, index)
                if key is not None:
                    mapped.append({"skuForInvoiceDtoList": [dict(item)]})
        return mapped

    def reconcile(
        products: Iterable[Any],
        invoices: Iterable[Mapping[str, Any]],
        returns: Iterable[Mapping[str, Any]],
        *,
        shop_id: int,
        language: str = "ru",
        fbs_orders: Iterable[Mapping[str, Any]] = (),
        finance_orders: Iterable[Mapping[str, Any]] = (),
        movement_complete: bool = True,
        catalog_complete: bool = True,
        status_seed: Mapping[str, Any] | None = None,
        now: float | None = None,
    ) -> Any:
        product_rows = [x for x in products if isinstance(x, Mapping)]
        invoice_rows = [dict(x) for x in invoices if isinstance(x, Mapping)]
        return_rows = [dict(x) for x in returns if isinstance(x, Mapping)]
        fbs_rows = [dict(x) for x in fbs_orders if isinstance(x, Mapping)]
        finance_rows = [dict(x) for x in finance_orders if isinstance(x, Mapping)]

        def run(invoice_source: list[Mapping[str, Any]]) -> Any:
            return original(
                product_rows,
                invoice_source,
                return_rows,
                shop_id=shop_id,
                language=language,
                fbs_orders=fbs_rows,
                finance_orders=finance_rows,
                movement_complete=movement_complete,
                catalog_complete=catalog_complete,
                status_seed=status_seed,
                now=now,
            )

        initial = run(invoice_rows)
        status = initial.status
        # R65 reports invalid/outbound blockers before invoice mapping. Recover
        # only the inbound-only case and only when R65 already measured a
        # positive diagnostic gap from unambiguously accepted units.
        if str(status.get("history_error") or "") != "invoice_sku_mapping_incomplete":
            return initial
        if int(status.get("history_diagnostic_units") or 0) <= 0:
            return initial
        if int(status.get("history_invalid_movements") or 0) > 0:
            return initial
        if int(status.get("history_unmatched_outbound_rows") or 0) > 0:
            return initial
        if not movement_complete or not catalog_complete:
            return initial

        mapped = mapped_baseline(product_rows, invoice_rows, language)
        if not mapped:
            return initial
        recovered = run(mapped)
        if not recovered.status.get("history_authoritative") or not recovered.rows:
            return initial

        # Preserve evidence about the dropped inbound lines, but make the safe
        # positive lower bounds available. An incomplete inbound mapping can
        # never certify a zero because the hidden accepted baseline may be
        # larger than the mapped baseline.
        for field in (
            "history_missing_invoice_skus",
            "history_orphan_invoice_skus",
            "history_invoice_unmatched_samples",
            "history_invoice_orphan_samples",
            "history_ambiguous_movements",
        ):
            recovered.status[field] = status.get(field)
        recovered.status.update(
            history_error="",
            history_warning="invoice_sku_mapping_incomplete",
            history_invoice_mapping_warning=True,
            history_positive_lower_bound=True,
            history_zero_authoritative=False,
            history_scope_complete=False,
            history_formula_version=8,
            history_mapping_strategy="r66_conservative_invoice_lower_bound",
        )
        for row in recovered.rows:
            row["quantity_is_lower_bound"] = True
            row["invoice_mapping_warning"] = True
            row["evidence_level"] = "historical_fbo_reconciliation_lower_bound"

        legacy.LOGGER.warning(
            "R66 recovered conservative FBO loss lower bounds shop=%s rows=%s "
            "units=%s unmatched_invoice_skus=%s",
            shop_id,
            len(recovered.rows),
            sum(int(row.get("missing") or 0) for row in recovered.rows),
            int(status.get("history_missing_invoice_skus") or 0),
        )
        return recovered

    legacy.reconcile_historical_fbo = reconcile
    legacy.HISTORICAL_FBO_REPORT_ENABLED = True
    return reconcile
