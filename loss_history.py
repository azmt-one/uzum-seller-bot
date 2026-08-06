from __future__ import annotations

import logging
import os
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

from formatters import flatten_sku_rows

LOGGER = logging.getLogger(__name__)

HISTORY_PAGE_SIZE = 50
HISTORY_MAX_PAGES = max(
    1,
    min(200, int(os.getenv("LOSS_HISTORY_MAX_PAGES", "100") or "100")),
)

# These are the documented, mutually accounted FBO lifecycle buckets returned
# by SkuForTable. quantityCreated is intentionally not included: the historical
# accepted quantity from FBO invoices is the auditable opening side of the
# balance. quantityFbs belongs to the seller's warehouse and is not FBO stock.
ACCOUNTED_FBO_FIELDS = (
    "quantityActive",
    "quantityAdditional",
    "quantityOnPhotoStudio",
    "quantityArchived",
    "quantitySold",
    "quantityReturned",
    "quantityDefected",
    "quantityPending",
)


@dataclass(frozen=True)
class HistoricalLossResult:
    rows: list[dict[str, Any]]
    status: dict[str, Any]


def _integer(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
    except (InvalidOperation, TypeError, ValueError):
        return None
    if (
        not number.is_finite()
        or number < 0
        or number != number.to_integral_value()
    ):
        return None
    return int(number)


def _mapping(value: Any) -> Mapping[str, Any]:
    return value if isinstance(value, Mapping) else {}


def _first(source: Mapping[str, Any], *names: str) -> Any:
    lower = {str(key).casefold(): key for key in source}
    for name in names:
        key = name if name in source else lower.get(name.casefold())
        if key is not None:
            return source.get(key)
    return None


def _list(source: Mapping[str, Any], *names: str) -> list[Any]:
    value = _first(source, *names)
    return list(value) if isinstance(value, (list, tuple)) else []


def _status(source: Mapping[str, Any]) -> str:
    value = _first(source, "invoiceStatus", "returnStatus", "status", "state")
    if isinstance(value, Mapping):
        value = _first(value, "value", "code", "name", "text")
    return "_".join(str(value or "").strip().upper().replace("-", " ").split())


def _enum_code(source: Mapping[str, Any], *names: str) -> str:
    value = _first(source, *names)
    if isinstance(value, Mapping):
        value = _first(value, "value", "code", "name", "text")
    return "_".join(str(value or "").strip().upper().replace("-", " ").split())


def _top_rows(payload: Any) -> list[dict[str, Any]]:
    current = payload
    for _ in range(4):
        if isinstance(current, list):
            return [dict(row) for row in current if isinstance(row, Mapping)]
        if not isinstance(current, Mapping):
            return []
        nested = _first(
            current,
            "payload",
            "data",
            "content",
            "items",
            "invoices",
            "returns",
        )
        if nested is None or nested is current:
            return []
        current = nested
    return []


def _shop_id(source: Mapping[str, Any]) -> int | None:
    value = _first(source, "shopId", "shop_id")
    if isinstance(value, Mapping):
        value = _first(value, "id", "value")
    return _integer(value)


def _sku_id(source: Mapping[str, Any]) -> int | None:
    value = _first(source, "skuId", "sku_id", "id")
    if isinstance(value, Mapping):
        value = _first(value, "id", "value")
    return _integer(value)


def _identity(source: Mapping[str, Any], *names: str) -> str:
    value = _first(source, *names)
    if isinstance(value, Mapping):
        value = _first(value, "id", "value", "number")
    return str(value or "").strip()


def _current_sku_rows(products: Iterable[Any], language: str) -> dict[int, dict[str, Any]]:
    result: dict[int, dict[str, Any]] = {}
    for source in flatten_sku_rows(list(products), lang=language):
        if not isinstance(source, Mapping):
            continue
        row = dict(source)
        raw = _mapping(row.get("raw"))
        sku_id = _sku_id(raw) or _integer(row.get("sku_id"))
        if sku_id is None or sku_id in result:
            continue
        counters: dict[str, int] = {}
        complete = True
        for field in ACCOUNTED_FBO_FIELDS:
            value = _integer(_first(raw, field))
            if value is None:
                complete = False
                break
            counters[field] = value
        created = _integer(_first(raw, "quantityCreated"))
        if created is None:
            complete = False
        row["history_balance_complete"] = complete
        row["history_quantity_created"] = created
        row["history_quantity_accounted"] = (
            sum(counters.values()) if complete else None
        )
        result[sku_id] = row
    return result


def _invoice_products(invoice: Mapping[str, Any]) -> list[Any]:
    return _list(
        invoice,
        "productForInvoiceDto",
        "productForInvoiceDtoList",
        "products",
        "productList",
        "items",
    )


def _invoice_is_accepted(invoice: Mapping[str, Any]) -> bool:
    status = _status(invoice)
    if "CANCEL" in status or "REJECT" in status or "DECLIN" in status:
        return False
    return bool(
        "ACCEPT" in status
        or "COMPLET" in status
        or "FINISH" in status
        or _first(invoice, "dateAccepted", "acceptedDate")
    )


async def _hydrate_invoice_products(
    client: Any,
    shop_id: int,
    invoices: Iterable[Mapping[str, Any]],
) -> tuple[list[dict[str, Any]], int]:
    """Attach SKU composition from the documented per-invoice endpoint.

    ``GET /v1/invoice`` is only an invoice index.  Accepted SKU quantities
    live under ``/v1/shop/{shopId}/invoice/products`` and must be loaded before
    an all-time warehouse balance can be considered auditable.
    """

    hydrated: list[dict[str, Any]] = []
    detail_requests = 0
    seen: set[str] = set()
    for source in invoices:
        invoice = dict(source)
        invoice_shop = _shop_id(invoice)
        if invoice_shop is not None and invoice_shop != int(shop_id):
            hydrated.append(invoice)
            continue
        if not _invoice_is_accepted(invoice) or _invoice_products(invoice):
            hydrated.append(invoice)
            continue
        identity = _identity(invoice, "id", "invoiceId")
        if not identity or identity in seen:
            hydrated.append(invoice)
            continue
        seen.add(identity)
        invoice_id = _integer(identity)
        if invoice_id is None:
            hydrated.append(invoice)
            continue
        payload = await client.get_fbo_invoice_products(shop_id, invoice_id)
        detail_requests += 1
        invoice["productForInvoiceDto"] = _top_rows(payload)
        hydrated.append(invoice)
    return hydrated, detail_requests


def _invoice_units(
    invoices: Iterable[Mapping[str, Any]],
    shop_id: int,
) -> tuple[dict[int, int], dict[str, int]]:
    accepted: dict[int, int] = {}
    diagnostics = {
        "history_invoices": 0,
        "history_invoice_units": 0,
        "history_unallocated_invoice_units": 0,
    }
    seen: set[str] = set()
    for invoice in invoices:
        invoice_shop = _shop_id(invoice)
        if invoice_shop is not None and invoice_shop != int(shop_id):
            continue
        identity = _identity(invoice, "id", "invoiceId", "invoiceNumber")
        if identity and identity in seen:
            continue
        if identity:
            seen.add(identity)
        if not _invoice_is_accepted(invoice):
            continue
        diagnostics["history_invoices"] += 1
        parsed_invoice_units = 0
        for product_value in _invoice_products(invoice):
            product = _mapping(product_value)
            product_expected = _integer(_first(product, "quantityAccepted"))
            parsed_product_units = 0
            sku_values = _list(
                product,
                "skuForInvoiceDtoList",
                "skuList",
                "skus",
                "items",
            )
            for sku_value in sku_values:
                sku = _mapping(sku_value)
                sku_id = _sku_id(sku)
                quantity = _integer(_first(sku, "quantityAccepted"))
                if sku_id is None or quantity is None:
                    diagnostics["history_unallocated_invoice_units"] += max(
                        1,
                        quantity or 0,
                    )
                    continue
                accepted[sku_id] = accepted.get(sku_id, 0) + quantity
                parsed_product_units += quantity
            parsed_invoice_units += parsed_product_units
            if product_expected is not None and parsed_product_units != product_expected:
                diagnostics["history_unallocated_invoice_units"] += abs(
                    product_expected - parsed_product_units
                )
        invoice_expected = _integer(_first(invoice, "totalAccepted"))
        if invoice_expected is not None and parsed_invoice_units != invoice_expected:
            diagnostics["history_unallocated_invoice_units"] += abs(
                invoice_expected - parsed_invoice_units
            )
        diagnostics["history_invoice_units"] += parsed_invoice_units
    return accepted, diagnostics


def _return_units(
    returns: Iterable[Mapping[str, Any]],
    shop_id: int,
    relevant_sku_ids: set[int],
) -> tuple[dict[int, int], dict[str, int]]:
    removed: dict[int, int] = {}
    diagnostics = {
        "history_returns": 0,
        "history_return_units": 0,
        "history_unallocated_return_units": 0,
    }
    seen: set[str] = set()
    for source in returns:
        return_shop = _shop_id(source)
        if return_shop is not None and return_shop != int(shop_id):
            continue
        items = _list(source, "returnItems", "items", "products", "productList")
        if not any(
            (_sku_id(_mapping(item)) in relevant_sku_ids)
            for item in items
        ):
            continue
        return_type = _enum_code(source, "type", "returnType")
        if return_type == "FBS":
            continue
        if return_type not in {"RETURN", "DEFECTED"}:
            diagnostics["history_unallocated_return_units"] += max(
                1,
                _integer(_first(source, "totalPackedAmount", "totalAmount")) or 0,
            )
            continue
        identity = _identity(source, "id", "returnId", "externalNumber")
        if identity and identity in seen:
            continue
        if identity:
            seen.add(identity)
        status = _status(source)
        if "CANCEL" in status or "REJECT" in status or "DECLIN" in status:
            continue
        parsed_total = 0
        saw_packed_counter = False
        for item_value in items:
            item = _mapping(item_value)
            sku_id = _sku_id(item)
            packed_raw = _first(item, "packedAmount", "quantityPacked", "issuedAmount")
            packed = _integer(packed_raw)
            if packed_raw is not None:
                saw_packed_counter = True
            if sku_id is None or packed is None:
                diagnostics["history_unallocated_return_units"] += max(
                    1,
                    packed or _integer(_first(item, "amount")) or 0,
                )
                continue
            removed[sku_id] = removed.get(sku_id, 0) + packed
            parsed_total += packed
        expected = _integer(_first(source, "totalPackedAmount"))
        if expected is not None and parsed_total != expected:
            diagnostics["history_unallocated_return_units"] += abs(
                expected - parsed_total
            )
        elif items and not saw_packed_counter:
            diagnostics["history_unallocated_return_units"] += max(
                1,
                _integer(_first(source, "totalAmount")) or 0,
            )
        diagnostics["history_returns"] += 1
        diagnostics["history_return_units"] += parsed_total
    return removed, diagnostics


def reconcile_historical_fbo(
    products: Iterable[Any],
    invoices: Iterable[Mapping[str, Any]],
    returns: Iterable[Mapping[str, Any]],
    *,
    shop_id: int,
    language: str = "ru",
) -> HistoricalLossResult:
    current = _current_sku_rows(products, language)
    accepted, invoice_status = _invoice_units(invoices, shop_id)
    removed, return_status = _return_units(returns, shop_id, set(current))
    status: dict[str, Any] = {
        "history_attempted": True,
        "history_available": True,
        "history_error": "",
        "history_current_skus": len(current),
        "history_complete_skus": 0,
        "history_inconsistent_skus": 0,
        "history_missing_invoice_skus": 0,
        "history_candidate_rows": 0,
        "history_candidate_units": 0,
        **invoice_status,
        **return_status,
    }
    if (
        invoice_status["history_unallocated_invoice_units"] > 0
        or return_status["history_unallocated_return_units"] > 0
    ):
        status["history_available"] = False
        status["history_error"] = "unallocated_history_units"
        return HistoricalLossResult([], status)

    rows: list[dict[str, Any]] = []
    inconsistent_samples: list[tuple[int, str, int, int, int, int]] = []
    missing_invoice_samples: list[tuple[int, str, int, int]] = []
    for sku_id, source in current.items():
        if not source.get("history_balance_complete"):
            continue
        created = int(source.get("history_quantity_created") or 0)
        accounted = int(source.get("history_quantity_accounted") or 0)
        received = accepted.get(sku_id)
        if received is None:
            if created > 0 or accounted > 0:
                status["history_missing_invoice_skus"] += 1
                if len(missing_invoice_samples) < 20:
                    missing_invoice_samples.append(
                        (
                            sku_id,
                            str(source.get("barcode") or "none"),
                            created,
                            accounted,
                        )
                    )
            continue
        returned_to_seller = removed.get(sku_id, 0)
        net_received = received - returned_to_seller
        # A completed seller return legitimately makes net_received smaller
        # than the cumulative quantityCreated counter.  What proves that the
        # invoice history is incomplete is received < created, before seller
        # returns are deducted.  The remaining guards prevent negative or
        # over-accounted balances from becoming false claim rows.
        if net_received < 0 or received < created or accounted > net_received:
            status["history_inconsistent_skus"] += 1
            if len(inconsistent_samples) < 20:
                inconsistent_samples.append(
                    (
                        sku_id,
                        str(source.get("barcode") or "none"),
                        received,
                        returned_to_seller,
                        created,
                        accounted,
                    )
                )
            continue
        status["history_complete_skus"] += 1
        missing = net_received - accounted
        if missing <= 0:
            continue
        row = dict(source)
        row.update(
            {
                "missing": missing,
                "missing_source": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
                "loss_all_time": True,
                "loss_only": True,
                "quantity_received": received,
                "quantity_returned_to_seller": returned_to_seller,
                "quantity_accounted": accounted,
                "source_filters": ["FBO_HISTORY"],
            }
        )
        rows.append(row)

    rows.sort(key=lambda row: (-int(row.get("missing") or 0), str(row.get("product_title") or "")))
    status["history_candidate_rows"] = len(rows)
    status["history_candidate_units"] = sum(int(row.get("missing") or 0) for row in rows)
    for sample in inconsistent_samples:
        LOGGER.info(
            "Historical FBO inconsistent SKU shop=%s sku=%s barcode=%s "
            "received=%s seller_returns=%s created=%s accounted=%s",
            shop_id,
            *sample,
        )
    for sample in missing_invoice_samples:
        LOGGER.info(
            "Historical FBO invoice history missing shop=%s sku=%s "
            "barcode=%s created=%s accounted=%s",
            shop_id,
            *sample,
        )
    return HistoricalLossResult(rows, status)


async def _load_pages(
    request: Any,
    *,
    max_pages: int,
) -> tuple[list[dict[str, Any]], bool]:
    result: list[dict[str, Any]] = []
    truncated = False
    for page in range(max_pages):
        payload = await request(page=page, size=HISTORY_PAGE_SIZE)
        rows = _top_rows(payload)
        if not rows:
            break
        result.extend(rows)
        if len(rows) < HISTORY_PAGE_SIZE:
            break
        if page + 1 == max_pages:
            truncated = True
    return result, truncated


async def load_historical_fbo_losses(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    *,
    max_pages: int = HISTORY_MAX_PAGES,
) -> HistoricalLossResult:
    """Load auditable FBO movements and reconcile them with current SKU states."""

    try:
        invoices, invoice_truncated = await _load_pages(
            lambda *, page, size: client.get_seller_invoices(
                shop_id,
                page=page,
                size=size,
            ),
            max_pages=max_pages,
        )
        returns, return_truncated = await _load_pages(
            lambda *, page, size: client.get_seller_returns(
                shop_id,
                page=page,
                size=size,
            ),
            max_pages=max_pages,
        )
        invoice_detail_requests = 0
        if not invoice_truncated and not return_truncated:
            invoices, invoice_detail_requests = await _hydrate_invoice_products(
                client,
                shop_id,
                invoices,
            )
    except Exception as error:  # noqa: BLE001 - API fallback must fail closed
        LOGGER.warning(
            "Historical FBO reconciliation unavailable shop=%s error_type=%s",
            shop_id,
            type(error).__name__,
        )
        return HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_error": type(error).__name__,
                "history_truncated": False,
            },
        )
    if invoice_truncated or return_truncated:
        return HistoricalLossResult(
            [],
            {
                "history_attempted": True,
                "history_available": False,
                "history_error": "history_page_limit",
                "history_truncated": True,
            },
        )
    result = reconcile_historical_fbo(
        products,
        invoices,
        returns,
        shop_id=shop_id,
        language=getattr(client, "language", "ru"),
    )
    status = dict(result.status)
    status["history_truncated"] = False
    status["history_invoice_detail_requests"] = invoice_detail_requests
    for row in result.rows[:20]:
        LOGGER.info(
            "Historical FBO loss candidate shop=%s sku=%s barcode=%s "
            "received=%s seller_returns=%s accounted=%s missing=%s",
            shop_id,
            str(row.get("sku_id") or "none"),
            str(row.get("barcode") or "none"),
            int(row.get("quantity_received") or 0),
            int(row.get("quantity_returned_to_seller") or 0),
            int(row.get("quantity_accounted") or 0),
            int(row.get("missing") or 0),
        )
    if len(result.rows) > 20:
        LOGGER.info(
            "Historical FBO loss candidate log truncated shop=%s hidden=%s",
            shop_id,
            len(result.rows) - 20,
        )
    LOGGER.info(
        "Historical FBO reconciliation completed shop=%s invoices=%s "
        "invoice_details=%s invoice_units=%s returns=%s return_units=%s current_skus=%s "
        "complete_skus=%s candidates=%s candidate_units=%s inconsistent=%s "
        "missing_invoice_skus=%s available=%s error=%s",
        shop_id,
        int(status.get("history_invoices") or 0),
        int(status.get("history_invoice_detail_requests") or 0),
        int(status.get("history_invoice_units") or 0),
        int(status.get("history_returns") or 0),
        int(status.get("history_return_units") or 0),
        int(status.get("history_current_skus") or 0),
        int(status.get("history_complete_skus") or 0),
        int(status.get("history_candidate_rows") or 0),
        int(status.get("history_candidate_units") or 0),
        int(status.get("history_inconsistent_skus") or 0),
        int(status.get("history_missing_invoice_skus") or 0),
        bool(status.get("history_available")),
        str(status.get("history_error") or "none"),
    )
    return HistoricalLossResult(result.rows, status)


async def merge_historical_fbo_fallback(
    client: Any,
    shop_id: int,
    products: Iterable[Any],
    scan_status: dict[str, Any],
    merged: dict[str, dict[str, Any]],
    row_key: Callable[[dict[str, Any]], str],
) -> HistoricalLossResult:
    """Load historical candidates and merge them into a loss report in place."""

    result = await load_historical_fbo_losses(client, shop_id, products)
    scan_status.update(result.status)
    if result.rows:
        scan_status["missing_data_available"] = True
        scan_status["missing_source"] = "historical_fbo_reconciliation"
        for row in result.rows:
            merged[row_key(row)] = row
    return result
