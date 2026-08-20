from __future__ import annotations

"""R93 cross-cutting data-truth boundaries.

This release does not alter the R89 loss formula. It fixes confirmed integrity
boundaries around it and around ordinary seller reports:

* shop identity is no longer guessed from seller/organisation/arbitrary nested
  ids;
* management and stock report grouping uses stable product/SKU identity instead
  of title alone; rows without a stable identity are never merged by title;
* cost records use only stable SKU/barcode/article aliases; localized SKU titles
  are presentation data and can never select a purchase price;
* cost records without a stable SKU alias are isolated and excluded from cost
  attribution instead of being merged by localized titles;
* R92 verified lower bounds are explicitly labelled as minimums in normal
  client-facing source notes;
* historical commission uses the same fraction-vs-percent convention as the
  loss ledger before the client report applies the commission exactly once.

The module is installed from the existing loss-history release chain because
that chain is already the project's late startup compatibility boundary. The
actual identity parser lives in ``app.shop_identity`` and is domain-neutral.
"""

import hashlib
import json
import logging
import sys
from collections.abc import Iterable, Mapping
from typing import Any

import db as _db
import formatters as _formatters
import loss_monitoring as _loss_monitoring
import seller_pdf_report as _seller_pdf_report
import seller_reports as _seller_reports
import uzum_cabinet as _uzum_cabinet
import uzum_finance as _uzum_finance
from app.shop_identity import (
    extract_shop_id as _strict_extract_shop_id,
    resolve_shop_identity,
    shop_identity_diagnostic,
)

POLICY_VERSION = 93
LOWER_BOUND_SOURCE = "historical_fbo_verified_lower_bound"
HISTORICAL_SOURCE = "historical_fbo_reconciliation"
LOGGER = logging.getLogger("data_truth.r93")

_INSTALLED = False
_ORIGINAL_SAVE_CONNECTION = _db.Database.save_connection
_ORIGINAL_GROUP_PRODUCTS = _seller_pdf_report._group_products
_ORIGINAL_GROUP_STOCK = _seller_pdf_report._group_stock
_ORIGINAL_PREPARE_STOCK_PRODUCTS = _seller_reports.prepare_stock_product_rows
_ORIGINAL_STOCK_SOURCE_NOTE = _loss_monitoring.stock_balance_source_note
_ORIGINAL_REPORT_GROSS_PRICE_VIEW = getattr(_seller_reports, "_gross_price_view", None)
_ORIGINAL_FINANCE_STOCK_RECORD = _uzum_finance.stock_record


def strict_extract_shop_id(shop: Any) -> int | None:
    """Compatibility function with strict shop semantics."""

    return _strict_extract_shop_id(shop, allow_root_id=True)


def _shop_title(shop: Any) -> str:
    if not isinstance(shop, Mapping):
        return "—"
    for key in ("title", "name", "shopTitle"):
        value = shop.get(key)
        if value not in (None, ""):
            return str(value)
    for container in ("shop", "sellerShop", "seller_shop"):
        nested = shop.get(container)
        if isinstance(nested, Mapping):
            title = _shop_title(nested)
            if title != "—":
                return title
    # Organisation/legal names are presentation fallbacks only; they are never
    # used to derive routing identity.
    for key in ("organizationName", "legalName"):
        value = shop.get(key)
        if value not in (None, ""):
            return str(value)
    return "—"


def format_shop_line(shop: Any) -> str:
    shop_id = strict_extract_shop_id(shop)
    title = _shop_title(shop)
    display_id: Any = shop_id if shop_id is not None else "—"
    return f"• ID: `{_formatters.safe(display_id)}` — {_formatters.safe(title)}"


def save_connection(
    self: Any,
    telegram_id: int,
    encrypted_token: str,
    shops: list[dict[str, Any]],
) -> int | None:
    """Persist a connection only when at least one trustworthy shop id exists."""

    source_rows = [shop for shop in list(shops or []) if isinstance(shop, dict)]
    unique_rows: list[dict[str, Any]] = []
    seen: set[int] = set()
    rejected = 0
    conflicting = 0
    for shop in source_rows:
        identity = resolve_shop_identity(shop, allow_root_id=True)
        if identity.conflict:
            conflicting += 1
        if identity.shop_id is None:
            rejected += 1
            continue
        if identity.shop_id in seen:
            continue
        seen.add(identity.shop_id)
        unique_rows.append(shop)

    if not unique_rows:
        sample = (
            shop_identity_diagnostic(source_rows[0], allow_root_id=True)
            if source_rows
            else {"source": "empty_shop_list", "keys": []}
        )
        LOGGER.error(
            "DATA_QUALITY_SHOP_ID_REJECTED telegram_id=%s rows=%s rejected=%s "
            "conflicting=%s reason=%s keys=%s",
            int(telegram_id),
            len(source_rows),
            rejected,
            conflicting,
            str(sample.get("source") or "unknown"),
            ",".join(str(value) for value in sample.get("keys") or [])[:500] or "none",
        )
        # Do not overwrite a previously valid connection with an API response
        # whose routing identity cannot be proven.
        raise ValueError("uzum_shop_identity_unavailable")

    if rejected or conflicting or len(unique_rows) != len(source_rows):
        LOGGER.warning(
            "DATA_QUALITY_SHOP_ID_NORMALIZED telegram_id=%s rows=%s accepted=%s "
            "rejected=%s conflicting=%s duplicates=%s",
            int(telegram_id),
            len(source_rows),
            len(unique_rows),
            rejected,
            conflicting,
            max(0, len(source_rows) - rejected - len(unique_rows)),
        )
    return _ORIGINAL_SAVE_CONNECTION(
        self,
        int(telegram_id),
        encrypted_token,
        unique_rows,
    )


def cabinet_shop_scope(path: str, payload: Any | None) -> int | None:
    """Audit one cabinet request without interpreting sellerId as shopId."""

    import re

    match = re.search(r"/shop/(\d+)(?:/|$)", str(path or ""))
    if match:
        value = int(match.group(1))
        return value if value > 0 else None
    if isinstance(payload, Mapping):
        for key in ("shopId", "shop_id"):
            value = strict_extract_scalar_id(payload.get(key))
            if value is not None:
                return value
        shop_ids = payload.get("shopIds")
        if isinstance(shop_ids, (list, tuple)):
            for value in shop_ids:
                parsed = strict_extract_scalar_id(value)
                if parsed is not None:
                    return parsed
    return None


def strict_extract_scalar_id(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        number = int(str(value).strip())
    except (TypeError, ValueError, OverflowError):
        return None
    return number if number > 0 else None


def stable_report_identity(item: Mapping[str, Any], index: int = 0) -> tuple[str, str]:
    """Return an entity key proved by a stable identifier, never by title alone.

    Titles are mutable, localized and non-unique. If no durable identifier is
    available, the row stays isolated instead of being silently merged with a
    same-named product.
    """

    candidates = (
        ("product_id", item.get("product_id") or item.get("productId")),
        ("sku_id", item.get("sku_id") or item.get("skuId")),
        ("barcode", item.get("barcode") or item.get("barCode")),
        (
            "seller_item_code",
            item.get("seller_item_code") or item.get("sellerItemCode") or item.get("article"),
        ),
        ("sku_key", item.get("sku_key")),
    )
    for source, raw in candidates:
        value = str(raw or "").strip()
        if value and value not in {"-", "—"}:
            return f"{source}:{value}", source
    return f"row:{int(index)}", "row_fallback_unmerged"


def _stable_buckets(items: Iterable[dict[str, Any]]) -> list[tuple[str, str, list[dict[str, Any]]]]:
    buckets: dict[str, tuple[str, list[dict[str, Any]]]] = {}
    for index, raw in enumerate(items):
        if not isinstance(raw, dict):
            continue
        key, source = stable_report_identity(raw, index)
        if key not in buckets:
            buckets[key] = (source, [])
        buckets[key][1].append(raw)
    return [(key, source, rows) for key, (source, rows) in buckets.items()]


def _canonical_title(rows: list[dict[str, Any]]) -> str:
    for row in rows:
        value = " ".join(str(row.get("title") or row.get("product_title") or "").split())
        if value and value not in {"-", "—"}:
            return value
    return "—"


def _identity_fields(rows: list[dict[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for field, aliases in (
        ("product_id", ("product_id", "productId")),
        ("sku_id", ("sku_id", "skuId")),
        ("barcode", ("barcode", "barCode")),
        ("seller_item_code", ("seller_item_code", "sellerItemCode", "article")),
    ):
        for row in rows:
            value = next((row.get(alias) for alias in aliases if row.get(alias) not in (None, "", "-", "—")), None)
            if value is not None:
                result[field] = value
                break
    return result


def group_products(products: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Aggregate sales/profit only inside a stable product/SKU identity bucket."""

    result: list[dict[str, Any]] = []
    for key, source, rows in _stable_buckets(list(products)):
        canonical = _canonical_title(rows)
        prepared = [{**row, "title": canonical} for row in rows]
        grouped = _ORIGINAL_GROUP_PRODUCTS(prepared)
        identities = _identity_fields(rows)
        for row in grouped:
            row.update(identities)
            row["group_identity"] = key
            row["group_identity_source"] = source
            result.append(row)
    result.sort(key=lambda item: float(item.get("revenue") or 0.0), reverse=True)
    return result


def group_stock(stock: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Aggregate stock only inside a stable product/SKU identity bucket."""

    visible = [row for row in stock if isinstance(row, dict) and not row.get("loss_only")]
    result: list[dict[str, Any]] = []
    for key, source, rows in _stable_buckets(visible):
        canonical = _canonical_title(rows)
        prepared = [{**row, "title": canonical} for row in rows]
        grouped = _ORIGINAL_GROUP_STOCK(prepared)
        identities = _identity_fields(rows)
        for row in grouped:
            row.update(identities)
            row["group_identity"] = key
            row["group_identity_source"] = source
            result.append(row)
    result.sort(
        key=lambda item: (
            float(item.get("total") or 0.0),
            str(item.get("title") or ""),
        )
    )
    return result


def prepare_stock_product_rows(stock_rows: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Group seller-facing stock only after proving a stable entity boundary."""

    source_rows = [row for row in stock_rows if isinstance(row, dict)]
    result: list[dict[str, Any]] = []
    for key, source, rows in _stable_buckets(source_rows):
        prepared = _ORIGINAL_PREPARE_STOCK_PRODUCTS(rows)
        identities = _identity_fields(rows)
        for item in prepared:
            item.update(identities)
            item["group_identity"] = key
            item["group_identity_source"] = source
            result.append(item)
    result.sort(
        key=lambda item: (
            0 if float(item.get("unavailable_total") or 0.0) > 0 else 1,
            -float(item.get("unavailable_total") or 0.0),
            -float(item.get("sellable_total") or 0.0),
            str(item.get("title") or "").casefold(),
        )
    )
    return result


def _stable_cost_aliases(row: Mapping[str, Any]) -> list[str]:
    """Return only identifiers that are safe to use for cost attribution."""

    raw = row.get("raw") if isinstance(row.get("raw"), Mapping) else {}
    candidates = (
        row.get("sku_id") or raw.get("skuId") or raw.get("id"),
        row.get("seller_item_code") or raw.get("sellerItemCode") or raw.get("article"),
        row.get("barcode") or raw.get("barcode"),
    )
    aliases: list[str] = []
    for value in candidates:
        key = _uzum_finance.normalize_key(value)
        if key and key not in {"-", "—"} and key not in aliases:
            aliases.append(key)
    return aliases


def finance_stock_record(row: dict[str, Any]) -> dict[str, Any]:
    """Keep purchase-price attribution on stable identifiers only.

    The legacy record included ``sku_title`` in matching aliases and used a
    title hash when no alias existed. Both paths are unsafe because titles are
    localized, mutable and non-unique. R93 keeps the title only in the original
    product payload; the persisted finance matching record never exposes it as
    an alias. Unknown identity means unknown cost coverage, not guessed cost.
    """

    record = _ORIGINAL_FINANCE_STOCK_RECORD(row)
    stable_aliases = _stable_cost_aliases(row)
    # main.get_unit_cost_map historically adds the persisted sku_title as a
    # matching alias. Blank it here so a mutable title can never select a cost.
    record["sku_title"] = ""
    record["aliases"] = list(stable_aliases)
    if stable_aliases:
        record["sku_key"] = stable_aliases[0]
        record["identity_complete"] = True
        record["identity_reason"] = "stable_sku_alias"
        return record

    raw = row.get("raw") if isinstance(row.get("raw"), dict) else {}
    fingerprint_source = {
        "product_id": row.get("product_id"),
        "sku_id": row.get("sku_id"),
        "barcode": row.get("barcode"),
        "seller_item_code": row.get("seller_item_code"),
        "sku_full_title": row.get("sku_full_title"),
        "sku_title": row.get("sku_title"),
        "product_title": row.get("product_title"),
        "raw": raw,
    }
    fingerprint = hashlib.sha256(
        json.dumps(
            fingerprint_source,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
            default=str,
        ).encode("utf-8")
    ).hexdigest()[:24]
    record["sku_key"] = f"unresolved:{fingerprint}"
    record["purchase_price"] = None
    record["identity_complete"] = False
    record["identity_reason"] = "stable_sku_alias_missing"
    return record


def report_gross_price_view(source: dict[str, Any]) -> dict[str, Any]:
    """Normalize gross price and commission to the legacy report's percent unit.

    The historical loss ledger deliberately accepts both API conventions:
    ``0.10`` means ten percent, while ``10`` also means ten percent. The older
    report layer accepts percentages only. Converting the fractional form here
    keeps the report mathematically identical to the ledger and prevents a
    10% commission from becoming 0.1% after the double-deduction fix.
    """

    if callable(_ORIGINAL_REPORT_GROSS_PRICE_VIEW):
        row = _ORIGINAL_REPORT_GROSS_PRICE_VIEW(source)
    else:  # pragma: no cover - compatibility with an older facade
        row = dict(source)
    source_name = str(row.get("missing_source") or row.get("data_source") or "")
    if source_name in {HISTORICAL_SOURCE, LOWER_BOUND_SOURCE}:
        raw_commission = _seller_reports._legacy._num(row.get("commission"))
        if raw_commission is not None and 0 < raw_commission <= 1:
            row["commission"] = raw_commission * 100.0
    return row


def stock_balance_source_note(lang: str, missing_source: Any) -> str:
    if str(missing_source or "") == LOWER_BOUND_SOURCE:
        uz = str(lang or "").strip().lower().startswith("uz")
        return (
            "\n⚠️ Bu mavjud ma’lumotlar bo‘yicha matematik tekshirilgan minimal "
            "yo‘qotishdir. Bu aniq yakuniy miqdor ham, Uzum qarori ham emas. "
            "Ayrim eski FBO qabul satrlari SKU bilan bog‘lanmagan, shuning uchun "
            "haqiqiy miqdor bundan yuqori bo‘lishi mumkin. Nol tasdiqlanmagan."
            if uz
            else "\n⚠️ Это математически проверенный минимум потерь по доступным "
            "данным. Это не точное итоговое количество и не решение Uzum. Часть "
            "старых строк FBO-приёмки не сопоставлена с SKU, поэтому фактическое "
            "количество может быть выше. Нулевой результат не подтверждается."
        )
    return _ORIGINAL_STOCK_SOURCE_NOTE(lang, missing_source)


def _patch_module_binding(module_name: str, name: str, value: Any) -> None:
    module = sys.modules.get(module_name)
    if module is not None and hasattr(module, name):
        setattr(module, name, value)


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return

    _db.extract_shop_id = strict_extract_shop_id
    _db.Database.save_connection = save_connection
    _formatters.format_shop_line = format_shop_line
    _uzum_cabinet.UzumCabinetClient._shop_scope = staticmethod(cabinet_shop_scope)
    _seller_pdf_report._group_products = group_products
    _seller_pdf_report._group_stock = group_stock
    _seller_reports.prepare_stock_product_rows = prepare_stock_product_rows
    _seller_reports._legacy.prepare_stock_product_rows = prepare_stock_product_rows
    _seller_reports._gross_price_view = report_gross_price_view
    _uzum_finance.stock_record = finance_stock_record
    _loss_monitoring.stock_balance_source_note = stock_balance_source_note

    # main.py imports these helpers before loss_history. Update already-bound
    # compatibility names without touching unrelated globals.
    for module_name in ("__main__", "main"):
        _patch_module_binding(module_name, "extract_shop_id", strict_extract_shop_id)
        _patch_module_binding(module_name, "format_shop_line", format_shop_line)
        _patch_module_binding(module_name, "prepare_stock_product_rows", prepare_stock_product_rows)

    _INSTALLED = True
    LOGGER.info(
        "DATA_TRUTH_R93_LOADED: strict_shop_id=True seller_org_id_as_shop=False "
        "stable_report_grouping=True stock_title_fallback_merge=False "
        "cost_title_matching=False unidentified_cost_attribution=False "
        "fractional_commission_normalized=True lower_bound_label=True"
    )


__all__ = [
    "LOWER_BOUND_SOURCE",
    "POLICY_VERSION",
    "cabinet_shop_scope",
    "finance_stock_record",
    "format_shop_line",
    "group_products",
    "group_stock",
    "install",
    "prepare_stock_product_rows",
    "report_gross_price_view",
    "save_connection",
    "stable_report_identity",
    "stock_balance_source_note",
    "strict_extract_shop_id",
]
