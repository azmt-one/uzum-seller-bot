from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass
from typing import Any

from app.stock_availability import annotate_stock_availability
from formatters import flatten_sku_rows

MISSING_QUANTITY_FIELDS = (
    "quantityMissing",
    "missingQuantity",
    "shortageQuantity",
    "quantityLost",
    "lostQuantity",
)

DEFECTED_QUANTITY_FIELDS = (
    "quantityDefected",
    "defectedQuantity",
    "defectiveQuantity",
    "damagedQuantity",
)


@dataclass(frozen=True)
class LossQuantityObservation:
    missing: float | None
    defected: float | None
    missing_available: bool
    defected_available: bool


def _numeric_field(
    source: Mapping[str, Any],
    names: tuple[str, ...],
) -> tuple[float | None, bool]:
    lower_keys = {str(key).casefold(): key for key in source}
    for name in names:
        actual = name if name in source else lower_keys.get(name.casefold())
        if actual is None:
            continue
        value = source.get(actual)
        if value is None or isinstance(value, bool):
            return None, True
        try:
            return float(str(value).strip().replace(" ", "").replace(",", ".")), True
        except (TypeError, ValueError):
            return None, True
    return None, False


def observe_loss_quantities(source: Any) -> LossQuantityObservation:
    if not isinstance(source, Mapping):
        return LossQuantityObservation(None, None, False, False)
    missing, missing_available = _numeric_field(source, MISSING_QUANTITY_FIELDS)
    defected, defected_available = _numeric_field(
        source,
        DEFECTED_QUANTITY_FIELDS,
    )
    return LossQuantityObservation(
        missing=missing,
        defected=defected,
        missing_available=missing_available,
        defected_available=defected_available,
    )


def missing_quantity_is_reportable(
    observation: LossQuantityObservation,
) -> bool:
    """Return whether the deprecated loss counter contains actionable data.

    Uzum marks quantityMissing as deprecated. A positive value can still
    identify a lost SKU, but zero no longer proves that the shop has no losses.
    """

    return observation.missing is not None and observation.missing > 0


def preserve_unavailable_quantities(
    previous: Mapping[str, Mapping[str, Any]],
    current: Mapping[str, Mapping[str, Any]],
    *,
    missing_available: bool,
    defected_available: bool,
) -> dict[str, dict[str, Any]]:
    """Keep the last known counters when Uzum omits a deprecated field."""

    result: dict[str, dict[str, Any]] = {}
    for key, source in current.items():
        item = dict(source)
        old = previous.get(key) or {}
        if not missing_available:
            item["missing_qty"] = max(0, int(old.get("missing_qty") or 0))
        if not defected_available:
            item["defected_qty"] = max(0, int(old.get("defected_qty") or 0))
        result[str(key)] = item
    return result

def new_loss_scan_status() -> dict[str, Any]:
    """Create status counters for a combined OpenAPI/cabinet scan."""

    return {
        "products_scanned": 0,
        "sku_rows_scanned": 0,
        "cabinet_products_scanned": 0,
        "cabinet_sku_rows_scanned": 0,
        "missing_field_present": False,
        "missing_data_available": False,
        "missing_source": "unavailable",
        "defected_data_available": False,
        "cabinet_fallback_attempted": False,
        "cabinet_fallback_error": "",
        "truncated_filters": [],
    }


def merge_loss_products(
    products: list[Any],
    product_filter: str,
    *,
    source: str,
    language: str,
    merged: dict[str, dict[str, Any]],
    scan_status: dict[str, Any],
    row_key: Callable[[dict[str, Any]], str],
    quantity: Callable[[dict[str, Any], str], int],
) -> None:
    """Merge one product page into a deduplicated loss/defect scan."""

    cabinet_source = source == "manager_cabinet"
    product_counter = (
        "cabinet_products_scanned" if cabinet_source else "products_scanned"
    )
    sku_counter = (
        "cabinet_sku_rows_scanned" if cabinet_source else "sku_rows_scanned"
    )
    scan_status[product_counter] += len(products)

    for product in products:
        if not isinstance(product, dict):
            continue
        product_archived = (
            bool(product.get("archived"))
            or product_filter in {"ARCHIVE", "ARCHIVED"}
        )
        for source_row in flatten_sku_rows([product], lang=language):
            row = dict(source_row)
            raw_value = row.get("raw")
            raw: dict[str, Any] = raw_value if isinstance(raw_value, dict) else {}
            observation = observe_loss_quantities(raw)
            scan_status[sku_counter] += 1
            if observation.missing_available:
                scan_status["missing_field_present"] = True
            if observation.missing is not None:
                row["missing"] = observation.missing
            if missing_quantity_is_reportable(observation):
                scan_status["missing_data_available"] = True
                scan_status["missing_source"] = source
                row["missing_source"] = source
            if observation.defected is not None:
                if not cabinet_source:
                    scan_status["defected_data_available"] = True
                row["defected"] = observation.defected
                row["defected_source"] = source
            row["archived"] = product_archived or bool(raw.get("archived"))
            row["loss_all_time"] = True
            row["loss_only"] = True
            row["data_source"] = source
            row["missing"] = quantity(row, "missing")
            row["defected"] = quantity(row, "defected")
            if row["missing"] <= 0 and row["defected"] <= 0:
                continue

            key = row_key(row)
            source_filter = (
                f"CABINET_{product_filter}" if cabinet_source else product_filter
            )
            current = merged.get(key)
            if current is None:
                row["source_filters"] = [source_filter]
                merged[key] = row
                continue

            previous_missing = quantity(current, "missing")
            previous_defected = quantity(current, "defected")
            if row["missing"] > previous_missing:
                current["missing"] = row["missing"]
                current["missing_source"] = source
                current["data_source"] = source
            if row["defected"] > previous_defected:
                current["defected"] = row["defected"]
                current["defected_source"] = source
            current["archived"] = bool(current.get("archived")) or bool(
                row.get("archived")
            )
            source_filters = list(current.get("source_filters") or [])
            if source_filter not in source_filters:
                source_filters.append(source_filter)
            current["source_filters"] = source_filters
            for field in (
                "price",
                "commission",
                "total",
                "active",
                "fbo",
                "fbs",
                "status",
                "product_status",
                "product_status_title",
                "product_status_description",
                "moderation_status",
                "moderation_status_title",
                "has_any_sku_blocked",
                "sku_blocked",
                "blocking_reason",
                "sku_block_reason_title",
                "sku_block_reason_message",
                "product_id",
                "sku_id",
                "barcode",
                "seller_item_code",
            ):
                if (
                    current.get(field) in (None, "", "—")
                    and row.get(field) not in (None, "", "—")
                ):
                    current[field] = row.get(field)
            annotate_stock_availability(current)


def loss_rows_from_snapshot(
    snapshot: Mapping[str, Mapping[str, Any]],
) -> list[dict[str, Any]]:
    """Convert last confirmed counters into report rows without calling them live."""

    rows: list[dict[str, Any]] = []
    for key, item in snapshot.items():
        missing = max(0, int(item.get("missing_qty") or 0))
        if missing <= 0:
            continue
        rows.append(
            {
                "product_title": str(item.get("product_title") or "—"),
                "sku_full_title": str(item.get("sku_title") or ""),
                "sku_title": str(item.get("sku_title") or ""),
                "sku_id": str(item.get("sku_id") or ""),
                "barcode": str(item.get("barcode") or ""),
                "price": max(0.0, float(item.get("price") or 0)),
                "missing": missing,
                "defected": max(0, int(item.get("defected_qty") or 0)),
                "loss_all_time": True,
                "loss_only": True,
                "data_source": "last_known_snapshot",
                "source_filters": ["LAST_KNOWN"],
                "snapshot_key": str(key),
            }
        )
    return rows


def empty_loss_report_text(
    *,
    kind: str,
    shop_id: int,
    lang: str,
    status: Mapping[str, Any],
    unavailable_filters: list[str],
) -> str:
    """Explain an empty report without treating a deprecated zero as proof."""

    uz = str(lang or "").strip().lower().startswith("uz")
    loss = kind == "loss"
    available = bool(
        status.get("missing_data_available" if loss else "defected_data_available")
    )
    scanned = int(status.get("sku_rows_scanned") or 0)
    cabinet_scanned = int(status.get("cabinet_sku_rows_scanned") or 0)
    cabinet_attempted = bool(status.get("cabinet_fallback_attempted"))
    cabinet_error = str(status.get("cabinet_fallback_error") or "")
    if not available and loss:
        if cabinet_attempted and not cabinet_error:
            detail = (
                f"Seller OpenAPI va kabinet API tekshirildi "
                f"({scanned + cabinet_scanned} ta SKU). OpenAPI’dagi "
                "quantityMissing maydoni eskirgan va 0 qaytardi, kabinet API "
                "esa ijobiy yo‘qotish miqdorini bermadi. Bu yo‘qotish yo‘q "
                "degani emas; noto‘g‘ri Excel yaratilmadi."
                if uz
                else f"Проверены Seller OpenAPI и API кабинета "
                f"({scanned + cabinet_scanned} SKU). Устаревшее поле "
                "quantityMissing вернуло 0, а кабинет не передал ненулевые "
                "потери. Это не подтверждает их отсутствие; неверный Excel "
                "не создан."
            )
        else:
            detail = (
                "Seller OpenAPI’dagi quantityMissing maydoni eskirgan va 0 "
                "qiymati yo‘qotish yo‘qligini tasdiqlamaydi. Kabinet API "
                "hozir mavjud emas; noto‘g‘ri Excel yaratilmadi."
                if uz
                else "Поле quantityMissing в Seller OpenAPI устарело, поэтому "
                "значение 0 не подтверждает отсутствие потерь. API кабинета "
                "сейчас недоступен; неверный Excel не создан."
            )
    elif not available:
        detail = (
            "Uzum API yaroqsiz tovarlar sonini bermadi; Excel yaratilmadi."
            if uz
            else "Uzum API не передал количество брака; Excel не создан."
        )
    else:
        field = "quantityMissing" if loss else "quantityDefected"
        detail = (
            f"{scanned} ta SKU tekshirildi: API {field}=0 qaytardi."
            if uz
            else f"Проверено SKU: {scanned}. API вернул {field}=0."
        )
    notes = [
        f"🏪 {'Do‘kon' if uz else 'Магазин'}: <code>{shop_id}</code>",
        detail,
    ]
    if unavailable_filters:
        notes.append(
            "⚠️ Ayrim filtrlar ishlamadi."
            if uz
            else "⚠️ Часть фильтров Uzum недоступна."
        )
    if status.get("truncated_filters"):
        notes.append(
            "⚠️ Sahifalar limiti tugadi; tekshiruv to‘liq emas."
            if uz
            else "⚠️ Достигнут лимит страниц; проверка неполная."
        )
    return "\n\n".join(notes)
