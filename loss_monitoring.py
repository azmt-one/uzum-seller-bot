from __future__ import annotations

import logging
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

from app.stock_availability import annotate_stock_availability
from formatters import flatten_sku_rows

LOGGER = logging.getLogger(__name__)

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

# ``SkuForTable`` exposes the FBO unit lifecycle as cumulative/current buckets.
# ``quantityMissing`` used to be one of those buckets, but Uzum now returns a
# deprecated zero for shops that still have missing units.  A missing balance
# can therefore be reconstructed only when every other documented FBO bucket
# is present.  ``quantityFbs`` is deliberately excluded: those units remain in
# the seller's own stock and are not part of the Uzum-warehouse FBO lifecycle.
FBO_BALANCE_FIELDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("created", ("quantityCreated",)),
    ("active", ("quantityActive",)),
    ("additional", ("quantityAdditional",)),
    ("photo_studio", ("quantityOnPhotoStudio",)),
    ("archived", ("quantityArchived",)),
    ("sold", ("quantitySold",)),
    ("returned", ("quantityReturned",)),
    ("defected", ("quantityDefected",)),
    ("pending", ("quantityPending",)),
)


@dataclass(frozen=True)
class LossQuantityObservation:
    missing: float | None
    defected: float | None
    missing_available: bool
    defected_available: bool


@dataclass(frozen=True)
class FboStockBalanceObservation:
    """Result of a conservative FBO lifecycle reconciliation for one SKU."""

    missing: int | None
    complete: bool
    consistent: bool | None
    created: int | None
    accounted: int | None
    unavailable_fields: tuple[str, ...]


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


def _nonnegative_integer_field(
    source: Mapping[str, Any],
    names: tuple[str, ...],
) -> tuple[int | None, bool]:
    """Read an exact non-negative counter and report whether its key exists."""

    lower_keys = {str(key).casefold(): key for key in source}
    for name in names:
        actual = name if name in source else lower_keys.get(name.casefold())
        if actual is None:
            continue
        value = source.get(actual)
        if value is None or isinstance(value, bool):
            return None, True
        try:
            number = Decimal(
                str(value).strip().replace(" ", "").replace(",", ".")
            )
        except (InvalidOperation, TypeError, ValueError):
            return None, True
        if (
            not number.is_finite()
            or number < 0
            or number != number.to_integral_value()
        ):
            return None, True
        return int(number), True
    return None, False


def infer_fbo_missing_from_stock_balance(
    source: Any,
) -> FboStockBalanceObservation:
    """Infer unaccounted FBO units from the complete documented SKU lifecycle.

    The residual is actionable only when all required counters are present,
    integral and non-negative.  An over-accounted row is rejected instead of
    being clamped, because it indicates overlapping/stale API counters.
    """

    if not isinstance(source, Mapping):
        return FboStockBalanceObservation(
            missing=None,
            complete=False,
            consistent=None,
            created=None,
            accounted=None,
            unavailable_fields=tuple(name for name, _aliases in FBO_BALANCE_FIELDS),
        )

    counters: dict[str, int] = {}
    unavailable: list[str] = []
    for name, aliases in FBO_BALANCE_FIELDS:
        value, present = _nonnegative_integer_field(source, aliases)
        if not present or value is None:
            unavailable.append(aliases[0])
            continue
        counters[name] = value

    if unavailable:
        return FboStockBalanceObservation(
            missing=None,
            complete=False,
            consistent=None,
            created=counters.get("created"),
            accounted=None,
            unavailable_fields=tuple(unavailable),
        )

    created = counters["created"]
    accounted = sum(
        value for name, value in counters.items() if name != "created"
    )
    if accounted > created:
        return FboStockBalanceObservation(
            missing=None,
            complete=True,
            consistent=False,
            created=created,
            accounted=accounted,
            unavailable_fields=(),
        )
    return FboStockBalanceObservation(
        missing=created - accounted,
        complete=True,
        consistent=True,
        created=created,
        accounted=accounted,
        unavailable_fields=(),
    )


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
        "stock_balance_rows_scanned": 0,
        "stock_balance_complete_rows": 0,
        "stock_balance_inconsistent_rows": 0,
        "stock_balance_candidate_rows": 0,
        "stock_balance_candidate_units": 0,
        "history_attempted": False,
        "history_available": False,
        "history_error": "",
        "history_complete_skus": 0,
        "history_inconsistent_skus": 0,
        "history_missing_invoice_skus": 0,
        "history_candidate_rows": 0,
        "history_candidate_units": 0,
        "truncated_filters": [],
    }


def _record_missing_source(scan_status: dict[str, Any], source: str) -> None:
    current = str(scan_status.get("missing_source") or "unavailable")
    if current == "unavailable":
        scan_status["missing_source"] = source
    elif current != source and current != "mixed":
        scan_status["missing_source"] = "mixed"


def stock_balance_source_note(lang: str, missing_source: Any) -> str:
    """Describe the auditable FBO movement source for report captions."""

    if missing_source not in {"historical_fbo_reconciliation", "mixed"}:
        return ""
    if str(lang or "").strip().lower().startswith("uz"):
        return (
            "\nℹ️ Yo‘qotishlar qabul qilingan FBO yetkazmalari, qaytarmalar "
            "va joriy SKU qoldiqlarining tarixiy solishtiruvi orqali aniqlandi."
        )
    return (
        "\nℹ️ Потери определены исторической сверкой принятых FBO-поставок, "
        "возвратов продавцу и текущих состояний SKU."
    )


def loss_report_source_note(
    lang: str,
    missing_source: Any,
    *,
    stale: bool = False,
) -> str:
    """Return the highest-priority source note for a simple loss report."""

    uz = str(lang or "").strip().lower().startswith("uz")
    if missing_source == "manager_cabinet":
        return (
            "\nℹ️ Ma’lumot kabinetning menejer API’sidan olindi."
            if uz
            else "\nℹ️ Потери получены через менеджерский API кабинета."
        )
    balance_note = stock_balance_source_note(lang, missing_source)
    if balance_note:
        return balance_note
    if stale:
        return (
            "\n⚠️ Bu oxirgi tasdiqlangan qiymatlar; Uzum hozir joriy sonni "
            "bermayapti."
            if uz
            else "\n⚠️ Это последние подтверждённые значения; текущий счётчик "
            "Uzum не передал."
        )
    return ""


def finalize_loss_scan(
    rows: list[dict[str, Any]],
    *,
    scan_status: dict[str, Any],
    shop_id: int,
    filters: Iterable[str],
    unavailable_filters: Iterable[str],
    force_refresh: bool,
    quantity: Callable[[dict[str, Any], str], int],
) -> None:
    """Finalize ordering and auditable diagnostics for a completed loss scan."""

    stock_balance_rows = [
        row
        for row in rows
        if row.get("missing_source") == "seller_openapi_stock_balance"
        and quantity(row, "missing") > 0
    ]
    scan_status["stock_balance_candidate_rows"] = len(stock_balance_rows)
    scan_status["stock_balance_candidate_units"] = sum(
        quantity(row, "missing") for row in stock_balance_rows
    )
    for row in stock_balance_rows[:20]:
        LOGGER.info(
            "Loss balance candidate shop=%s sku=%s barcode=%s created=%s "
            "accounted=%s missing=%s",
            shop_id,
            str(row.get("sku_id") or "none"),
            str(row.get("barcode") or "none"),
            int(row.get("quantity_created") or 0),
            int(row.get("quantity_accounted") or 0),
            quantity(row, "missing"),
        )
    if len(stock_balance_rows) > 20:
        LOGGER.info(
            "Loss balance candidates truncated in log shop=%s hidden=%s",
            shop_id,
            len(stock_balance_rows) - 20,
        )
    rows.sort(
        key=lambda row: (
            -(quantity(row, "missing") + quantity(row, "defected")),
            str(row.get("product_title") or ""),
        )
    )
    LOGGER.info(
        "Loss report completed shop=%s filters=%s rows=%s sku_rows=%s "
        "cabinet_sku_rows=%s missing_field_present=%s missing_available=%s "
        "missing_source=%s balance_complete=%s balance_candidates=%s "
        "balance_units=%s balance_inconsistent=%s defected_available=%s "
        "history_available=%s history_complete=%s history_candidates=%s "
        "history_units=%s history_inconsistent=%s history_missing_invoices=%s "
        "history_error=%s "
        "truncated_filters=%s unavailable_filters=%s cabinet_error=%s "
        "force_refresh=%s",
        shop_id,
        ",".join(filters),
        len(rows),
        int(scan_status["sku_rows_scanned"]),
        int(scan_status["cabinet_sku_rows_scanned"]),
        bool(scan_status["missing_field_present"]),
        bool(scan_status["missing_data_available"]),
        str(scan_status["missing_source"]),
        int(scan_status["stock_balance_complete_rows"]),
        int(scan_status["stock_balance_candidate_rows"]),
        int(scan_status["stock_balance_candidate_units"]),
        int(scan_status["stock_balance_inconsistent_rows"]),
        bool(scan_status["defected_data_available"]),
        bool(scan_status.get("history_available")),
        int(scan_status.get("history_complete_skus") or 0),
        int(scan_status.get("history_candidate_rows") or 0),
        int(scan_status.get("history_candidate_units") or 0),
        int(scan_status.get("history_inconsistent_skus") or 0),
        int(scan_status.get("history_missing_invoice_skus") or 0),
        str(scan_status.get("history_error") or "none"),
        ",".join(scan_status["truncated_filters"]) or "none",
        ",".join(unavailable_filters) or "none",
        str(scan_status["cabinet_fallback_error"] or "none"),
        force_refresh,
    )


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
            # Current product counters alone are not historical evidence of a
            # loss. r45 inferred a residual from quantityCreated, but Uzum can
            # remove old missing units from that aggregate. Historical invoice
            # and seller-return movements are reconciled separately in r46.
            balance = None
            scan_status[sku_counter] += 1
            if balance is not None:
                scan_status["stock_balance_rows_scanned"] += 1
                if balance.complete:
                    scan_status["stock_balance_complete_rows"] += 1
                if balance.consistent is False:
                    scan_status["stock_balance_inconsistent_rows"] += 1
            if observation.missing_available:
                scan_status["missing_field_present"] = True
            if observation.missing is not None:
                row["missing"] = observation.missing
            if missing_quantity_is_reportable(observation):
                scan_status["missing_data_available"] = True
                _record_missing_source(scan_status, source)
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
                current["missing_source"] = row.get("missing_source") or source
                current["data_source"] = source
                for field in ("quantity_created", "quantity_accounted"):
                    if row.get(field) is not None:
                        current[field] = row.get(field)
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
    balance_complete = int(status.get("stock_balance_complete_rows") or 0)
    balance_inconsistent = int(
        status.get("stock_balance_inconsistent_rows") or 0
    )
    if not available and loss:
        history_attempted = bool(status.get("history_attempted"))
        history_available = bool(status.get("history_available"))
        history_complete = int(status.get("history_complete_skus") or 0)
        history_inconsistent = int(status.get("history_inconsistent_skus") or 0)
        history_missing = int(status.get("history_missing_invoice_skus") or 0)
        history_error = str(status.get("history_error") or "")
        if history_attempted and history_available:
            detail = (
                f"FBO tarixi bo‘yicha {history_complete} ta SKU tekshirildi: "
                "qabul qilingan yetkazmalar, sotuvchi qaytarmalari va joriy "
                "qoldiqlar orasida tasdiqlangan yo‘qotish topilmadi. "
                f"Mos kelmagan SKU: {history_inconsistent}; yetkazma tarixi "
                f"topilmagan SKU: {history_missing}."
                if uz
                else f"По истории FBO проверено {history_complete} SKU: "
                "подтверждённого остатка между принятыми поставками, "
                "возвратами продавцу и текущими состояниями не найдено. "
                f"Несогласованных SKU: {history_inconsistent}; без истории "
                f"поставок: {history_missing}."
            )
        elif history_attempted:
            detail = (
                "FBO harakatlarining to‘liq tarixini ishonchli yig‘ib bo‘lmadi "
                f"({history_error or 'noma’lum xato'}); bu yo‘qotishlar yo‘qligini "
                "tasdiqlamaydi; noto‘g‘ri Excel yaratilmadi."
                if uz
                else "Не удалось надёжно собрать полную историю движений FBO "
                f"({history_error or 'неизвестная ошибка'}); это не подтверждает "
                "отсутствие потерь; сомнительный Excel не создан."
            )
        elif balance_complete > 0:
            fully_reconciled = (
                balance_complete == scanned and balance_inconsistent == 0
            )
            detail = (
                (
                    f"{scanned} ta SKU bo‘yicha to‘liq FBO balansi tekshirildi: "
                    "yaratilgan birliklarning barchasi ombor, sotuv, qaytarish "
                    "yoki boshqa hujjatlashtirilgan holatda. Hisobga olinmagan "
                    "birlik topilmadi."
                )
                if uz and fully_reconciled
                else (
                    f"По {scanned} SKU выполнена полная сверка FBO: все "
                    "созданные единицы находятся на складе, проданы, возвращены "
                    "или учтены в другом документированном состоянии. "
                    "Неучтённых единиц не найдено."
                )
                if fully_reconciled
                else (
                    f"FBO balansini faqat {balance_complete}/{scanned} ta SKU "
                    "uchun to‘liq tuzish mumkin bo‘ldi; ishonchli yo‘qotish "
                    "topilmadi va noto‘g‘ri Excel yaratilmadi."
                )
                if uz
                else (
                    f"Полный FBO-баланс удалось построить только для "
                    f"{balance_complete} из {scanned} SKU; подтверждённых "
                    "потерь нет, поэтому сомнительный Excel не создан."
                )
            )
        elif cabinet_attempted and not cabinet_error:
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
