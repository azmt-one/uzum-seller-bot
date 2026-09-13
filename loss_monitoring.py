from __future__ import annotations

import logging
from collections.abc import Callable, Iterable, Mapping
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

from app.stock_availability import annotate_stock_availability
from formatters import flatten_sku_rows

LOGGER = logging.getLogger(__name__)

MISSING_QUANTITY_FIELDS = ("quantityMissing",)
DEFECTED_QUANTITY_FIELDS = ("quantityDefected",)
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

FBO_BALANCE_CANDIDATE_FIELDS = (
    "sku_key",
    "product_id",
    "product_title",
    "sku_title",
    "sku_id",
    "barcode",
    "seller_item_code",
    "price",
    "commission",
    "created",
    "sold",
    "returned",
    "net_sold",
    "current_stock",
    "accounted",
    "gap",
    "reason",
    "source_filters",
)

FBO_COUNTER_DIAGNOSTIC_FIELDS = (
    "sku_key",
    "product_id",
    "product_title",
    "sku_title",
    "sku_id",
    "barcode",
    "seller_item_code",
    "price",
    "commission",
    "created",
    "active",
    "additional",
    "photo_studio",
    "archived",
    "sold",
    "returned",
    "defected",
    "pending",
    "current_stock",
    "accounted",
    "audit_gap",
    "official_missing",
    "official_missing_present",
    "complete",
    "consistent",
    "reason",
    "duplicate_conflict",
    "source_filters",
)

HISTORICAL_FBO_CANDIDATE_FORMULA_VERSION = 111
HISTORICAL_FBO_CANDIDATE_FORMULA = (
    "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
    "sellerReturns-currentBuyerReverse-compensated"
)
# An incomplete movement scope can be shown only as an investigation list and
# only while the aggregate gap remains small relative to all accepted FBO
# custody in the same fully revalidated SKU ledger. This blocks the observed
# 63,969 / 82,414 gross false-gap shape while retaining the 199 / 91,887
# bounded candidate window.
HISTORICAL_FBO_INVESTIGATION_MAX_GAP_BPS = 500


@dataclass(frozen=True)
class LossQuantityObservation:
    missing: float | None
    defected: float | None
    missing_available: bool
    defected_available: bool


@dataclass(frozen=True)
class FboStockBalanceObservation:
    """Diagnostic-only current SKU balance; never proof of a loss."""

    missing: int | None
    complete: bool
    consistent: bool | None
    created: int | None
    accounted: int | None
    unavailable_fields: tuple[str, ...]
    reason: str
    sold: int | None
    returned: int | None
    net_sold: int | None
    current_stock: int | None


def _nonnegative_integer_field(
    source: Mapping[str, Any],
    names: tuple[str, ...],
) -> tuple[int | None, bool]:
    lower_keys = {str(key).casefold(): key for key in source}
    for name in names:
        actual = name if name in source else lower_keys.get(name.casefold())
        if actual is None:
            continue
        value = source.get(actual)
        if value is None or isinstance(value, bool):
            return None, True
        try:
            number = Decimal(str(value).strip().replace(" ", "").replace(",", "."))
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


def _numeric_field(
    source: Mapping[str, Any],
    names: tuple[str, ...],
) -> tuple[float | None, bool]:
    value, present = _nonnegative_integer_field(source, names)
    return (float(value) if value is not None else None), present


def infer_fbo_missing_from_stock_balance(source: Any) -> FboStockBalanceObservation:
    """Audit counter compatibility without treating the result as a loss.

    The counters are useful for explaining why a proposed formula is invalid,
    but Uzum does not document them as one lifetime conservation ledger.  A
    positive ``missing`` here is therefore an audit gap only.
    """

    if not isinstance(source, Mapping):
        return FboStockBalanceObservation(
            missing=None,
            complete=False,
            consistent=None,
            created=None,
            accounted=None,
            unavailable_fields=tuple(name for name, _aliases in FBO_BALANCE_FIELDS),
            reason="invalid_source",
            sold=None,
            returned=None,
            net_sold=None,
            current_stock=None,
        )
    counters: dict[str, int] = {}
    unavailable: list[str] = []
    for name, aliases in FBO_BALANCE_FIELDS:
        value, present = _nonnegative_integer_field(source, aliases)
        if not present or value is None:
            unavailable.append(aliases[0])
        else:
            counters[name] = value
    if unavailable:
        return FboStockBalanceObservation(
            missing=None,
            complete=False,
            consistent=None,
            created=counters.get("created"),
            accounted=None,
            unavailable_fields=tuple(unavailable),
            reason="missing_fields",
            sold=counters.get("sold"),
            returned=counters.get("returned"),
            net_sold=None,
            current_stock=None,
        )
    created = counters["created"]
    sold = counters["sold"]
    returned = counters["returned"]
    current_stock = sum(
        value
        for name, value in counters.items()
        if name not in {"created", "sold", "returned"}
    )
    if returned > sold:
        return FboStockBalanceObservation(
            missing=None,
            complete=True,
            consistent=False,
            created=created,
            accounted=None,
            unavailable_fields=(),
            reason="returned_gt_sold",
            sold=sold,
            returned=returned,
            net_sold=None,
            current_stock=current_stock,
        )
    net_sold = sold - returned
    accounted = net_sold + current_stock
    if accounted > created:
        return FboStockBalanceObservation(
            missing=None,
            complete=True,
            consistent=False,
            created=created,
            accounted=accounted,
            unavailable_fields=(),
            reason="accounted_gt_created",
            sold=sold,
            returned=returned,
            net_sold=net_sold,
            current_stock=current_stock,
        )
    missing = created - accounted
    return FboStockBalanceObservation(
        missing=missing,
        complete=True,
        consistent=True,
        created=created,
        accounted=accounted,
        unavailable_fields=(),
        reason="gap" if missing > 0 else "balanced",
        sold=sold,
        returned=returned,
        net_sold=net_sold,
        current_stock=current_stock,
    )


def observe_loss_quantities(source: Any) -> LossQuantityObservation:
    if not isinstance(source, Mapping):
        return LossQuantityObservation(None, None, False, False)
    missing, missing_available = _numeric_field(source, MISSING_QUANTITY_FIELDS)
    defected, defected_available = _numeric_field(source, DEFECTED_QUANTITY_FIELDS)
    return LossQuantityObservation(
        missing=missing,
        defected=defected,
        missing_available=missing_available,
        defected_available=defected_available,
    )


def missing_quantity_is_reportable(observation: LossQuantityObservation) -> bool:
    """Only a positive quantityMissing returned by Uzum is reportable."""

    return observation.missing is not None and observation.missing > 0


def preserve_unavailable_quantities(
    previous: Mapping[str, Mapping[str, Any]],
    current: Mapping[str, Mapping[str, Any]],
    *,
    missing_available: bool,
    defected_available: bool,
) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    for key, source in current.items():
        item = dict(source)
        old = previous.get(key) or {}
        if not missing_available:
            # Historical rows have no provenance marker. Older releases could
            # store calculated gaps here, so retaining them would revive false
            # losses after the authoritative field disappears.
            item["missing_qty"] = 0
        if not defected_available:
            item["defected_qty"] = max(0, int(old.get("defected_qty") or 0))
        result[str(key)] = item
    return result


def new_loss_scan_status() -> dict[str, Any]:
    return {
        "products_scanned": 0,
        "sku_rows_scanned": 0,
        "cabinet_products_scanned": 0,
        "cabinet_sku_rows_scanned": 0,
        "missing_field_present": False,
        "seller_missing_field_rows": 0,
        "cabinet_missing_field_rows": 0,
        "seller_defected_field_rows": 0,
        "cabinet_defected_field_rows": 0,
        "missing_data_available": False,
        "missing_source": "unavailable",
        "defected_data_available": False,
        "cabinet_fallback_attempted": False,
        "cabinet_fallback_error": "",
        "cabinet_scan_deferred": False,
        "manager_connection_enabled": False,
        "cabinet_access_required": False,
        "quantity_conflicts": 0,
        "stock_balance_rows_scanned": 0,
        "stock_balance_complete_rows": 0,
        "stock_balance_inconsistent_rows": 0,
        "stock_balance_duplicate_conflicts": 0,
        "stock_balance_model_supported": False,
        "stock_balance_formula_version": 0,
        "stock_balance_formula": "unsupported",
        "stock_balance_reason_counts": {},
        "stock_balance_candidate_rows": 0,
        "stock_balance_candidate_units": 0,
        "stock_balance_candidates": [],
        "stock_balance_untrusted_gap_rows": 0,
        "stock_balance_untrusted_gap_units": 0,
        "stock_counter_diagnostics": [],
        "history_attempted": False,
        "history_sources_loaded": False,
        "history_model_supported": False,
        "history_scan_skipped_reason": "",
        "history_catalog_complete": False,
        "history_available": False,
        "history_authoritative": False,
        "history_zero_authoritative": False,
        "history_error": "",
        "history_formula_version": 0,
        "history_current_products": 0,
        "history_current_skus": 0,
        "history_accepted_skus": 0,
        "history_complete_skus": 0,
        "history_inconsistent_skus": 0,
        "history_skipped_skus": 0,
        "history_scope_complete": False,
        "history_missing_invoice_skus": 0,
        "history_orphan_invoice_skus": 0,
        "history_invoice_unmatched_samples": [],
        "history_invoice_orphan_samples": [],
        "history_unmatched_outbound_rows": 0,
        "history_orphan_outbound_rows": 0,
        "history_unmatched_outbound_by_source": {},
        "history_orphan_outbound_by_source": {},
        "history_unmatched_samples": [],
        "history_orphan_samples": [],
        "history_ambiguous_movements": 0,
        "history_invalid_movements": 0,
        "history_finance_fbo_rows": 0,
        "history_finance_fbs_excluded_rows": 0,
        "history_finance_gross_units": 0,
        "history_finance_return_units": 0,
        "history_finance_cancelled_units": 0,
        "history_finance_support_rows": 0,
        "history_finance_cancelled_rows": 0,
        "history_invoices": 0,
        "history_returns": 0,
        "history_fbs_orders": 0,
        "history_finance_orders": 0,
        "history_cache_hit": False,
        "history_candidate_rows": 0,
        "history_candidate_units": 0,
        "history_diagnostic_rows": 0,
        "history_diagnostic_units": 0,
        "history_sku_diagnostics": [],
        "truncated_filters": [],
    }


def _record_missing_source(scan_status: dict[str, Any], source: str) -> None:
    current = str(scan_status.get("missing_source") or "unavailable")
    if current == "unavailable":
        scan_status["missing_source"] = source
    elif current != source and current != "mixed":
        scan_status["missing_source"] = "mixed"


def stock_balance_source_note(lang: str, missing_source: Any) -> str:
    if missing_source not in {
        "calculated_fbo_balance",
        "historical_fbo_reconciliation",
        "historical_fbo_diagnostic",
        "mixed",
    }:
        return ""
    uz = str(lang or "").strip().lower().startswith("uz")
    if missing_source == "calculated_fbo_balance":
        if uz:
            return (
                "\n⚠️ Joriy SKU hisoblagichlaridan hisoblangan tafovut "
                "yo‘qotish sifatida ishlatilmaydi: bu maydonlar yagona "
                "tarixiy balans emas."
            )
        return (
            "\n⚠️ Расчёт по текущим счётчикам SKU не используется как "
            "потеря: эти поля не образуют единый исторический баланс."
        )
    if missing_source == "historical_fbo_reconciliation":
        if uz:
            return (
                "\nℹ️ Ro‘yxat to‘liq FBO solishtiruvi asosida hisoblangan: "
                "qabul qilingan tovarlar − FBO savdosi − joriy qoldiq − "
                "sotuvchiga va yo‘ldagi qaytarishlar. FBS/DBS alohida "
                "ajratilgan. Kompensatsiya bo‘yicha yakuniy "
                "qarorni Uzum qabul qiladi."
            )
        return (
            "\nℹ️ Список рассчитан по полной сверке FBO: принято по "
            "накладным − накопительные продажи FBO − текущие остатки − "
            "возвраты продавцу и в пути. FBS/DBS отделены. Окончательное "
            "решение о компенсации принимает Uzum."
        )
    if missing_source == "mixed":
        if uz:
            return (
                "\nℹ️ Hisobot Uzum hisoblagichlari va to‘liq FBO tarixiy "
                "solishtiruvi natijalarini birlashtiradi. Yakuniy qarorni "
                "Uzum qabul qiladi."
            )
        return (
            "\nℹ️ Реестр объединяет счётчики Uzum и результаты полной "
            "исторической FBO-сверки. Окончательное решение принимает Uzum."
        )
    if uz:
        return (
            "\n⚠️ FBO tarixiy solishtiruvi faqat diagnostika uchun; u Uzum "
            "tomonidan tasdiqlangan yo‘qotish hisoblanmaydi."
        )
    return (
        "\n⚠️ Историческая FBO-сверка используется только для диагностики и "
        "не является подтверждённой Uzum потерей."
    )


def loss_report_source_note(
    lang: str,
    missing_source: Any,
    *,
    stale: bool = False,
) -> str:
    uz = str(lang or "").strip().lower().startswith("uz")
    if missing_source == "official_left_out_report":
        return (
            "\nℹ️ Yo‘qotishlar Uzum’ning rasmiy LEFT_OUT hisobotida tasdiqlangan."
            if uz
            else "\nℹ️ Потери подтверждены официальным реестром LEFT_OUT от Uzum."
        )
    if missing_source == "manager_cabinet":
        return (
            "\nℹ️ Yo‘qotish ma’lumotlari do‘kon kabinetida tasdiqlangan."
            if uz
            else "\nℹ️ Данные о потерях подтверждены в кабинете магазина."
        )
    diagnostic_note = stock_balance_source_note(lang, missing_source)
    if diagnostic_note:
        return diagnostic_note
    if stale:
        return (
            "\n⚠️ Bu oxirgi tasdiqlangan qiymatlar; Uzum hozir joriy sonni bermayapti."
            if uz
            else "\n⚠️ Это последние подтверждённые значения; текущий счётчик Uzum не передал."
        )
    return ""


def compensation_report_loading_text(*, kind: str, lang: str) -> str:
    """Return a neutral progress message before report availability is known."""
    uz = str(lang or "").strip().lower().startswith("uz")
    loss = kind == "loss"
    if uz:
        return (
            "⌛ Yo‘qolgan tovarlar tekshirilmoqda..."
            if loss
            else "⌛ Brak mahsulotlar tekshirilmoqda..."
        )
    return (
        "⌛ Проверяю потерянные товары..."
        if loss
        else "⌛ Проверяю товары с браком..."
    )


def finalize_loss_scan(
    rows: list[dict[str, Any]],
    *,
    scan_status: dict[str, Any],
    shop_id: int,
    filters: Iterable[str],
    unavailable_filters: Iterable[str],
    force_refresh: bool,
    quantity: Callable[[dict[str, Any], str], int],
    balance_diagnostics: Mapping[str, Mapping[str, Any]] | None = None,
) -> None:
    if balance_diagnostics is None:
        stored_diagnostics = scan_status.pop("_stock_balance_diagnostics", {})
        balance_diagnostics = (
            stored_diagnostics
            if isinstance(stored_diagnostics, Mapping)
            else {}
        )
    else:
        scan_status.pop("_stock_balance_diagnostics", None)
    diagnostic_rows = list((balance_diagnostics or {}).values())
    usable_rows = [
        item
        for item in diagnostic_rows
        if not bool(item.get("duplicate_conflict"))
    ]
    untrusted_gap_rows = [
        item
        for item in usable_rows
        if bool(item.get("complete"))
        and item.get("consistent") is True
        and int(item.get("gap") or item.get("missing") or 0) > 0
        and int(item.get("confirmed_missing") or 0) <= 0
    ]
    untrusted_gap_rows.sort(
        key=lambda value: (
            -int(value.get("gap") or value.get("missing") or 0),
            str(value.get("sku_id") or value.get("barcode") or ""),
        )
    )
    scan_status["stock_balance_rows_scanned"] = len(diagnostic_rows)
    scan_status["stock_balance_complete_rows"] = sum(
        1 for item in usable_rows if bool(item.get("complete"))
    )
    scan_status["stock_balance_inconsistent_rows"] = sum(
        1
        for item in diagnostic_rows
        if bool(item.get("duplicate_conflict"))
        or item.get("consistent") is False
    )
    scan_status["stock_balance_duplicate_conflicts"] = sum(
        1 for item in diagnostic_rows if bool(item.get("duplicate_conflict"))
    )
    reason_counts: dict[str, int] = {}
    for item in diagnostic_rows:
        reason = (
            "duplicate_conflict"
            if bool(item.get("duplicate_conflict"))
            else str(item.get("reason") or "unknown")
        )
        reason_counts[reason] = reason_counts.get(reason, 0) + 1
    scan_status["stock_balance_model_supported"] = False
    scan_status["stock_balance_formula_version"] = 0
    scan_status["stock_balance_formula"] = "unsupported"
    scan_status["stock_balance_reason_counts"] = dict(
        sorted(reason_counts.items())
    )
    scan_status["stock_balance_candidate_rows"] = 0
    scan_status["stock_balance_candidate_units"] = 0
    scan_status["stock_balance_candidates"] = []
    scan_status["stock_balance_untrusted_gap_rows"] = len(
        untrusted_gap_rows
    )
    scan_status["stock_balance_untrusted_gap_units"] = sum(
        int(item.get("gap") or item.get("missing") or 0)
        for item in untrusted_gap_rows
    )
    scan_status["stock_counter_diagnostics"] = [
        {
            field: (
                list(item.get(field) or [])
                if field == "source_filters"
                else item.get(field)
            )
            for field in FBO_COUNTER_DIAGNOSTIC_FIELDS
        }
        for item in sorted(
            diagnostic_rows,
            key=lambda value: (
                str(value.get("product_title") or "").casefold(),
                str(value.get("sku_id") or value.get("barcode") or ""),
            ),
        )
    ]
    if force_refresh and untrusted_gap_rows:
        LOGGER.info(
            "Unsupported FBO counter model audited shop=%s gap_rows=%s "
            "gap_units=%s; values excluded from loss report",
            shop_id,
            len(untrusted_gap_rows),
            int(scan_status["stock_balance_untrusted_gap_units"]),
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
        "missing_source=%s defected_available=%s quantity_conflicts=%s "
        "balance_rows=%s balance_complete=%s balance_inconsistent=%s "
        "balance_conflicts=%s balance_formula_version=%s balance_reasons=%s "
        "balance_candidates=%s balance_candidate_units=%s "
        "history_available=%s history_authoritative=%s history_error=%s "
        "history_skus=%s history_candidates=%s history_candidate_units=%s "
        "history_unmatched_outbound=%s history_orphan_outbound=%s "
        "history_cache_hit=%s "
        "truncated_filters=%s unavailable_filters=%s cabinet_error=%s "
        "force_refresh=%s",
        shop_id,
        ",".join(filters),
        len(rows),
        int(scan_status.get("sku_rows_scanned") or 0),
        int(scan_status.get("cabinet_sku_rows_scanned") or 0),
        bool(scan_status.get("missing_field_present")),
        bool(scan_status.get("missing_data_available")),
        str(scan_status.get("missing_source") or "unavailable"),
        bool(scan_status.get("defected_data_available")),
        int(scan_status.get("quantity_conflicts") or 0),
        int(scan_status.get("stock_balance_rows_scanned") or 0),
        int(scan_status.get("stock_balance_complete_rows") or 0),
        int(scan_status.get("stock_balance_inconsistent_rows") or 0),
        int(scan_status.get("stock_balance_duplicate_conflicts") or 0),
        int(scan_status.get("stock_balance_formula_version") or 0),
        ",".join(
            f"{key}:{value}"
            for key, value in dict(
                scan_status.get("stock_balance_reason_counts") or {}
            ).items()
        )
        or "none",
        int(scan_status.get("stock_balance_candidate_rows") or 0),
        int(scan_status.get("stock_balance_candidate_units") or 0),
        bool(scan_status.get("history_available")),
        bool(scan_status.get("history_authoritative")),
        str(scan_status.get("history_error") or "none"),
        int(scan_status.get("history_complete_skus") or 0),
        int(scan_status.get("history_candidate_rows") or 0),
        int(scan_status.get("history_candidate_units") or 0),
        int(scan_status.get("history_unmatched_outbound_rows") or 0),
        int(scan_status.get("history_orphan_outbound_rows") or 0),
        bool(scan_status.get("history_cache_hit")),
        ",".join(scan_status.get("truncated_filters") or []) or "none",
        ",".join(unavailable_filters) or "none",
        str(scan_status.get("cabinet_fallback_error") or "none"),
        force_refresh,
    )


def stock_balance_candidate_rows(
    status: Mapping[str, Any],
) -> list[dict[str, Any]]:
    """Return no rows while the counter model is unsupported.

    Kept as a compatibility boundary for callers from older releases. Raw
    counter audits are available in ``stock_counter_diagnostics`` instead.
    """

    if not bool(status.get("stock_balance_model_supported")):
        return []

    raw_rows = status.get("stock_balance_candidates")
    if not isinstance(raw_rows, (list, tuple)):
        return []
    result: list[dict[str, Any]] = []
    seen: set[str] = set()
    for source in raw_rows:
        if not isinstance(source, Mapping):
            continue
        gap, _present = _nonnegative_integer_field(source, ("gap",))
        created, _created_present = _nonnegative_integer_field(
            source,
            ("created",),
        )
        accounted, _accounted_present = _nonnegative_integer_field(
            source,
            ("accounted",),
        )
        if (
            gap is None
            or gap <= 0
            or created is None
            or accounted is None
            or accounted > created
            or created - accounted != gap
        ):
            continue
        key = str(
            source.get("sku_key")
            or source.get("sku_id")
            or source.get("barcode")
            or ""
        ).strip()
        if not key or key in seen:
            continue
        seen.add(key)
        row = {field: source.get(field) for field in FBO_BALANCE_CANDIDATE_FIELDS}
        row.update(
            {
                "sku_key": key,
                "created": created,
                "accounted": accounted,
                "gap": gap,
                "confirmed_loss": False,
                "evidence_level": "calculated_fbo_balance",
                "data_source": "seller_openapi_stock_balance",
            }
        )
        result.append(row)
    result.sort(
        key=lambda item: (
            -int(item.get("gap") or 0),
            str(item.get("product_title") or "").casefold(),
            str(item.get("sku_id") or item.get("barcode") or ""),
        )
    )
    return result


def _candidate_identity_values(source: Mapping[str, Any]) -> tuple[str, ...]:
    values: list[str] = []
    for field in ("sku_key", "sku_id", "barcode", "seller_item_code"):
        value = source.get(field)
        if value in (None, "", "-") or isinstance(value, bool):
            continue
        text = str(value).strip()
        if text and text not in values:
            values.append(text)
    return tuple(values)


def _positive_status_int(status: Mapping[str, Any], name: str) -> int:
    value, present = _nonnegative_integer_field(status, (name,))
    return int(value or 0) if present and value is not None else 0


def _historical_fbo_diagnostic_totals(
    diagnostics: Iterable[Mapping[str, Any]],
) -> tuple[int, bool]:
    """Revalidate every SKU row used as an uncertain-scope denominator."""

    accepted_total = 0
    row_count = 0
    required_names = (
        "invoice_accepted",
        "total_sold",
        "fbs_dbs_sold",
        "fbo_sold",
        "current_stock",
        "seller_returns",
        "buyer_reverse_in_transit",
        "compensated",
        "accounted",
        "calculated_missing",
        "surplus",
    )
    for raw in diagnostics:
        if not isinstance(raw, Mapping):
            return 0, False
        values: dict[str, int] = {}
        for name in required_names:
            value, present = _nonnegative_integer_field(raw, (name,))
            if not present or value is None:
                return 0, False
            values[name] = value
        accepted = values["invoice_accepted"]
        accounted = values["accounted"]
        expected_gap = max(0, accepted - accounted)
        expected_surplus = max(0, accounted - accepted)
        expected_reason = (
            "gap"
            if expected_gap > 0
            else "surplus"
            if expected_surplus > 0
            else "balanced"
        )
        if not (
            raw.get("complete") is True
            and str(raw.get("custody_basis") or "") == "quantityAccepted"
            and accepted > 0
            and values["total_sold"] >= values["fbs_dbs_sold"]
            and values["total_sold"] - values["fbs_dbs_sold"]
            == values["fbo_sold"]
            and sum(
                values[name]
                for name in (
                    "fbo_sold",
                    "current_stock",
                    "seller_returns",
                    "buyer_reverse_in_transit",
                    "compensated",
                )
            )
            == accounted
            and values["calculated_missing"] == expected_gap
            and values["surplus"] == expected_surplus
            and str(raw.get("reason") or "") == expected_reason
        ):
            return 0, False
        accepted_total += accepted
        row_count += 1
    return accepted_total, bool(row_count and accepted_total > 0)


def _historical_fbo_candidate_scope_safe(
    status: Mapping[str, Any],
    diagnostics: Iterable[Mapping[str, Any]],
    *,
    candidate_units: int,
) -> tuple[str, int]:
    """Classify a candidate scope without promoting it to confirmed loss."""

    if bool(status.get("history_movement_authoritative")):
        return "authoritative_movement", 0

    invoice_uncertainty = sum(
        _positive_status_int(status, name)
        for name in (
            "history_flow_invoice_unmapped_lines",
            "history_flow_invoice_ambiguous_lines",
            "history_flow_invoice_invalid_lines",
            "history_flow_invoice_quantity_fallback_lines",
        )
    )
    partial_rows = status.get("history_partial_candidate_rows_data")
    has_partial_rows = bool(
        isinstance(partial_rows, list)
        and any(
            isinstance(row, Mapping)
            and _positive_status_int(row, "missing") > 0
            for row in partial_rows
        )
    )
    invoice_only_lower_bound = bool(
        status.get("history_movement_partial")
        and status.get("history_partial_verified")
        and not status.get("history_authoritative")
        and status.get("history_sources_loaded")
        and status.get("history_catalog_complete")
        and status.get("history_verified_lower_bound_diagnostic")
        and invoice_uncertainty > 0
        and _positive_status_int(status, "history_flow_unmapped_outbound") == 0
        and _positive_status_int(status, "history_flow_ambiguous_outbound") == 0
        and _positive_status_int(status, "history_flow_incomplete_skus") == 0
        and has_partial_rows
    )
    if invoice_only_lower_bound:
        return "verified_invoice_lower_bound", 0

    accepted_total, diagnostics_safe = _historical_fbo_diagnostic_totals(
        diagnostics
    )
    declared_accepted = _positive_status_int(
        status,
        "history_flow_shipped_units",
    )
    accepted_total_matches = bool(
        not declared_accepted or declared_accepted == accepted_total
    )
    bounded_investigation = bool(
        status.get("history_movement_partial")
        and status.get("history_partial_verified")
        and not status.get("history_authoritative")
        and status.get("history_catalog_complete")
        and _positive_status_int(status, "history_flow_incomplete_skus") == 0
        and _positive_status_int(
            status,
            "history_catalog_duplicate_conflicts",
        )
        == 0
        and diagnostics_safe
        and accepted_total_matches
        and int(candidate_units) > 0
        and int(candidate_units) * 10_000
        <= accepted_total * HISTORICAL_FBO_INVESTIGATION_MAX_GAP_BPS
    )
    return (
        ("bounded_incomplete_investigation", accepted_total)
        if bounded_investigation
        else ("", accepted_total)
    )


def historical_fbo_candidate_rows(
    status: Mapping[str, Any],
    source_rows: Iterable[Mapping[str, Any]] = (),
) -> list[dict[str, Any]]:
    """Return verified R111 movement gaps as investigation-only rows.

    The function deliberately replays the arithmetic from the preserved SKU
    diagnostics instead of trusting a displayed counter or a precomputed total.
    It fails closed unless the accepted-custody formula, result layer and every
    positive row all match the R111 contract. Returned rows never trigger an
    automatic claim or notification; an explicit manual claim route may adapt
    them only after repeating the arithmetic checks.
    """

    if not isinstance(status, Mapping):
        return []
    if (
        int(status.get("history_truth_layers_version") or 0) < 111
        or str(status.get("history_truth_result_layer") or "") != "movement_gap"
        or not bool(status.get("history_model_supported"))
        or not bool(status.get("history_movement_available"))
        or int(status.get("history_formula_version") or 0)
        < HISTORICAL_FBO_CANDIDATE_FORMULA_VERSION
        or str(status.get("history_flow_custody_basis") or "")
        != "quantityAccepted"
        or str(status.get("history_flow_formula") or "")
        != HISTORICAL_FBO_CANDIDATE_FORMULA
    ):
        return []
    expected_rows = int(status.get("history_movement_candidate_rows") or 0)
    expected_units = int(status.get("history_movement_candidate_units") or 0)
    if expected_rows <= 0 or expected_units <= 0:
        return []
    diagnostics = status.get("history_sku_diagnostics")
    if not isinstance(diagnostics, (list, tuple)):
        return []

    catalog: dict[str, Mapping[str, Any]] = {}
    for source in source_rows:
        if not isinstance(source, Mapping):
            continue
        for identity in _candidate_identity_values(source):
            catalog.setdefault(identity, source)

    result: list[dict[str, Any]] = []
    seen: set[str] = set()
    invalid_positive_row = False
    for raw in diagnostics:
        if not isinstance(raw, Mapping):
            continue
        gap, gap_present = _nonnegative_integer_field(
            raw,
            ("calculated_missing",),
        )
        if not gap_present or gap is None:
            if str(raw.get("reason") or "") == "gap":
                invalid_positive_row = True
            continue
        if gap <= 0:
            continue

        required_names = (
            "invoice_accepted",
            "total_sold",
            "fbs_dbs_sold",
            "fbo_sold",
            "current_stock",
            "seller_returns",
            "buyer_reverse_in_transit",
            "compensated",
            "accounted",
        )
        values: dict[str, int] = {}
        valid = bool(
            raw.get("complete") is True
            and str(raw.get("reason") or "") == "gap"
            and str(raw.get("custody_basis") or "") == "quantityAccepted"
        )
        for name in required_names:
            value, present = _nonnegative_integer_field(raw, (name,))
            if not present or value is None:
                valid = False
                break
            values[name] = value
        if valid:
            accepted = values["invoice_accepted"]
            fbo_sold = values["fbo_sold"]
            accounted = values["accounted"]
            component_total = sum(
                values[name]
                for name in (
                    "fbo_sold",
                    "current_stock",
                    "seller_returns",
                    "buyer_reverse_in_transit",
                    "compensated",
                )
            )
            valid = bool(
                accepted > 0
                and values["total_sold"] - values["fbs_dbs_sold"] == fbo_sold
                and component_total == accounted
                and accepted >= accounted
                and accepted - accounted == gap
            )
        if not valid:
            invalid_positive_row = True
            continue

        identities = _candidate_identity_values(raw)
        key = identities[0] if identities else ""
        if not key or key in seen:
            invalid_positive_row = True
            continue
        seen.add(key)
        enriched: Mapping[str, Any] = {}
        for identity in identities:
            if identity in catalog:
                enriched = catalog[identity]
                break

        def field(name: str, raw: Mapping[str, Any] = raw,
                  enriched: Mapping[str, Any] = enriched) -> Any:
            value = raw.get(name)
            return enriched.get(name) if value in (None, "", "-") else value

        accepted = values["invoice_accepted"]
        accounted = values["accounted"]
        result.append(
            {
                "sku_key": key,
                "product_id": field("product_id"),
                "product_title": field("product_title"),
                "sku_title": field("sku_title"),
                "sku_full_title": field("sku_full_title"),
                "sku_id": field("sku_id"),
                "barcode": field("barcode"),
                "seller_item_code": field("seller_item_code"),
                "price": field("price"),
                "commission": field("commission"),
                "created": accepted,
                "accepted": accepted,
                "total_sold": values["total_sold"],
                "fbs_dbs_sold": values["fbs_dbs_sold"],
                "fbo_sold": values["fbo_sold"],
                "current_stock": values["current_stock"],
                "seller_returns": values["seller_returns"],
                "buyer_reverse_in_transit": values[
                    "buyer_reverse_in_transit"
                ],
                "compensated": values["compensated"],
                "accounted": accounted,
                "missing": gap,
                "gap": gap,
                "confirmed_loss": False,
                "claim_eligible": False,
                "reconciliation_complete": False,
                "candidate_notification_eligible": False,
                "evidence_level": "calculated_fbo_movement_gap",
                "data_source": "historical_fbo_reconciliation",
                "missing_source": "historical_fbo_reconciliation",
                "custody_basis": "quantityAccepted",
                "formula_version": HISTORICAL_FBO_CANDIDATE_FORMULA_VERSION,
                "formula": HISTORICAL_FBO_CANDIDATE_FORMULA,
            }
        )

    actual_units = sum(int(row.get("gap") or 0) for row in result)
    if (
        invalid_positive_row
        or len(result) != expected_rows
        or actual_units != expected_units
    ):
        LOGGER.warning(
            "Historical FBO candidate projection rejected: expected=%s/%s "
            "actual=%s/%s invalid_positive=%s",
            expected_rows,
            expected_units,
            len(result),
            actual_units,
            invalid_positive_row,
        )
        return []
    candidate_scope, accepted_total = _historical_fbo_candidate_scope_safe(
        status,
        diagnostics,
        candidate_units=actual_units,
    )
    if not candidate_scope:
        LOGGER.warning(
            "Historical FBO candidate projection blocked by incomplete scope: "
            "authoritative=%s partial=%s sources_loaded=%s catalog_complete=%s "
            "accepted=%s candidates=%s gap_bps=%s invoice_unmapped=%s "
            "outbound_unmapped=%s outbound_ambiguous=%s error=%s",
            bool(status.get("history_movement_authoritative")),
            bool(status.get("history_movement_partial")),
            bool(status.get("history_sources_loaded")),
            bool(status.get("history_catalog_complete")),
            accepted_total,
            actual_units,
            (
                int(actual_units * 10_000 / accepted_total)
                if accepted_total > 0
                else -1
            ),
            _positive_status_int(
                status,
                "history_flow_invoice_unmapped_lines",
            ),
            _positive_status_int(status, "history_flow_unmapped_outbound"),
            _positive_status_int(status, "history_flow_ambiguous_outbound"),
            str(
                status.get("history_movement_error")
                or status.get("history_error")
                or "none"
            )[:300],
        )
        return []
    for row in result:
        row["candidate_scope"] = candidate_scope
        row["investigation_only"] = True
    result.sort(
        key=lambda item: (
            -int(item.get("gap") or 0),
            str(item.get("product_title") or "").casefold(),
            str(item.get("sku_id") or item.get("barcode") or ""),
        )
    )
    return result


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
    balance_diagnostics: dict[str, dict[str, Any]] | None = None,
) -> None:
    cabinet_source = source == "manager_cabinet"
    if not cabinet_source and balance_diagnostics is None:
        stored_diagnostics = scan_status.setdefault(
            "_stock_balance_diagnostics",
            {},
        )
        if isinstance(stored_diagnostics, dict):
            balance_diagnostics = stored_diagnostics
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
        product_archived = bool(product.get("archived")) or product_filter in {
            "ARCHIVE",
            "ARCHIVED",
        }
        for source_row in flatten_sku_rows([product], lang=language):
            row = dict(source_row)
            raw_value = row.get("raw")
            raw: Mapping[str, Any] = (
                raw_value if isinstance(raw_value, Mapping) else {}
            )
            observation = observe_loss_quantities(raw)
            scan_status[sku_counter] += 1
            if not cabinet_source and balance_diagnostics is not None:
                balance = infer_fbo_missing_from_stock_balance(raw)
                balance_key = row_key(row)
                counter_values = {
                    name: _nonnegative_integer_field(raw, aliases)[0]
                    for name, aliases in FBO_BALANCE_FIELDS
                }
                diagnostic = {
                    "sku_key": balance_key,
                    "complete": balance.complete,
                    "consistent": balance.consistent,
                    "created": balance.created,
                    "sold": balance.sold,
                    "returned": balance.returned,
                    "net_sold": balance.net_sold,
                    "current_stock": balance.current_stock,
                    "accounted": balance.accounted,
                    "gap": balance.missing,
                    "audit_gap": balance.missing,
                    "active": counter_values.get("active"),
                    "additional": counter_values.get("additional"),
                    "photo_studio": counter_values.get("photo_studio"),
                    "archived": counter_values.get("archived"),
                    "defected": counter_values.get("defected"),
                    "pending": counter_values.get("pending"),
                    "unavailable_fields": balance.unavailable_fields,
                    "reason": balance.reason,
                    "duplicate_conflict": False,
                    "official_missing": (
                        int(observation.missing or 0)
                        if missing_quantity_is_reportable(observation)
                        else 0
                    ),
                    "official_missing_present": observation.missing_available,
                    "confirmed_missing": (
                        int(observation.missing or 0)
                        if missing_quantity_is_reportable(observation)
                        else 0
                    ),
                    "product_id": row.get("product_id"),
                    "product_title": row.get("product_title"),
                    "sku_title": (
                        row.get("sku_full_title") or row.get("sku_title")
                    ),
                    "sku_id": row.get("sku_id"),
                    "barcode": row.get("barcode"),
                    "seller_item_code": row.get("seller_item_code"),
                    "price": row.get("price"),
                    "commission": row.get("commission"),
                    "source_filters": [product_filter],
                }
                previous = balance_diagnostics.get(balance_key)
                if previous is None:
                    balance_diagnostics[balance_key] = diagnostic
                else:
                    comparable_fields = (
                        "complete",
                        "consistent",
                        "created",
                        "sold",
                        "returned",
                        "net_sold",
                        "current_stock",
                        "accounted",
                        "gap",
                        "active",
                        "additional",
                        "photo_studio",
                        "archived",
                        "defected",
                        "pending",
                        "unavailable_fields",
                        "reason",
                        "confirmed_missing",
                        "official_missing_present",
                    )
                    if any(
                        previous.get(field) != diagnostic.get(field)
                        for field in comparable_fields
                    ):
                        previous["duplicate_conflict"] = True
                    source_filters = list(previous.get("source_filters") or [])
                    if product_filter not in source_filters:
                        source_filters.append(product_filter)
                    previous["source_filters"] = source_filters
                    for field in (
                        "product_id",
                        "product_title",
                        "sku_title",
                        "sku_id",
                        "barcode",
                        "seller_item_code",
                        "price",
                        "commission",
                    ):
                        if (
                            previous.get(field) in (None, "", "—")
                            and diagnostic.get(field) not in (None, "", "—")
                        ):
                            previous[field] = diagnostic.get(field)
            if observation.missing_available:
                scan_status["missing_field_present"] = True
                scan_status[
                    "cabinet_missing_field_rows"
                    if cabinet_source
                    else "seller_missing_field_rows"
                ] += 1
            if missing_quantity_is_reportable(observation):
                row["missing"] = observation.missing
                source_hint = row.get("missing_source_hint")
                row["missing_source"] = (
                    "calculated_fbo_balance"
                    if source_hint == "calculated_fbo_balance"
                    else source
                )
                scan_status["missing_data_available"] = True
                _record_missing_source(
                    scan_status,
                    str(row["missing_source"]),
                )
            else:
                row["missing"] = 0
            if observation.defected is not None:
                row["defected"] = observation.defected
                row["defected_source"] = source
                scan_status[
                    "cabinet_defected_field_rows"
                    if cabinet_source
                    else "seller_defected_field_rows"
                ] += 1
                if not cabinet_source:
                    scan_status["defected_data_available"] = True
            else:
                row["defected"] = 0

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
            if row["missing"] and previous_missing and row["missing"] != previous_missing:
                scan_status["quantity_conflicts"] += 1
            if row["defected"] and previous_defected and row["defected"] != previous_defected:
                scan_status["quantity_conflicts"] += 1
            if row["missing"] > previous_missing:
                current["missing"] = row["missing"]
                current["missing_source"] = row.get("missing_source") or source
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
    """Do not revive provenance-free missing snapshots.

    Releases before R62 could persist calculated gaps in the same columns as
    official ``quantityMissing`` values. The table has no source column, so a
    stale value cannot be proven safe and must not re-enter a client report.
    Defect handling does not use this loss-only fallback.
    """

    del snapshot
    return []


def empty_loss_report_text(
    *,
    kind: str,
    shop_id: int,
    lang: str,
    status: Mapping[str, Any],
    unavailable_filters: list[str],
) -> str:
    uz = str(lang or "").strip().lower().startswith("uz")
    loss = kind == "loss"
    available = bool(
        status.get("missing_data_available" if loss else "defected_data_available")
    )
    missing_source = str(status.get("missing_source") or "unavailable")
    scanned = int(status.get("sku_rows_scanned") or 0)
    cabinet_scanned = int(status.get("cabinet_sku_rows_scanned") or 0)
    cabinet_error = str(status.get("cabinet_fallback_error") or "")
    manager_required = bool(status.get("cabinet_access_required"))

    if loss:
        if available:
            if missing_source == "historical_fbo_reconciliation":
                title = (
                    "✅ <b>To‘liq FBO solishtiruvi yakunlandi</b>"
                    if uz
                    else "✅ <b>Полная FBO-сверка завершена</b>"
                )
                detail = (
                    "Barcha qabul qilish, FBO/FBS savdo, qoldiq va qaytarishlar "
                    "solishtirildi. Hisoblangan yo‘qotishlar topilmadi."
                    if uz
                    else "Сопоставлены приёмки, продажи FBO/FBS, остатки и "
                    "возвраты. Расчётных потерь не найдено."
                )
            else:
                title = (
                    "✅ <b>Uzum yo‘qolgan tovarlarni tasdiqladi</b>"
                    if uz
                    else "✅ <b>Uzum подтвердил данные о потерях</b>"
                )
                detail = (
                    "Tasdiqlangan ro‘yxat bo‘sh. Faqat Uzum bergan aniq "
                    "quantityMissing qiymati ishlatildi."
                    if uz
                    else "Подтверждённый реестр пуст. Использовалось только "
                    "явное значение quantityMissing от Uzum."
                )
        elif manager_required:
            title = (
                "⚠️ <b>Aniq tekshiruv uchun menejer ulanishi kerak</b>"
                if uz
                else "⚠️ <b>Для точной проверки нужен менеджер</b>"
            )
            detail = (
                "Uzum ochiq API’si tasdiqlangan yo‘qotishlar ro‘yxatini "
                "bermadi. To‘liq ulanishni yoqing; bot hisoblagichlardan "
                "taxminiy yo‘qotish yaratmaydi."
                if uz
                else "Открытый API Uzum не передал подтверждённый реестр "
                "потерь. Включите полное подключение API + менеджер; бот не будет "
                "превращать счётчики склада в выдуманные потери."
            )
        elif cabinet_error.startswith(("cabinet_403", "cabinet_404")):
            title = (
                "⚠️ <b>Do‘konga kirish imkoni yo‘q</b>"
                if uz
                else "⚠️ <b>Нет доступа к магазину</b>"
            )
            detail = (
                "Xizmat menejeri bu do‘konga kira olmadi. Uzum Seller’da "
                "xizmat raqami aynan shu do‘konga «Menejer» sifatida "
                "qo‘shilganini tekshiring."
                if uz
                else "Служебный менеджер не получил доступ. Проверьте, что "
                "служебный номер добавлен ролью «Менеджер» именно к этому "
                "магазину, затем повторите проверку."
            )
        else:
            title = (
                "⚠️ <b>Yo‘qotishlarni aniq tekshirib bo‘lmadi</b>"
                if uz
                else "⚠️ <b>Точная проверка потерь недоступна</b>"
            )
            detail = (
                f"{scanned + cabinet_scanned} ta SKU olindi, ammo Uzum "
                "tasdiqlangan yo‘qotishlar maydonini bermadi. Joriy "
                "hisoblagichlar o‘tgan yo‘qotishlarni tiklamaydi, shuning "
                "uchun bot yolg‘on nol yoki taxminiy son ko‘rsatmaydi."
                if uz
                else f"Получено SKU: {scanned + cabinet_scanned}, но Uzum "
                "не передал подтверждённое поле потерь. Текущие счётчики "
                "не восстанавливают прошлые потери, поэтому бот не "
                "показывает ложный ноль или расчётное количество."
            )
    elif not available:
        title = (
            "⚠️ <b>Brakni tekshirib bo‘lmadi</b>"
            if uz
            else "⚠️ <b>Не удалось проверить брак</b>"
        )
        detail = (
            "Bot do‘konni keyinroq avtomatik qayta tekshiradi."
            if uz
            else "Бот автоматически проверит магазин повторно."
        )
    else:
        title = (
            "✅ <b>Brak mahsulotlar topilmadi</b>"
            if uz
            else "✅ <b>Товаров с браком не найдено</b>"
        )
        detail = (
            f"Tekshirildi: {scanned} ta SKU. Bot do‘konni avtomatik "
            "tekshirishda davom etadi."
            if uz
            else f"Проверено SKU: {scanned}. Бот продолжит проверять магазин "
            "автоматически."
        )

    notes = [
        title,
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
