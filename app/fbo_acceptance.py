from __future__ import annotations

import hashlib
import math
import os
import tempfile
from datetime import datetime, timedelta, timezone
from html import escape
from pathlib import Path
from typing import Any

from app.pdf_support import resolve_pdf_font_paths
from formatters import localized_product_title, localized_sku_title


UZT = timezone(timedelta(hours=5))


def normalize_lang(value: Any) -> str:
    return "uz" if str(value or "ru").strip().lower().startswith("uz") else "ru"


def _dt_from_db(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=timezone.utc)
        return parsed.astimezone(timezone.utc)
    except (TypeError, ValueError):
        return None


def _fmt_dt(value: Any) -> str:
    parsed = value if isinstance(value, datetime) else _dt_from_db(value)
    if not parsed:
        return "—"
    return parsed.astimezone(UZT).strftime("%d.%m.%Y %H:%M")


def _num_from_value(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        cleaned = (
            value.replace(" ", "")
            .replace("\u00a0", "")
            .replace("сум", "")
            .replace("UZS", "")
            .replace(",", ".")
        )
        try:
            return float(cleaned)
        except ValueError:
            return None
    return None


def _value_by_path(item: Any, *paths: str) -> Any:
    if not isinstance(item, dict):
        return None
    for path in paths:
        cur: Any = item
        ok = True
        for part in path.split("."):
            if isinstance(cur, dict) and part in cur:
                cur = cur.get(part)
            else:
                ok = False
                break
        if ok and cur not in (None, ""):
            return cur
    return None

def _status_text_any(value: Any) -> str:
    if isinstance(value, dict):
        return str(
            value.get("text")
            or value.get("title")
            or value.get("name")
            or value.get("value")
            or value.get("code")
            or value.get("status")
            or "—"
        )
    if value in (None, ""):
        return "—"
    return str(value)

def _date_text_any(value: Any) -> str:
    if not value:
        return "—"
    text = str(value).strip()
    parsed = _dt_from_db(text)
    if parsed:
        return _fmt_dt(parsed)
    return text[:19].replace("T", " ")

def _num_any(value: Any) -> float:
    n = _num_from_value(value)
    return float(n or 0)


def optional_number(value: Any) -> float | None:
    """Return a real numeric value without turning missing evidence into zero."""

    return _num_from_value(value)

def _fmt_qty(value: Any) -> str:
    n = _num_any(value)
    if abs(n - int(n)) < 0.00001:
        return str(int(n))
    return str(round(n, 2)).rstrip("0").rstrip(".")

def _invoice_id(item: dict[str, Any]) -> Any:
    return _value_by_path(item, "id", "invoiceId", "invoice.id")

def _invoice_number(item: dict[str, Any]) -> str:
    return str(
        _value_by_path(item, "invoiceNumber", "number", "invoice.number", "deliveryCertificate")
        or _invoice_id(item)
        or "—"
    )

def _invoice_status(item: dict[str, Any]) -> str:
    return _status_text_any(
        _value_by_path(item, "invoiceStatus", "status", "state", "invoiceStatus.value")
    )


def _short_text(value: Any, limit: int = 70) -> str:
    text = " ".join(str(value or "-").split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _distinct_sku_for_display(title: Any, sku: Any) -> str:
    title_text = " ".join(str(title or "").split())
    sku_text = " ".join(str(sku or "").split())
    if not sku_text or sku_text in {"-", "—"}:
        return ""
    return "" if title_text and title_text.casefold() == sku_text.casefold() else sku_text


def _format_money(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ") + " сум"


def _optional_qty_text(value: Any, lang: str) -> str:
    number = optional_number(value)
    if number is None:
        return "ma’lumot yo‘q" if normalize_lang(lang) == "uz" else "нет данных"
    return _fmt_qty(number)


def format_invoice_line(
    item: dict[str, Any],
    idx: int,
    *,
    lang: str = "ru",
) -> str:
    """Render an invoice header without inventing missing quantities."""

    uz = normalize_lang(lang) == "uz"
    invoice_id = _invoice_id(item)
    number = escape(_short_text(_invoice_number(item), 80))
    status = escape(_short_text(_invoice_status(item), 60))
    created = _date_text_any(_value_by_path(item, "dateCreated", "createdAt", "creationDate"))
    accepted_date = _date_text_any(
        _value_by_path(item, "dateAccepted", "acceptedAt", "acceptanceDate")
    )
    time_from = _date_text_any(_value_by_path(item, "timeSlotReservation.timeFrom", "timeFrom"))
    time_to = _date_text_any(_value_by_path(item, "timeSlotReservation.timeTo", "timeTo"))
    total_to_stock = _value_by_path(item, "totalToStock", "quantityToStock", "totalQuantity")
    total_accepted = _value_by_path(item, "totalAccepted", "quantityAccepted", "acceptedQuantity")
    full_price = optional_number(_value_by_path(item, "fullPrice", "totalPrice", "price"))

    lines = [f"{idx}. <b>{'Yukxat' if uz else 'Накладная'} №{number}</b>"]
    if invoice_id not in (None, ""):
        lines.append(f"ID: <code>{escape(str(invoice_id))}</code>")
    lines.append(f"{'Holat' if uz else 'Статус'}: <b>{status}</b>")
    if created != "—":
        lines.append(f"{'Yaratilgan' if uz else 'Создана'}: {escape(created)}")
    if time_from != "—" or time_to != "—":
        lines.append(
            f"{'Yetkazish vaqti' if uz else 'Окно поставки'}: "
            f"{escape(time_from)} — {escape(time_to)}"
        )
    if accepted_date != "—":
        lines.append(f"{'Qabul qilingan' if uz else 'Принята'}: {escape(accepted_date)}")
    if total_to_stock is not None or total_accepted is not None:
        planned_text = _optional_qty_text(total_to_stock, lang)
        accepted_text = _optional_qty_text(total_accepted, lang)
        lines.append(
            (
                f"Yetkaziladi: <b>{planned_text}</b> dona | "
                f"Qabul qilindi: <b>{accepted_text}</b> dona"
                if uz
                else f"К поставке: <b>{planned_text}</b> шт. | "
                f"Принято: <b>{accepted_text}</b> шт."
            )
        )
    if full_price is not None:
        lines.append(f"{'Summa' if uz else 'Сумма'}: <b>{_format_money(full_price)}</b>")
    return "\n".join(lines)


def format_invoice_product_line(
    item: dict[str, Any],
    idx: int,
    *,
    lang: str = "ru",
) -> str:
    """Render one invoice product and calculate a difference only from known values."""

    product_text = localized_product_title(item, lang, default="—")
    sku_title = localized_sku_title(item, lang, default="")
    title = escape(_short_text(product_text, 90))
    distinct_sku = _distinct_sku_for_display(product_text, sku_title)
    sku_text = escape(_short_text(distinct_sku, 90)) if distinct_sku else ""
    item_id = _value_by_path(item, "id", "skuId", "productId")
    to_stock = _value_by_path(item, "quantityToStock", "toStock", "quantity")
    accepted = _value_by_path(item, "quantityAccepted", "accepted", "acceptedQuantity")
    purchase_price = optional_number(_value_by_path(item, "purchasePrice"))
    to_stock_number = optional_number(to_stock)
    accepted_number = optional_number(accepted)
    diff = (
        to_stock_number - accepted_number
        if to_stock_number is not None and accepted_number is not None
        else None
    )

    uz = normalize_lang(lang) == "uz"
    lines = [f"{idx}. <b>{title}</b>"]
    if item_id not in (None, ""):
        lines.append(f"ID/SKU: <code>{escape(str(item_id))}</code>")
    if sku_text:
        lines.append(f"SKU: {sku_text}")
    lines.append(
        (
            f"Yuk xatida: <b>{_optional_qty_text(to_stock, lang)}</b> dona | "
            f"Qabul qilindi: <b>{_optional_qty_text(accepted, lang)}</b> dona"
            if uz
            else f"По накладной: <b>{_optional_qty_text(to_stock, lang)}</b> шт. | "
            f"Принято: <b>{_optional_qty_text(accepted, lang)}</b> шт."
        )
    )
    if diff is not None and abs(diff) > 0.00001:
        sign = "−" if diff > 0 else "+"
        lines.append(
            f"{'Farq' if uz else 'Расхождение'}: "
            f"<b>{sign}{_fmt_qty(abs(diff))}</b> {'dona' if uz else 'шт.'}"
        )
    if purchase_price is not None:
        lines.append(
            f"{'Xarid narxi' if uz else 'Закупочная цена'}: "
            f"<b>{_format_money(purchase_price)}</b>"
        )

    sku_list = _value_by_path(item, "skuForInvoiceDtoList", "skuList", "skus")
    if isinstance(sku_list, list) and sku_list:
        sku_lines: list[str] = []
        for sku in sku_list[:3]:
            if not isinstance(sku, dict):
                continue
            sku_name = escape(_short_text(localized_sku_title(sku, lang, default="SKU"), 60))
            sku_to = _value_by_path(sku, "quantityToStock", "quantity", "toStock")
            sku_acc = _value_by_path(sku, "quantityAccepted", "accepted", "acceptedQuantity")
            sku_lines.append(
                f"• {sku_name}: {_optional_qty_text(sku_to, lang)} / "
                f"{'qabul qilindi' if uz else 'принято'} {_optional_qty_text(sku_acc, lang)}"
            )
        if sku_lines:
            if len(sku_list) > 3:
                sku_lines.append(f"• {'yana' if uz else 'ещё'} {len(sku_list) - 3} SKU")
            lines.append(("Ichida:\n" if uz else "Внутри:\n") + "\n".join(sku_lines))
    return "\n".join(lines)


def invoice_product_totals(
    products: list[dict[str, Any]],
) -> dict[str, float | bool | None]:
    """Aggregate only complete invoice evidence; unknown fields stay unknown."""

    planned = [
        optional_number(_value_by_path(item, "quantityToStock", "toStock", "quantity"))
        for item in products
    ]
    accepted = [
        optional_number(
            _value_by_path(item, "quantityAccepted", "accepted", "acceptedQuantity")
        )
        for item in products
    ]
    prices = [optional_number(_value_by_path(item, "purchasePrice")) for item in products]
    planned_total = sum(value for value in planned if value is not None) if all(
        value is not None for value in planned
    ) else None
    accepted_total = sum(value for value in accepted if value is not None) if all(
        value is not None for value in accepted
    ) else None
    purchase_total = sum(
        float(price) * float(quantity)
        for price, quantity in zip(prices, planned)
        if price is not None and quantity is not None
    ) if all(value is not None for value in prices + planned) else None
    return {
        "planned": planned_total,
        "accepted": accepted_total,
        "difference": (
            planned_total - accepted_total
            if planned_total is not None and accepted_total is not None
            else None
        ),
        "purchase": purchase_total,
        "has_missing": any(value is None for value in planned + accepted + prices),
    }

def _fbo_first_value(item: dict[str, Any], paths: tuple[str, ...]) -> tuple[Any, bool]:
    for path in paths:
        value = _value_by_path(item, path)
        if value not in (None, ""):
            return value, True
    return None, False

def _fbo_invoice_watch_key(invoice: dict[str, Any]) -> str:
    invoice_id = _invoice_id(invoice)
    if invoice_id not in (None, ""):
        return f"id:{invoice_id}"
    raw = "|".join(
        str(value or "")
        for value in (
            _invoice_number(invoice),
            _value_by_path(invoice, "dateCreated", "createdAt", "creationDate"),
            _value_by_path(invoice, "totalToStock", "quantityToStock", "totalQuantity"),
        )
    )
    return "hash:" + hashlib.sha1(
        raw.encode("utf-8"),
        usedforsecurity=False,
    ).hexdigest()[:20]

def _fbo_invoice_from_watch_state(
    state: dict[str, Any],
) -> dict[str, Any] | None:
    invoice_id = str(state.get("invoice_id") or "").strip()
    if not invoice_id:
        return None
    invoice: dict[str, Any] = {
        "id": invoice_id,
        "invoiceNumber": str(
            state.get("invoice_number") or invoice_id
        ),
        "status": str(state.get("status") or "ACCEPTED"),
    }
    planned = max(0.0, float(state.get("planned_qty") or 0))
    accepted = max(0.0, float(state.get("accepted_qty") or 0))
    if planned > 0:
        invoice["totalToStock"] = planned
    # A stored zero may be the stale value that caused the pending state.
    # Only restore a positive accepted total as known evidence.
    if accepted > 0:
        invoice["totalAccepted"] = accepted
    return invoice

def _fbo_invoice_quantities(
    invoice: dict[str, Any],
) -> tuple[float, float, bool, bool]:
    planned_value, planned_known = _fbo_first_value(
        invoice,
        ("totalToStock", "quantityToStock", "totalQuantity", "plannedQuantity"),
    )
    accepted_value, accepted_known = _fbo_first_value(
        invoice,
        ("totalAccepted", "quantityAccepted", "acceptedQuantity"),
    )
    return (
        max(0.0, _num_any(planned_value)),
        max(0.0, _num_any(accepted_value)),
        planned_known,
        accepted_known,
    )

def fbo_invoice_acceptance_is_terminal(invoice: dict[str, Any]) -> bool:
    accepted_date = _value_by_path(invoice, "dateAccepted", "acceptedAt", "acceptanceDate")
    if accepted_date not in (None, ""):
        return True
    status = _invoice_status(invoice).strip().upper()
    if not status or status == "—":
        return False
    if any(token in status for token in ("CANCEL", "ОТМЕН", "BEKOR")):
        return False
    return any(
        token in status
        for token in (
            "ACCEPTED",
            "PARTIALLY_ACCEPTED",
            "COMPLETED",
            "FINISHED",
            "CLOSED",
            "RECEIVED",
            "ПРИНЯТ",
            "ЗАВЕРШ",
            "ПОЛУЧЕН",
            "QABUL",
            "YAKUN",
        )
    )

def _fbo_acceptance_items(products: list[dict[str, Any]]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for product in products:
        nested = _value_by_path(product, "skuForInvoiceDtoList", "skuList", "skus")
        sources: list[tuple[dict[str, Any], dict[str, Any]]] = []
        if isinstance(nested, list) and nested:
            for sku in nested:
                if isinstance(sku, dict):
                    merged = dict(product)
                    merged.update(sku)
                    qty_source = merged if len(nested) == 1 else sku
                    sources.append((merged, qty_source))
        else:
            sources.append((product, product))

        for source, qty_source in sources:
            planned_value, planned_known = _fbo_first_value(
                qty_source,
                ("quantityToStock", "toStock", "quantity", "plannedQuantity", "totalToStock"),
            )
            accepted_value, accepted_known = _fbo_first_value(
                qty_source,
                ("quantityAccepted", "accepted", "acceptedQuantity", "totalAccepted"),
            )
            defected_value, _ = _fbo_first_value(
                qty_source,
                (
                    "quantityDefected",
                    "defectedQuantity",
                    "defectiveQuantity",
                    "damagedQuantity",
                ),
            )
            rejected_value, _ = _fbo_first_value(
                qty_source,
                (
                    "quantityNotAccepted",
                    "notAcceptedQuantity",
                    "quantityRejected",
                    "rejectedQuantity",
                    "rejectQuantity",
                ),
            )
            missing_value, _ = _fbo_first_value(
                qty_source,
                ("quantityMissing", "missingQuantity", "shortageQuantity"),
            )
            planned = max(0.0, _num_any(planned_value))
            accepted = max(0.0, _num_any(accepted_value))
            defected = max(0.0, _num_any(defected_value))
            explicit_rejected = max(
                max(0.0, _num_any(rejected_value)),
                max(0.0, _num_any(missing_value)),
                defected,
            )
            # An explicit rejected/damaged counter proves only that problem
            # quantity. It does not prove the accepted remainder.
            difference = max(0.0, planned - accepted) if accepted_known else 0.0
            not_accepted = max(difference, explicit_rejected)
            # The merged SKU object may contain its own generic ``title``.
            # Prefer Uzum's documented product name and only use the parent
            # product-card title as a compatibility fallback.
            title = str(
                _value_by_path(source, "productTitle")
                or _value_by_path(product, "productTitle", "title", "product.name", "name")
                or "Без названия"
            )
            sku = str(
                _value_by_path(
                    source,
                    "skuId",
                    "sku.id",
                    "skuTitle",
                    "skuName",
                    "sellerItemCode",
                    "barcode",
                )
                or "—"
            )
            barcode = str(_value_by_path(source, "barcode", "sku.barcode") or "")
            reason_value = _value_by_path(
                source,
                "defectReason",
                "rejectionReason",
                "rejectReason",
                "reason",
                "comment",
                "status",
            )
            reason = _status_text_any(reason_value) if isinstance(reason_value, dict) else str(reason_value or "")
            if planned <= 0 and accepted <= 0 and not_accepted <= 0:
                continue
            rows.append({
                "title": title,
                "sku": sku,
                "barcode": barcode,
                "planned_qty": planned,
                "planned_known": planned_known,
                "accepted_qty": accepted,
                "accepted_known": accepted_known,
                "not_accepted_qty": not_accepted,
                "explicit_problem_qty": explicit_rejected,
                "defected_qty": defected,
                "reason": reason,
            })
    rows.sort(
        key=lambda item: (
            -float(item.get("not_accepted_qty") or 0),
            str(item.get("title") or ""),
        )
    )
    return rows

def summarize_fbo_acceptance(
    invoice: dict[str, Any],
    products: list[dict[str, Any]],
    *,
    shop_id: int,
) -> dict[str, Any]:
    items = _fbo_acceptance_items(products)
    (
        invoice_planned,
        invoice_accepted,
        invoice_planned_known,
        invoice_accepted_known,
    ) = _fbo_invoice_quantities(invoice)
    product_planned = sum(float(item.get("planned_qty") or 0) for item in items)
    product_planned_known = bool(items) and all(
        item.get("planned_known") for item in items
    )
    product_coverage_complete = bool(
        product_planned_known
        and (
            not invoice_planned_known
            or math.isclose(
                product_planned,
                invoice_planned,
                rel_tol=0.0,
                abs_tol=0.00001,
            )
        )
    )
    product_acceptance_complete = bool(
        product_coverage_complete
        and all(item.get("accepted_known") for item in items)
    )
    product_accepted = sum(
        float(item.get("accepted_qty") or 0) for item in items
    )
    product_not_accepted = sum(float(item.get("not_accepted_qty") or 0) for item in items)
    product_explicit_problem = sum(float(item.get("explicit_problem_qty") or 0) for item in items)
    product_defected = sum(float(item.get("defected_qty") or 0) for item in items)

    invoice_problem_value, invoice_problem_known = _fbo_first_value(
        invoice,
        (
            "totalNotAccepted",
            "quantityNotAccepted",
            "totalRejected",
            "rejectedQuantity",
            "totalDefected",
            "quantityDefected",
        ),
    )
    invoice_problem = max(0.0, _num_any(invoice_problem_value))
    # Invoice-list totals and invoice-product details are updated by Uzum at
    # different moments. A product total may override a stale aggregate only
    # after the product rows prove full invoice coverage. Otherwise a partial
    # product response must never look like an exact acceptance discrepancy.
    planned = (
        invoice_planned
        if invoice_planned_known
        else product_planned
        if product_coverage_complete
        else 0.0
    )
    planned_known = bool(invoice_planned_known or product_coverage_complete)
    accepted_known = bool(
        invoice_accepted_known or product_acceptance_complete
    )
    accepted = max(
        invoice_accepted if invoice_accepted_known else 0.0,
        product_accepted if product_acceptance_complete else 0.0,
    )
    quantities_consistent = bool(
        planned_known
        and planned > 0
        and accepted_known
        and accepted <= planned + 0.00001
    )
    difference = (
        max(0.0, planned - accepted) if quantities_consistent else 0.0
    )
    # A stale per-SKU zero is not explicit evidence of a rejected/defective
    # item.  Only documented problem counters may override a newer accepted
    # total.  The aggregate difference is still reported when it is non-zero.
    exact_product_problem = (
        product_explicit_problem if product_coverage_complete else 0.0
    )
    not_accepted = max(
        difference,
        exact_product_problem,
        invoice_problem if invoice_problem_known else 0.0,
    )
    zero_without_evidence = bool(
        quantities_consistent
        and accepted <= 0
        and (not invoice_problem_known or invoice_problem <= 0)
        and exact_product_problem <= 0
        and not any(str(item.get("reason") or "").strip() for item in items)
    )
    problem_items = [
        item
        for item in items
        if float(item.get("explicit_problem_qty") or 0) > 0
        or (
            not zero_without_evidence
            and float(item.get("not_accepted_qty") or 0) > 0
        )
    ]
    details_complete = bool(
        product_coverage_complete
        and (not_accepted <= 0 or bool(problem_items))
    )
    if not_accepted > 0 and not problem_items:
        problem_items = [{
            "title": "Итого по накладной",
            "sku": "—",
            "barcode": "",
            "planned_qty": planned,
            "accepted_qty": accepted,
            "accepted_known": accepted_known,
            "not_accepted_qty": not_accepted,
            "defected_qty": invoice_problem,
            "reason": "Uzum API не передал разбивку расхождения по SKU",
        }]

    outcome = (
        "unknown"
        if not quantities_consistent or zero_without_evidence
        else "discrepancy"
        if not_accepted > 0
        else "success"
        if planned > 0 and accepted_known
        else "unknown"
    )
    acceptance_rate = (
        accepted / planned * 100.0
        if quantities_consistent
        else None
    )
    return {
        "shop_id": int(shop_id),
        "invoice_id": str(_invoice_id(invoice) or ""),
        "invoice_number": _invoice_number(invoice),
        "status": _invoice_status(invoice),
        "accepted_date": _date_text_any(
            _value_by_path(invoice, "dateAccepted", "acceptedAt", "acceptanceDate")
        ),
        "planned_qty": planned,
        "planned_known": planned_known,
        "accepted_qty": accepted,
        "accepted_known": accepted_known,
        "not_accepted_qty": not_accepted,
        "defected_qty": product_defected if product_defected > 0 else invoice_problem,
        "positions": len(items),
        "product_details_complete": product_coverage_complete,
        "quantities_consistent": quantities_consistent,
        "items": items,
        "problem_items": problem_items,
        "details_complete": details_complete,
        "zero_without_evidence": zero_without_evidence,
        "product_reported_not_accepted_qty": product_not_accepted,
        "acceptance_rate": acceptance_rate,
        "outcome": outcome,
    }

def build_fbo_acceptance_notification(summary: dict[str, Any], *, lang: str = "ru") -> str:
    uz = normalize_lang(lang) == "uz"
    outcome = str(summary.get("outcome") or "unknown")
    reconciled_after_pending = bool(summary.get("reconciled_after_pending"))
    shop_id = int(summary.get("shop_id") or 0)
    number = escape(str(summary.get("invoice_number") or summary.get("invoice_id") or "—"))
    planned = _fmt_qty(summary.get("planned_qty"))
    accepted_known = bool(summary.get("accepted_known"))
    accepted = (
        _fmt_qty(summary.get("accepted_qty"))
        if accepted_known
        else ("mavjud emas" if uz else "недоступно")
    )
    rejected = _fmt_qty(summary.get("not_accepted_qty"))
    positions = int(summary.get("positions") or 0)
    accepted_date = escape(str(summary.get("accepted_date") or "—"))
    rate_value = summary.get("acceptance_rate")
    rate = (
        f"{float(rate_value):.1f}%"
        if rate_value is not None
        else ("mavjud emas" if uz else "недоступно")
    )
    positions_complete = bool(summary.get("product_details_complete"))
    positions_uz = (
        f"📦 SKU pozitsiyalari: <b>{positions}</b>\n"
        if positions > 0 and positions_complete
        else "📦 Tarkib: <b>Uzum API to‘liqligini tasdiqlamadi</b>\n"
    )
    positions_ru = (
        f"📦 SKU-позиций: <b>{positions}</b>\n"
        if positions > 0 and positions_complete
        else "📦 Состав: <b>Uzum API не подтвердил полноту детализации</b>\n"
    )
    followup_uz = (
        "\n\n🔄 Bu Uzum ma’lumotlari yangilangandan keyingi aniq natija."
        if reconciled_after_pending
        else ""
    )
    followup_ru = (
        "\n\n🔄 Это точный итог после обновления данных Uzum."
        if reconciled_after_pending
        else ""
    )

    if uz and outcome == "success":
        return (
            "✅ <b>FBO yetkazib berish to‘liq qabul qilindi</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"📄 Yuk xati: <b>№{number}</b>\n"
            f"{positions_uz}"
            f"🚚 Yetkazildi: <b>{planned} dona</b>\n"
            f"✅ Qabul qilindi: <b>{accepted} dona</b>\n"
            f"📊 Qabul darajasi: <b>{rate}</b>\n"
            f"🕒 Yakunlandi: {accepted_date}\n\n"
            "Barcha tovarlar farq va yaroqsiz holatsiz qabul qilindi."
            + followup_uz
        )
    if uz and outcome == "discrepancy":
        details = "" if summary.get("details_complete") else "\n⚠️ Uzum SKU bo‘yicha to‘liq tafsilotni bermadi."
        return (
            "⚠️ <b>FBO qabuli farq bilan yakunlandi</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"📄 Yuk xati: <b>№{number}</b>\n"
            f"🚚 Yetkazildi: <b>{planned} dona</b>\n"
            f"✅ Qabul qilindi: <b>{accepted} dona</b>\n"
            f"🧪 Qabul qilinmadi / yaroqsiz: <b>{rejected} dona</b>\n"
            f"📊 Qabul darajasi: <b>{rate}</b>\n\n"
            "📎 Muammoli tovarlar PDF faylda ko‘rsatilgan."
            + details
            + followup_uz
        )
    if uz:
        return (
            "ℹ️ <b>FBO qabuli yakunlandi, natija aniqlashtirilmoqda</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"📄 Yuk xati: <b>№{number}</b>\n"
            f"📌 Status: <b>{escape(str(summary.get('status') or '—'))}</b>\n\n"
            "Uzum hozircha yakuniy miqdorlarni bermadi. Bot ma’lumotlarni "
            "har soatda avtomatik tekshiradi va aniq natijani alohida yuboradi.\n\n"
            "Hech narsa qilish shart emas."
        )

    if outcome == "success":
        return (
            "✅ <b>Поставка FBO принята полностью</b>\n\n"
            f"🏪 Магазин: <code>{shop_id}</code>\n"
            f"📄 Накладная: <b>№{number}</b>\n"
            f"{positions_ru}"
            f"🚚 Передано: <b>{planned} шт.</b>\n"
            f"✅ Принято: <b>{accepted} шт.</b>\n"
            f"📊 Приёмка: <b>{rate}</b>\n"
            f"🕒 Завершено: {accepted_date}\n\n"
            "Все товары приняты без расхождений и брака."
            + followup_ru
        )
    if outcome == "discrepancy":
        details = "" if summary.get("details_complete") else "\n⚠️ Uzum не передал полную разбивку расхождения по SKU."
        return (
            "⚠️ <b>Приёмка FBO завершена с расхождениями</b>\n\n"
            f"🏪 Магазин: <code>{shop_id}</code>\n"
            f"📄 Накладная: <b>№{number}</b>\n"
            f"🚚 Передано: <b>{planned} шт.</b>\n"
            f"✅ Принято: <b>{accepted} шт.</b>\n"
            f"🧪 Не принято / брак: <b>{rejected} шт.</b>\n"
            f"📊 Приёмка: <b>{rate}</b>\n\n"
            "📎 Список проблемных товаров приложен в PDF."
            + details
            + followup_ru
        )
    return (
        "ℹ️ <b>Приёмка FBO завершена, итог уточняется</b>\n\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"📄 Накладная: <b>№{number}</b>\n"
        f"📌 Статус: <b>{escape(str(summary.get('status') or '—'))}</b>\n\n"
        "Uzum пока не передал итоговые количества. Бот будет автоматически "
        "проверять данные раз в час и отдельно пришлёт точный результат.\n\n"
        "Ничего делать не нужно."
    )

def _fbo_pdf_font_paths() -> tuple[Path, Path]:
    return resolve_pdf_font_paths(
        os.getenv("PDF_FONT_PATH", ""),
        app_dir=Path(__file__).resolve().parents[1],
    )

def build_fbo_acceptance_pdf(
    summary: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "ru",
) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    regular_path, bold_path = _fbo_pdf_font_paths()
    if "UzumReport" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("UzumReport", str(regular_path)))
    if "UzumReportBold" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("UzumReportBold", str(bold_path)))

    if output is None:
        with tempfile.NamedTemporaryFile(prefix="fbo_acceptance_", suffix=".pdf", delete=False) as tmp:
            output_path = Path(tmp.name)
    else:
        output_path = Path(output)
        output_path.parent.mkdir(parents=True, exist_ok=True)

    uz = normalize_lang(lang) == "uz"
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "FboTitle",
        parent=styles["Title"],
        fontName="UzumReportBold",
        fontSize=18,
        leading=22,
        textColor=colors.HexColor("#17365D"),
        alignment=TA_LEFT,
        spaceAfter=8,
    )
    subtitle_style = ParagraphStyle(
        "FboSubtitle",
        parent=styles["BodyText"],
        fontName="UzumReport",
        fontSize=9,
        leading=12,
        textColor=colors.HexColor("#52657A"),
    )
    cell_style = ParagraphStyle(
        "FboCell",
        parent=styles["BodyText"],
        fontName="UzumReport",
        fontSize=8,
        leading=10,
        alignment=TA_LEFT,
    )
    cell_center = ParagraphStyle(
        "FboCellCenter",
        parent=cell_style,
        alignment=TA_CENTER,
    )
    header_style = ParagraphStyle(
        "FboHeader",
        parent=cell_center,
        fontName="UzumReportBold",
        textColor=colors.white,
    )

    invoice_number = escape(str(summary.get("invoice_number") or summary.get("invoice_id") or "—"))
    title = "FBO qabulidagi farqlar" if uz else "Расхождения при приёмке FBO"
    subtitle = (
        f"Do‘kon {int(summary.get('shop_id') or 0)} | Yuk xati №{invoice_number} | "
        f"Yaratildi {datetime.now(UZT).strftime('%d.%m.%Y %H:%M')}"
        if uz
        else f"Магазин {int(summary.get('shop_id') or 0)} | Накладная №{invoice_number} | "
        f"Сформировано {datetime.now(UZT).strftime('%d.%m.%Y %H:%M')}"
    )
    story: list[Any] = [Paragraph(title, title_style), Paragraph(subtitle, subtitle_style), Spacer(1, 5 * mm)]

    summary_data = [
        [
            Paragraph("Yetkazildi" if uz else "Передано", header_style),
            Paragraph("Qabul qilindi" if uz else "Принято", header_style),
            Paragraph("Qabul qilinmadi" if uz else "Не принято", header_style),
            Paragraph("Qabul foizi" if uz else "Процент приёмки", header_style),
        ],
        [
            Paragraph(_fmt_qty(summary.get("planned_qty")), cell_center),
            Paragraph(
                _fmt_qty(summary.get("accepted_qty"))
                if summary.get("accepted_known")
                else "—",
                cell_center,
            ),
            Paragraph(_fmt_qty(summary.get("not_accepted_qty")), cell_center),
            Paragraph(
                f"{float(summary['acceptance_rate']):.1f}%"
                if summary.get("acceptance_rate") is not None
                else "—",
                cell_center,
            ),
        ],
    ]
    summary_table = Table(summary_data, colWidths=[46 * mm] * 4, repeatRows=1)
    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#EEF4FA")),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#B7C9DD")),
        ("INNERGRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#B7C9DD")),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.extend([summary_table, Spacer(1, 6 * mm)])

    headers = (
        ("№", "Tovar", "SKU / shtrix", "Yetkazildi", "Qabul", "Qabul qilinmadi", "Yaroqsiz", "Sabab / status")
        if uz
        else ("№", "Товар", "SKU / штрихкод", "Передано", "Принято", "Не принято", "Брак", "Причина / статус")
    )
    table_data: list[list[Any]] = [[Paragraph(value, header_style) for value in headers]]
    for index, item in enumerate(list(summary.get("problem_items") or []), start=1):
        sku_text = str(item.get("sku") or "—")
        if item.get("barcode") and str(item.get("barcode")) not in sku_text:
            sku_text += f"\n{item['barcode']}"
        reason = str(item.get("reason") or ("API sababni ko‘rsatmadi" if uz else "Причина не указана API"))
        table_data.append([
            Paragraph(str(index), cell_center),
            Paragraph(escape(str(item.get("title") or "—")), cell_style),
            Paragraph(escape(sku_text).replace("\n", "<br/>"), cell_style),
            Paragraph(_fmt_qty(item.get("planned_qty")), cell_center),
            Paragraph(
                _fmt_qty(item.get("accepted_qty"))
                if item.get("accepted_known")
                else "—",
                cell_center,
            ),
            Paragraph(_fmt_qty(item.get("not_accepted_qty")), cell_center),
            Paragraph(_fmt_qty(item.get("defected_qty")), cell_center),
            Paragraph(escape(reason), cell_style),
        ])
    detail_table = Table(
        table_data,
        colWidths=[10 * mm, 62 * mm, 34 * mm, 21 * mm, 21 * mm, 25 * mm, 19 * mm, 55 * mm],
        repeatRows=1,
        hAlign="LEFT",
    )
    detail_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#AABBCD")),
        ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CAD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(detail_table)
    if not summary.get("details_complete"):
        note = (
            "Eslatma: Uzum API farqni SKU bo‘yicha to‘liq bermadi; umumiy ko‘rsatkich ko‘rsatildi."
            if uz
            else "Примечание: Uzum API не передал полную разбивку расхождения по SKU; показан общий итог."
        )
        story.extend([Spacer(1, 4 * mm), Paragraph(note, subtitle_style)])

    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=landscape(A4),
        rightMargin=10 * mm,
        leftMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=13 * mm,
        title=title,
        author="Uzum Seller Assistant",
    )

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont("UzumReport", 8)
        canvas.setFillColor(colors.HexColor("#6B7C8F"))
        page_text = f"Sahifa {document.page}" if uz else f"Страница {document.page}"
        canvas.drawRightString(landscape(A4)[0] - 10 * mm, 6 * mm, page_text)
        canvas.drawString(10 * mm, 6 * mm, "Uzum Seller Assistant")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return output_path
