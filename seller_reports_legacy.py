from __future__ import annotations

import math
import tempfile
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_FLOOR, ROUND_HALF_UP
from html import escape as xml_escape
from pathlib import Path
from typing import Any, Iterable
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.pdf_support import resolve_pdf_font_paths
from app.security import excel_safe_data
from app.stock_availability import (
    stock_availability_label,
    stock_physical_quantity,
    stock_sellable_quantity,
)


NAVY = "4F4F4F"
PURPLE = "5B6065"
BLUE = "5B6065"
PALE_BLUE = "F2F2F2"
PALE_GRAY = "F2F2F2"
GREEN = "4F4F4F"
RED = "4F4F4F"
WHITE = "FFFFFF"
GRID = Side(style="thin", color="D9E2EA")
UZT = ZoneInfo("Asia/Tashkent")


def _num(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def _money(value: Any) -> str:
    number = _num(value)
    return "—" if number is None else f"{number:,.0f}".replace(",", " ")


def _signed_money(value: Any, sign: str) -> str:
    number = max(0.0, float(_num(value) or 0))
    return _money(0) if number <= 0 else f"{sign} {_money(number)}"


def _qty(value: Any) -> int:
    number = _num(value)
    return max(0, int(number or 0))


def _clean(value: Any) -> str:
    return " ".join(str(value or "").split())


def _identifier(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        number = float(value)
        if math.isfinite(number) and number.is_integer():
            return str(int(number))
    text = _clean(value)
    if text.endswith(".0"):
        try:
            number = float(text)
            if number.is_integer():
                return str(int(number))
        except ValueError:
            pass
    return text


def _date_label(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return _clean(value) or "—"


def _resolve_output(output: str | Path | None, prefix: str, suffix: str) -> Path:
    if output is None:
        handle = tempfile.NamedTemporaryFile(prefix=prefix, suffix=suffix, delete=False)
        handle.close()
        return Path(handle.name)
    path = Path(output)
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def prepare_stock_product_rows(
    stock_rows: Iterable[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Aggregate SKU-level stock into seller-facing product rows.

    Uzum returns current stock per SKU (for example, one row per size or
    colour).  The stock screen is easier to understand when those variants are
    grouped under the product card name while the quantities remain exact.
    """

    products: dict[str, dict[str, Any]] = {}
    for index, source in enumerate(stock_rows):
        if not isinstance(source, dict):
            continue

        product_id = _identifier(source.get("product_id") or source.get("productId"))
        product_title = _clean(
            source.get("product_title")
            or source.get("productTitle")
        )
        if not product_title or product_title in {"-", "—"}:
            product_title = "—"

        group_key = (
            f"product:{product_id}"
            if product_id
            else f"title:{product_title.casefold()}"
            if product_title != "—"
            else f"row:{index}"
        )
        entry = products.setdefault(
            group_key,
            {
                "product_id": product_id,
                "title": product_title,
                "variant_count": 0,
                "fbo": 0.0,
                "fbs": 0.0,
                "total": 0.0,
                "sellable_fbo": 0.0,
                "sellable_fbs": 0.0,
                "sellable_total": 0.0,
                "unavailable_fbo": 0.0,
                "unavailable_fbs": 0.0,
                "unavailable_total": 0.0,
                "price_min": None,
                "price_max": None,
                "_variants": set(),
                "_availability_states": set(),
            },
        )

        variant_value = (
            source.get("sku_id")
            or source.get("barcode")
            or source.get("seller_item_code")
            or source.get("sku_full_title")
            or source.get("sku_title")
            or f"row:{index}"
        )
        variant_key = _clean(variant_value).casefold() or f"row:{index}"
        variants = entry["_variants"]
        if variant_key in variants:
            # ``load_sku_rows`` normally removes these duplicates already.
            # Keeping this guard here makes standalone report generation safe.
            continue
        variants.add(variant_key)

        fbo_value = _num(source.get("physical_fbo"))
        if fbo_value is None:
            fbo_value = _num(source.get("fbo"))
        fbs_value = _num(source.get("physical_fbs"))
        if fbs_value is None:
            fbs_value = _num(source.get("fbs"))
        fbo = stock_physical_quantity(source, "fbo")
        fbs = stock_physical_quantity(source, "fbs")
        if fbo_value is None and fbs_value is None:
            total = stock_physical_quantity(source, "total")
        else:
            total = fbo + fbs
        has_availability_contract = any(
            key in source
            for key in (
                "availability_state",
                "sale_eligible",
                "sellable_total",
            )
        )
        if has_availability_contract:
            sellable_fbo = stock_sellable_quantity(source, "fbo")
            sellable_fbs = stock_sellable_quantity(source, "fbs")
            sellable_total = stock_sellable_quantity(source, "total")
            availability_state = str(
                source.get("availability_state") or "unknown"
            )
        else:
            # Compatibility for standalone report callers that predate the
            # availability contract: their totals were already sellable.
            sellable_fbo = fbo
            sellable_fbs = fbs
            sellable_total = total
            availability_state = "sellable"

        entry["fbo"] = float(entry["fbo"]) + fbo
        entry["fbs"] = float(entry["fbs"]) + fbs
        entry["total"] = float(entry["total"]) + total
        entry["sellable_fbo"] = float(entry["sellable_fbo"]) + sellable_fbo
        entry["sellable_fbs"] = float(entry["sellable_fbs"]) + sellable_fbs
        entry["sellable_total"] = float(entry["sellable_total"]) + sellable_total
        entry["unavailable_fbo"] = float(entry["unavailable_fbo"]) + max(
            0.0,
            fbo - sellable_fbo,
        )
        entry["unavailable_fbs"] = float(entry["unavailable_fbs"]) + max(
            0.0,
            fbs - sellable_fbs,
        )
        entry["unavailable_total"] = float(entry["unavailable_total"]) + max(
            0.0,
            total - sellable_total,
        )
        entry["_availability_states"].add(availability_state)

        price = _num(source.get("price"))
        if price is not None and price > 0:
            current_min = _num(entry.get("price_min"))
            current_max = _num(entry.get("price_max"))
            entry["price_min"] = price if current_min is None else min(current_min, price)
            entry["price_max"] = price if current_max is None else max(current_max, price)

    result: list[dict[str, Any]] = []
    for entry in products.values():
        variants = entry.pop("_variants")
        states = entry.pop("_availability_states")
        entry["variant_count"] = len(variants)
        entry["availability_states"] = sorted(states)
        entry["availability_state"] = (
            "sellable"
            if states == {"sellable"}
            else "mixed"
            if "sellable" in states
            else next(
                (
                    state
                    for state in (
                        "blocked",
                        "archived",
                        "moderation",
                        "inactive",
                        "unknown",
                    )
                    if state in states
                ),
                "unknown",
            )
        )
        result.append(entry)
    result.sort(
        key=lambda item: (
            0 if float(item.get("unavailable_total") or 0.0) > 0 else 1,
            -float(item.get("unavailable_total") or 0.0),
            -float(item.get("sellable_total") or 0.0),
            str(item.get("title") or "").casefold(),
        )
    )
    return result


def prepare_compensation_rows(
    stock_rows: Iterable[dict[str, Any]],
    *,
    kind: str,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Build claim rows from official values or a complete FBO history ledger.

    Compensation is calculated as the current product value less the exact
    marketplace commission.  We calculate it only when both the sale price and
    exact SKU commission are present.  A commission range is never guessed.
    """

    normalized_kind = str(kind).strip().lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    quantity_field = "missing" if normalized_kind == "loss" else "defected"
    rows: list[dict[str, Any]] = []
    missing_compensation = 0
    total_qty = 0
    total_value = 0

    for source in stock_rows:
        if normalized_kind == "loss" and source.get("claim_eligible") is False:
            continue
        historical_loss = bool(
            normalized_kind == "loss"
            and source.get("evidence_level") == "historical_fbo_reconciliation"
            and source.get("data_source") == "historical_fbo_reconciliation"
            and source.get("claim_eligible") is True
            and source.get("reconciliation_complete") is True
        )
        if historical_loss:
            accepted = _qty(source.get("accepted"))
            accounted = _qty(source.get("accounted"))
            gap = _qty(source.get("gap"))
            component_fields = (
                "fbo_sold",
                "current_stock",
                "seller_returns",
                "buyer_returns_in_transit",
                "compensated",
            )
            components_present = all(
                field in source and source.get(field) is not None
                for field in component_fields
            )
            if (
                accepted <= 0
                or gap <= 0
                or accounted > accepted
                or accepted - accounted != gap
                or gap != _qty(source.get("missing"))
                or not components_present
                or sum(_qty(source.get(field)) for field in component_fields)
                != accounted
            ):
                continue
        if not historical_loss and (
            (source.get("confirmed_loss") is False
             and not (normalized_kind == "damage" and source.get("unverified_movement") is True))
            or source.get("evidence_level") == "calculated_fbo_balance"
            or source.get("data_source") == "seller_openapi_stock_balance"
        ):
            # The current-counter balance remains investigation-only.  A
            # historical row is admitted only after every ledger input passed
            # the completeness and unique-SKU checks above.
            continue
        qty = _qty(source.get(quantity_field))
        if qty <= 0:
            continue
        price = _num(source.get("price"))
        commission = _num(source.get("commission"))
        if source.get("_history_net_price") is True:
            price = _num(source.get("sale_price"))
            if commission is not None and 0 < commission <= 1:
                commission = float(Decimal(str(commission)) * 100)
        compensation: int | None = None
        compensation_exact: Decimal | None = None
        official_line_total: int | None = None
        official_total = _num(source.get("official_compensation_total"))
        official_left_out = bool(
            normalized_kind == "loss"
            and (
                source.get("missing_source") == "official_left_out_report"
                or source.get("data_source") == "official_left_out_report"
            )
        )
        if official_left_out and official_total is not None and official_total >= 0:
            try:
                official_total_decimal = Decimal(str(official_total))
                compensation_exact = official_total_decimal / Decimal(qty)
                compensation = int(
                    compensation_exact.to_integral_value(rounding=ROUND_FLOOR)
                )
                official_line_total = int(
                    official_total_decimal.to_integral_value(rounding=ROUND_HALF_UP)
                )
            except (InvalidOperation, TypeError, ValueError, ZeroDivisionError):
                compensation_exact = None
                compensation = None
                missing_compensation += 1
        elif (
            price is not None
            and price > 0
            and commission is not None
            and 0 <= commission <= 100
        ):
            try:
                price_decimal = Decimal(str(price))
                commission_decimal = Decimal(str(commission))
                compensation_exact = max(
                    Decimal("0"),
                    price_decimal
                    * (Decimal("100") - commission_decimal)
                    / Decimal("100"),
                )
                # Uzum claims are denominated in whole sums.  Keep the shown
                # per-unit value conservative (never round it above the exact
                # value), while rounding the exact line total once.  This also
                # preserves a half-sum across multiple units, for example
                # 143713.5 x 2 -> 287427.
                compensation = int(
                    compensation_exact.to_integral_value(rounding=ROUND_FLOOR)
                )
            except (InvalidOperation, TypeError, ValueError, ZeroDivisionError):
                compensation_exact = None
                compensation = None
                missing_compensation += 1
        else:
            missing_compensation += 1

        total = (
            official_line_total
            if official_line_total is not None
            else (
                int(
                    (compensation_exact * qty).to_integral_value(
                        rounding=ROUND_HALF_UP
                    )
                )
                if compensation_exact is not None
                else None
            )
        )
        total_qty += qty
        if total is not None:
            total_value += total
        rows.append(
            {
                "product_id": _identifier(source.get("product_id")),
                "title": _clean(
                    source.get("product_title")
                    or source.get("productTitle")
                    or "—"
                ),
                "sku": _clean(
                    source.get("seller_item_code")
                    or source.get("sku_full_title")
                    or source.get("sku_title")
                    or source.get("sku_id")
                ),
                "sku_id": _identifier(source.get("sku_id")),
                "barcode": _identifier(source.get("barcode")),
                "price": price,
                "commission_percent": commission,
                "compensation": compensation,
                "compensation_exact": (
                    float(compensation_exact)
                    if compensation_exact is not None
                    else None
                ),
                "quantity": qty,
                "total": total,
                "evidence_level": source.get("evidence_level"),
                "data_source": source.get("data_source"),
                "accepted": source.get("accepted"),
                "fbo_sold": source.get("fbo_sold"),
                "current_stock": source.get("current_stock"),
                "seller_returns": source.get("seller_returns"),
                "buyer_returns_in_transit": source.get(
                    "buyer_returns_in_transit"
                ),
                "compensated": source.get("compensated"),
                "accounted": source.get("accounted"),
                "gap": source.get("gap"),
                "reconciliation_complete": source.get(
                    "reconciliation_complete"
                ),
            }
        )

    rows.sort(key=lambda item: (-int(item["quantity"]), str(item["title"]).lower()))
    return rows, {
        "kind": normalized_kind,
        "rows": len(rows),
        "quantity": total_qty,
        "known_total": total_value,
        "missing_compensation": missing_compensation,
        "complete": missing_compensation == 0,
    }


def prepare_loss_candidate_rows(
    source_rows: Iterable[dict[str, Any]],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Normalize calculated FBO gaps for seller-requested documents."""

    rows: list[dict[str, Any]] = []
    total_qty = 0
    known_estimated_value = 0
    missing_compensation = 0
    seen: set[str] = set()
    candidate_bases: set[str] = set()
    for source in source_rows:
        if not isinstance(source, dict):
            continue
        evidence_level = str(source.get("evidence_level") or "")
        data_source = str(source.get("data_source") or "")
        current_counter = bool(
            evidence_level == "calculated_fbo_balance"
            and data_source == "seller_openapi_stock_balance"
        )
        historical_movement = bool(
            evidence_level == "calculated_fbo_movement_gap"
            and data_source == "historical_fbo_reconciliation"
            and int(source.get("formula_version") or 0) >= 111
            and str(source.get("formula") or "")
            == (
                "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
                "sellerReturns-currentBuyerReverse-compensated"
            )
            and source.get("claim_eligible") is False
            and source.get("reconciliation_complete") is False
            and source.get("candidate_notification_eligible") is False
            and str(source.get("custody_basis") or "") == "quantityAccepted"
        )
        if source.get("confirmed_loss") is not False or not (
            current_counter or historical_movement
        ):
            continue
        gap = _qty(source.get("gap"))
        created = _qty(
            source.get("accepted")
            if historical_movement
            else source.get("created")
        )
        accounted = _qty(source.get("accounted"))
        if gap <= 0 or accounted > created or created - accounted != gap:
            continue
        component_values: dict[str, int] = {}
        if historical_movement:
            component_fields = (
                "fbo_sold",
                "current_stock",
                "seller_returns",
                "buyer_reverse_in_transit",
                "compensated",
                "total_sold",
                "fbs_dbs_sold",
            )
            if any(
                field not in source or source.get(field) is None
                for field in component_fields
            ):
                continue
            component_values = {
                field: _qty(source.get(field)) for field in component_fields
            }
            if (
                sum(
                    component_values[field]
                    for field in (
                        "fbo_sold",
                        "current_stock",
                        "seller_returns",
                        "buyer_reverse_in_transit",
                        "compensated",
                    )
                )
                != accounted
                or component_values["total_sold"]
                - component_values["fbs_dbs_sold"]
                != component_values["fbo_sold"]
            ):
                continue
        key = _clean(
            source.get("sku_key")
            or source.get("sku_id")
            or source.get("barcode")
        )
        if not key or key in seen:
            continue
        seen.add(key)
        price = _num(source.get("price"))
        commission = _num(source.get("commission"))
        estimated_compensation: int | None = None
        estimated_compensation_exact: Decimal | None = None
        if (
            price is not None
            and price > 0
            and commission is not None
            and 0 <= commission <= 100
        ):
            try:
                estimated_compensation_exact = max(
                    Decimal("0"),
                    Decimal(str(price))
                    * (Decimal("100") - Decimal(str(commission)))
                    / Decimal("100"),
                )
                estimated_compensation = int(
                    estimated_compensation_exact.to_integral_value(
                        rounding=ROUND_FLOOR
                    )
                )
            except (InvalidOperation, TypeError, ValueError, ZeroDivisionError):
                estimated_compensation_exact = None
                estimated_compensation = None
        estimated_value = (
            int(
                (estimated_compensation_exact * gap).to_integral_value(
                    rounding=ROUND_HALF_UP
                )
            )
            if estimated_compensation_exact is not None
            else None
        )
        if estimated_value is None:
            missing_compensation += 1
        else:
            known_estimated_value += estimated_value
        total_qty += gap
        candidate_bases.add(
            "historical_fbo_movement_gap"
            if historical_movement
            else "current_counter_gap"
        )
        rows.append(
            {
                "sku_key": key,
                "product_id": _identifier(source.get("product_id")),
                "title": _clean(source.get("product_title") or "—"),
                "sku": _clean(
                    source.get("seller_item_code")
                    or source.get("sku_title")
                    or source.get("sku_id")
                ),
                "sku_id": _identifier(source.get("sku_id")),
                "barcode": _identifier(source.get("barcode")),
                "created": created,
                "accepted": created if historical_movement else None,
                "accounted": accounted,
                "quantity": gap,
                "total_sold": component_values.get("total_sold"),
                "fbs_dbs_sold": component_values.get("fbs_dbs_sold"),
                "fbo_sold": component_values.get("fbo_sold"),
                "current_stock": component_values.get("current_stock"),
                "seller_returns": component_values.get("seller_returns"),
                "buyer_reverse_in_transit": component_values.get(
                    "buyer_reverse_in_transit"
                ),
                "compensated": component_values.get("compensated"),
                "price": price,
                "commission_percent": commission,
                "estimated_compensation": estimated_compensation,
                "estimated_value": estimated_value,
                "confirmed_loss": False,
                "claim_eligible": False,
                "candidate_notification_eligible": False,
                "evidence_level": evidence_level,
                "data_source": data_source,
            }
        )
    rows.sort(
        key=lambda item: (
            -int(item.get("quantity") or 0),
            str(item.get("title") or "").casefold(),
            str(item.get("sku_id") or item.get("barcode") or ""),
        )
    )
    return rows, {
        "rows": len(rows),
        "quantity": total_qty,
        "known_estimated_value": known_estimated_value,
        "missing_compensation": missing_compensation,
        "confirmed": False,
        "claim_eligible": False,
        "candidate_notification_eligible": False,
        "candidate_basis": (
            next(iter(candidate_bases))
            if len(candidate_bases) == 1
            else "mixed"
            if candidate_bases
            else "unavailable"
        ),
    }


def prepare_manual_loss_claim_rows(
    confirmed_rows: Iterable[dict[str, Any]],
    candidate_rows: Iterable[dict[str, Any]],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Combine confirmed losses with verified FBO gaps for a manual claim.

    Candidate rows remain ineligible for background notifications and automatic
    claim generation.  This adapter is used only after a seller explicitly
    requests claim documents and revalidates every FBO movement component.
    """

    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    possible_rows = 0
    possible_quantity = 0

    def identity(item: dict[str, Any]) -> str:
        return _clean(
            item.get("sku_key")
            or item.get("sku_id")
            or item.get("barcode")
            or item.get("sku")
            or item.get("product_id")
        )

    for source in confirmed_rows:
        if not isinstance(source, dict):
            continue
        quantity = _qty(source.get("quantity"))
        key = identity(source)
        if quantity <= 0 or not key or key in seen:
            continue
        seen.add(key)
        rows.append(dict(source))

    for source in candidate_rows:
        if not isinstance(source, dict):
            continue
        if (
            source.get("confirmed_loss") is not False
            or source.get("claim_eligible") is not False
            or source.get("candidate_notification_eligible") is not False
            or source.get("evidence_level") != "calculated_fbo_movement_gap"
            or source.get("data_source") != "historical_fbo_reconciliation"
        ):
            continue
        required = (
            "accepted",
            "accounted",
            "total_sold",
            "fbs_dbs_sold",
            "fbo_sold",
            "current_stock",
            "seller_returns",
            "buyer_reverse_in_transit",
            "compensated",
        )
        if any(field not in source or source.get(field) is None for field in required):
            continue
        accepted = _qty(source.get("accepted"))
        accounted = _qty(source.get("accounted"))
        quantity = _qty(source.get("quantity"))
        fbo_sold = _qty(source.get("fbo_sold"))
        if (
            accepted <= 0
            or quantity <= 0
            or accounted > accepted
            or accepted - accounted != quantity
            or _qty(source.get("total_sold"))
            - _qty(source.get("fbs_dbs_sold"))
            != fbo_sold
            or sum(
                _qty(source.get(field))
                for field in (
                    "fbo_sold",
                    "current_stock",
                    "seller_returns",
                    "buyer_reverse_in_transit",
                    "compensated",
                )
            )
            != accounted
        ):
            continue
        key = identity(source)
        if not key or key in seen:
            continue
        seen.add(key)
        compensation = _num(source.get("estimated_compensation"))
        total = _num(source.get("estimated_value"))
        claim_row = dict(source)
        claim_row.update(
            {
                "compensation": compensation,
                "total": total,
                "manual_claim_source": "possible_loss",
            }
        )
        rows.append(claim_row)
        possible_rows += 1
        possible_quantity += quantity

    rows.sort(
        key=lambda item: (
            -_qty(item.get("quantity")),
            str(item.get("title") or "").casefold(),
            str(item.get("sku_id") or item.get("barcode") or ""),
        )
    )
    total_quantity = sum(_qty(item.get("quantity")) for item in rows)
    known_total = sum(
        float(value)
        for value in (_num(item.get("total")) for item in rows)
        if value is not None
    )
    missing_compensation = sum(
        1
        for item in rows
        if _num(item.get("compensation")) is None or _num(item.get("total")) is None
    )
    return rows, {
        "kind": "loss",
        "rows": len(rows),
        "quantity": total_quantity,
        "known_total": known_total,
        "missing_compensation": missing_compensation,
        "complete": missing_compensation == 0,
        "possible_rows": possible_rows,
        "possible_quantity": possible_quantity,
        "manual_only": possible_rows > 0,
    }


def loss_candidate_caption(
    lang: str,
    summary: dict[str, Any],
    *,
    incomplete: bool = False,
) -> str:
    """Summarize possible FBO losses and the balance used to calculate them."""

    uz = str(lang).lower() == "uz"
    rows = int(summary.get("rows") or 0)
    quantity = int(summary.get("quantity") or 0)
    known_value = int(summary.get("known_estimated_value") or 0)
    missing_value = int(summary.get("missing_compensation") or 0)
    historical = summary.get("candidate_basis") == "historical_fbo_movement_gap"
    if historical:
        text = (
            f"📦 FBO bo‘yicha ehtimoliy yo‘qotishlar: {rows} SKU / "
            f"{quantity} dona.\n"
            "Hisob: qabul qilingan FBO (quantityAccepted) − FBO chiqimi − "
            "joriy qoldiq − sotuvchiga qaytarishlar − yo‘ldagi "
            "qaytarish/bekor qilishlar − kompensatsiyalar.\n"
            "📎 Har bir pozitsiya bo‘yicha batafsil solishtiruv Excel faylida."
            if uz
            else f"📦 Возможные потери FBO: {rows} SKU / {quantity} шт.\n"
            "Расчёт: принято FBO (quantityAccepted) − исходящие FBO − "
            "текущий остаток − возвраты продавцу − возвраты/отмены "
            "в пути − компенсации.\n"
            "📎 Подробная сверка по каждой позиции — в Excel."
        )
    else:
        text = (
            f"📦 FBO bo‘yicha ehtimoliy yo‘qotishlar: {rows} SKU / "
            f"{quantity} dona.\nHisob: yaratilgan FBO − barcha joriy holatlar.\n"
            "📎 Har bir pozitsiya bo‘yicha batafsil solishtiruv Excel faylida."
            if uz
            else f"📦 Возможные потери FBO: {rows} SKU / {quantity} шт.\n"
            "Расчёт: создано FBO − все текущие состояния.\n"
            "📎 Подробная сверка по каждой позиции — в Excel."
        )
    if known_value:
        money = f"{known_value:,.0f}".replace(",", " ") + " сум"
        text += (
            f"\n💰 Taxminiy kompensatsiya: {money}"
            if uz
            else f"\n💰 Оценка возможного возмещения: {money}"
        )
    if missing_value:
        text += (
            f"\nℹ️ {missing_value} ta qatorda aniq narx yoki komissiya yo‘q; "
            "taxminiy kompensatsiya hisoblanmadi."
            if uz
            else f"\nℹ️ В {missing_value} строках нет точной цены или "
            "комиссии; оценка возмещения не рассчитана."
        )
    if incomplete:
        text += (
            "\n⚠️ Uzum ma’lumotlarining bir qismi mavjud emas; ro‘yxat "
            "to‘liq bo‘lmasligi mumkin."
            if uz
            else "\n⚠️ Часть данных Uzum недоступна; список может быть "
            "неполным."
        )
    return text


def _style_report_sheet(ws, *, widths: list[float], freeze: str = "A4") -> None:
    ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.outlinePr.summaryBelow = True


def _daily_bridge_values(
    payload: dict[str, Any],
    products: list[dict[str, Any]],
) -> dict[str, float]:
    """Return one internally consistent basis for the daily profit bridge."""
    known_products = [
        item
        for item in products
        if item.get("cost_per_unit") is not None
        and float(item.get("known_cost_qty") or item.get("qty") or 0) > 0
    ]
    known_revenue = sum(
        float(
            item.get("known_revenue")
            if item.get("known_revenue") is not None
            else item.get("revenue") or 0
        )
        for item in known_products
    )
    known_payout = sum(
        float(
            item.get("known_payout")
            if item.get("known_payout") is not None
            else item.get("payout") or 0
        )
        for item in known_products
    )
    known_commission = sum(
        float(
            item.get("known_commission")
            if item.get("known_commission") is not None
            else item.get("commission") or 0
        )
        for item in known_products
    )
    known_logistics = sum(
        float(
            item.get("known_logistics")
            if item.get("known_logistics") is not None
            else item.get("logistics") or 0
        )
        for item in known_products
    )
    known_cost = sum(float(item.get("cost_total") or 0) for item in known_products)
    known_tax = sum(
        float(
            item.get("known_tax_expense")
            if item.get("known_tax_expense") is not None
            else item.get("tax_expense") or 0
        )
        for item in known_products
    )

    business = dict(payload.get("business") or {})
    revenue = float(business.get("calculation_revenue", known_revenue) or 0)
    payout = float(business.get("calculation_payout", known_payout) or 0)
    commission = float(
        business.get("calculation_commission", known_commission) or 0
    )
    logistics = float(business.get("calculation_logistics", known_logistics) or 0)
    residual = revenue - payout - commission - logistics
    other_payout = float(
        business.get("other_payout_deductions", max(0.0, residual)) or 0
    )
    payout_adjustment = float(
        business.get("payout_adjustment", max(0.0, -residual)) or 0
    )
    cost = float(business.get("cost_total", known_cost) or 0)
    tax = float(business.get("tax_expense", known_tax) or 0)
    deductions = max(0.0, float(payload.get("additional_expenses") or 0))
    refunds = max(0.0, float(payload.get("refunds") or 0))
    external = max(0.0, float(payload.get("external_expenses") or 0))
    profit_before_tax = payout - cost
    product_profit = profit_before_tax - tax
    final = product_profit - deductions + refunds - external
    return {
        "revenue": revenue,
        "commission": commission,
        "logistics": logistics,
        "other_payout": other_payout,
        "payout_adjustment": payout_adjustment,
        "payout": payout,
        "cost": cost,
        "profit_before_tax": profit_before_tax,
        "tax": tax,
        "product_profit": product_profit,
        "deductions": deductions,
        "refunds": refunds,
        "external": external,
        "final": final,
    }




def _pdf_fonts() -> tuple[str, str]:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    regular_path, bold_path = resolve_pdf_font_paths(
        app_dir=Path(__file__).resolve().parent,
    )
    if "SellerProDaily" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("SellerProDaily", str(regular_path)))
    if "SellerProDailyBold" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("SellerProDailyBold", str(bold_path)))
    return "SellerProDaily", "SellerProDailyBold"


def _product_availability_text(item: dict[str, Any], *, lang: str) -> str:
    states = {
        str(value)
        for value in (item.get("availability_states") or [])
        if str(value)
    }
    if not states:
        states = {str(item.get("availability_state") or "unknown")}
    uz = str(lang or "ru").lower().startswith("uz")
    if "sellable" in states and len(states) > 1:
        return "Qisman sotuvda" if uz else "Частично доступен"
    ordered = [
        state
        for state in (
            "blocked",
            "archived",
            "moderation",
            "inactive",
            "unknown",
            "sellable",
        )
        if state in states
    ]
    return ", ".join(stock_availability_label(state, lang) for state in ordered)


def build_stock_products_pdf(
    product_rows: Iterable[dict[str, Any]],
    output: str | Path | None = None,
    *,
    shop_id: int | str,
    sku_count: int,
    mode: str = "all",
    lang: str = "ru",
    generated_at: datetime | None = None,
) -> Path:
    """Create a readable stock PDF with one row per product, not per SKU."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    normalized_mode = mode if mode in {"all", "fbo", "fbs"} else "all"
    rows = [dict(item) for item in product_rows if isinstance(item, dict)]
    for item in rows:
        has_availability_contract = any(
            key in item
            for key in (
                "availability_state",
                "availability_states",
                "sellable_total",
            )
        )
        if has_availability_contract:
            continue
        # Backward compatibility for direct report callers: before r39 these
        # product totals already meant sellable stock.
        item["sellable_fbo"] = max(0.0, float(_num(item.get("fbo")) or 0.0))
        item["sellable_fbs"] = max(0.0, float(_num(item.get("fbs")) or 0.0))
        item["sellable_total"] = max(
            0.0,
            float(_num(item.get("total")) or 0.0),
        )
        item["unavailable_fbo"] = 0.0
        item["unavailable_fbs"] = 0.0
        item["unavailable_total"] = 0.0
        item["availability_state"] = "sellable"
    path = _resolve_output(output, "sellerpro_stock_products_", ".pdf")
    regular, bold = _pdf_fonts()
    uz = str(lang or "ru").lower() == "uz"
    created = (
        generated_at
        if isinstance(generated_at, datetime)
        else datetime.now(UZT)
    )
    created_label = created.strftime("%d.%m.%Y %H:%M")

    titles = {
        "all": ("Ombordagi qoldiq - tovarlar bo'yicha", "Остатки по товарам"),
        "fbo": ("FBO qoldig'i - tovarlar bo'yicha", "Остатки FBO по товарам"),
        "fbs": ("FBS/DBS qoldig'i - tovarlar bo'yicha", "Остатки FBS/DBS по товарам"),
    }
    uz_title, ru_title = titles[normalized_mode]
    report_title = uz_title if uz else ru_title

    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=12 * mm,
        title=f"ZUMIQ - {report_title}",
        author="ZUMIQ",
    )
    title_style = ParagraphStyle(
        "StockTitle",
        fontName=bold,
        fontSize=16,
        leading=19,
        textColor=colors.HexColor("#" + NAVY),
        alignment=TA_LEFT,
    )
    meta_style = ParagraphStyle(
        "StockMeta",
        fontName=regular,
        fontSize=8,
        leading=10,
        textColor=colors.HexColor("#566573"),
    )
    note_style = ParagraphStyle(
        "StockNote",
        parent=meta_style,
        fontSize=7.5,
        leading=9,
    )
    cell_style = ParagraphStyle(
        "StockCell",
        fontName=regular,
        fontSize=7.2,
        leading=9,
        alignment=TA_LEFT,
    )
    cell_center = ParagraphStyle(
        "StockCellCenter",
        parent=cell_style,
        alignment=TA_CENTER,
    )
    cell_right = ParagraphStyle(
        "StockCellRight",
        parent=cell_style,
        alignment=TA_RIGHT,
    )
    header_style = ParagraphStyle(
        "StockHeader",
        parent=cell_center,
        fontName=bold,
        fontSize=7,
        leading=8.5,
        textColor=colors.white,
    )
    total_style = ParagraphStyle(
        "StockTotal",
        parent=cell_right,
        fontName=bold,
        fontSize=7.2,
    )
    kpi_label = ParagraphStyle(
        "StockKpiLabel",
        parent=cell_center,
        fontSize=7.2,
        textColor=colors.HexColor("#566573"),
    )
    kpi_value = ParagraphStyle(
        "StockKpiValue",
        parent=cell_center,
        fontName=bold,
        fontSize=11,
        leading=13,
        textColor=colors.HexColor("#" + NAVY),
    )

    product_count = len(rows)
    variant_count = sum(max(0, int(item.get("variant_count") or 0)) for item in rows)
    total_fbo = sum(max(0.0, float(_num(item.get("fbo")) or 0.0)) for item in rows)
    total_fbs = sum(max(0.0, float(_num(item.get("fbs")) or 0.0)) for item in rows)
    total_units = sum(
        max(
            0.0,
            float(
                _num(
                    item.get("physical_total")
                    if item.get("physical_total") is not None
                    else item.get("total")
                )
                or 0.0
            ),
        )
        for item in rows
    )
    sellable_fbo = sum(
        max(0.0, float(_num(item.get("sellable_fbo")) or 0.0))
        for item in rows
    )
    sellable_fbs = sum(
        max(0.0, float(_num(item.get("sellable_fbs")) or 0.0))
        for item in rows
    )
    sellable_units = sum(
        max(0.0, float(_num(item.get("sellable_total")) or 0.0))
        for item in rows
    )
    if normalized_mode == "fbo":
        physical_mode_total = total_fbo
        sellable_mode_total = sellable_fbo
    elif normalized_mode == "fbs":
        physical_mode_total = total_fbs
        sellable_mode_total = sellable_fbs
    else:
        physical_mode_total = total_units
        sellable_mode_total = sellable_units
    unavailable_mode_total = max(
        0.0,
        physical_mode_total - sellable_mode_total,
    )

    story: list[Any] = [
        Paragraph(f"ZUMIQ - {report_title}", title_style),
        Paragraph(
            (
                f"Do'kon: {xml_escape(str(shop_id))} - Yaratildi: {created_label}"
                if uz
                else f"Магазин: {xml_escape(str(shop_id))} - Сформирован: {created_label}"
            ),
            meta_style,
        ),
        Spacer(1, 4 * mm),
    ]

    kpi_labels = (
        ["Tovarlar", "Variantlar", "Omborda", "Sotuvga", "Mavjud emas"]
        if uz
        else ["Товаров", "Вариантов", "На складе", "Доступно", "Недоступно"]
    )
    kpi_values = [
        str(product_count),
        str(variant_count if variant_count else max(0, int(sku_count))),
        f"{physical_mode_total:g}",
        f"{sellable_mode_total:g}",
        f"{unavailable_mode_total:g}",
    ]
    kpi_table = Table(
        [
            [Paragraph(label, kpi_label) for label in kpi_labels],
            [Paragraph(value, kpi_value) for value in kpi_values],
        ],
        colWidths=[54 * mm] * 5,
        hAlign="LEFT",
    )
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + PALE_BLUE)),
                ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")),
                ("INNERGRID", (0, 0), (-1, -1), 0.2, colors.HexColor("#D9E2EA")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.extend([kpi_table, Spacer(1, 3 * mm)])

    note = (
        "Bir xil tovar kartasidagi o'lcham va ranglar birlashtirildi. "
        "«Omborda» — jismoniy qoldiq; «Sotuvga» — xaridor buyurtma bera "
        "oladigan qoldiq. Bloklangan va moderatsiyadagi birliklar sotuvga "
        "qo‘shilmaydi."
        if uz
        else "Размеры и цвета одной карточки объединены в один товар. "
        "«На складе» — физический остаток; «Доступно» — остаток, который "
        "может купить клиент. Заблокированные и находящиеся на модерации "
        "единицы в доступный остаток не входят."
    )
    story.extend([Paragraph(note, note_style), Spacer(1, 3 * mm)])

    if not rows:
        empty = Table(
            [[Paragraph(
                "Qoldiq topilmadi." if uz else "Остатки не найдены.",
                kpi_value,
            )]],
            colWidths=[270 * mm],
        )
        empty.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + PALE_BLUE)),
                    ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D9E2EA")),
                    ("TOPPADDING", (0, 0), (-1, -1), 12),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
                ]
            )
        )
        story.append(empty)
    else:
        if normalized_mode == "all":
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBO omborda",
                    "FBS omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBO на складе",
                    "FBS на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                92 * mm,
                17 * mm,
                20 * mm,
                20 * mm,
                22 * mm,
                25 * mm,
                42 * mm,
                30 * mm,
            ]
        elif normalized_mode == "fbo":
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBO omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBO на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                100 * mm,
                20 * mm,
                25 * mm,
                25 * mm,
                28 * mm,
                36 * mm,
                30 * mm,
            ]
        else:
            headers = (
                [
                    "#",
                    "Tovar nomi",
                    "Variant",
                    "FBS omborda",
                    "Sotuvga",
                    "Mavjud emas",
                    "Holat",
                    "Narx",
                ]
                if uz
                else [
                    "#",
                    "Название товара",
                    "Варианты",
                    "FBS/DBS на складе",
                    "Доступно",
                    "Недоступно",
                    "Статус",
                    "Цена",
                ]
            )
            widths = [
                7 * mm,
                96 * mm,
                20 * mm,
                29 * mm,
                25 * mm,
                28 * mm,
                36 * mm,
                30 * mm,
            ]

        data: list[list[Any]] = [[Paragraph(value, header_style) for value in headers]]
        for index, item in enumerate(rows, start=1):
            price_min = _num(item.get("price_min"))
            price_max = _num(item.get("price_max"))
            if price_min is None:
                price_text = "-"
            elif price_max is None or abs(price_max - price_min) < 0.005:
                price_text = _money(price_min)
            else:
                price_text = f"{_money(price_min)} - {_money(price_max)}"
            base = [
                Paragraph(str(index), cell_center),
                Paragraph(xml_escape(_clean(item.get("title") or "Без названия")), cell_style),
                Paragraph(str(max(0, int(item.get("variant_count") or 0))), cell_center),
            ]
            availability_text = _product_availability_text(item, lang=lang)
            if normalized_mode == "all":
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_total') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_total') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            elif normalized_mode == "fbo":
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_fbo') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_fbo') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            else:
                base.extend(
                    [
                        Paragraph(f"{float(item.get('fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('sellable_fbs') or 0):g}", cell_center),
                        Paragraph(f"{float(item.get('unavailable_fbs') or 0):g}", cell_center),
                        Paragraph(xml_escape(availability_text), cell_style),
                    ]
                )
            base.append(Paragraph(price_text, cell_right))
            data.append(base)

        if normalized_mode == "all":
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbo:g}", total_style),
                Paragraph(f"{total_fbs:g}", total_style),
                Paragraph(f"{sellable_units:g}", total_style),
                Paragraph(f"{max(0.0, total_units - sellable_units):g}", total_style),
                "",
                "",
            ]
        elif normalized_mode == "fbo":
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbo:g}", total_style),
                Paragraph(f"{sellable_fbo:g}", total_style),
                Paragraph(f"{max(0.0, total_fbo - sellable_fbo):g}", total_style),
                "",
                "",
            ]
        else:
            total_row = [
                "",
                Paragraph("Umumiy" if uz else "Итого", total_style),
                Paragraph(str(variant_count), total_style),
                Paragraph(f"{total_fbs:g}", total_style),
                Paragraph(f"{sellable_fbs:g}", total_style),
                Paragraph(f"{max(0.0, total_fbs - sellable_fbs):g}", total_style),
                "",
                "",
            ]
        data.append(total_row)

        table = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + BLUE)),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#" + PALE_BLUE)]),
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#" + PALE_GRAY)),
                    ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EA")),
                    ("LINEABOVE", (0, -1), (-1, -1), 0.6, colors.HexColor("#" + BLUE)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(table)

    def footer(canvas, document) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#6B7280"))
        footer_text = (
            f"ZUMIQ - {document.page} sahifa"
            if uz
            else f"ZUMIQ - страница {document.page}"
        )
        canvas.drawRightString(287 * mm, 6 * mm, footer_text)
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path




def _build_legacy_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    rows = excel_safe_data(rows)
    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    path = _resolve_output(output, f"sellerpro_{normalized_kind}_", ".xlsx")
    uz = str(lang).lower() == "uz"
    wb = Workbook()
    ws = wb.active
    ws.title = (
        "Yo‘qolgan tovarlar" if uz and normalized_kind == "loss" else
        "Brak hisoboti" if uz else
        "Потерянные товары" if normalized_kind == "loss" else
        "Отчет браков"
    )
    if normalized_kind == "loss":
        headers = (
            ["Tovar nomi", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else ["Название товара", "Штрих-код", "Размер возмещения", "Количество", "Итого"]
        )
        widths = [82, 22, 22, 14, 22]
    else:
        headers = (
            ["Tovar ID", "Tovar nomi", "SKU", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else ["ИД товара", "Название товара", "SKU", "ШК", "Размер возмещения", "Кол-во", "Итого"]
        )
        widths = [16, 65, 24, 22, 22, 12, 22]
    total_col = len(headers)
    total_qty = sum(_qty(item.get("quantity")) for item in rows)
    known_total = sum(float(_num(item.get("total")) or 0) for item in rows)
    incomplete = sum(
        1
        for item in rows
        if _num(item.get("compensation")) is None or _num(item.get("total")) is None
    )
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    ws.cell(1, 1, "Yo‘qolgan tovarlar reestri" if uz and normalized_kind == "loss" else "Brak tovarlar reestri" if uz else "Реестр потерянных товаров" if normalized_kind == "loss" else "Реестр повреждённых товаров")
    ws.cell(1, 1).font = Font(name="Arial", size=16, bold=True, color=NAVY)
    ws.cell(1, 1).alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_col)
    ws.cell(2, 1, (
        f"Pozitsiyalar: {len(rows)} · Jami birlik: {total_qty} · Hisoblangan summa: {_money(known_total)}"
        if uz
        else f"Позиций: {len(rows)} · Единиц: {total_qty} · Рассчитанная сумма: {_money(known_total)}"
    ))
    ws.cell(2, 1).font = Font(name="Arial", size=10, bold=True, color="34495E")
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=total_col)
    ws.cell(3, 1, (
        f"Diqqat: {incomplete} qator bo‘yicha aniq narx yoki komissiya yo‘q; summa bo‘sh qoldirildi."
        if uz and incomplete
        else "Ma’lumotlar Uzum API asosida. Summalar taxmin qilinmaydi."
        if uz
        else f"Внимание: по {incomplete} строкам нет точной цены или комиссии; сумма оставлена пустой."
        if incomplete
        else "Данные получены из Uzum API. Отсутствующие суммы не подставляются приблизительно."
    ))
    ws.cell(3, 1).font = Font(name="Arial", size=9, italic=True, color=RED if incomplete else "6B7280")
    header_row = 4
    for column, header in enumerate(headers, start=1):
        ws.cell(header_row, column, header)
    for cell in ws[header_row]:
        cell.font = Font(name="Arial", bold=True, color="333333")
        cell.fill = PatternFill("solid", fgColor="E7E7E7")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=GRID)
    ws.row_dimensions[header_row].height = 28

    for index, item in enumerate(rows, start=header_row + 1):
        compensation = _num(item.get("compensation"))
        if normalized_kind == "loss":
            values = [item.get("title"), item.get("barcode"), compensation, item.get("quantity"), item.get("total")]
        else:
            values = [item.get("product_id"), item.get("title"), item.get("sku_id") or item.get("sku"), item.get("barcode"), compensation, item.get("quantity"), item.get("total")]
        ws.append(values)
        for cell in ws[index]:
            cell.fill = PatternFill("solid", fgColor=WHITE if index % 2 == 0 else PALE_BLUE)
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = Border(bottom=GRID)
        ws.row_dimensions[index].height = 34

    total_row = header_row + len(rows) + 1
    qty_col = total_col - 1
    ws.cell(total_row, 1, "Umumiy:" if uz else "Итого:")
    # Telegram and iOS Quick Look do not calculate workbook formulas.  Store
    # the already-known totals so previews cannot display a false zero.
    ws.cell(total_row, qty_col, total_qty)
    ws.cell(total_row, total_col, known_total)
    for cell in ws[total_row]:
        cell.font = Font(name="Arial", bold=True)
        cell.fill = PatternFill("solid", fgColor=PALE_GRAY)
        cell.border = Border(top=GRID, bottom=GRID)
    for column in (total_col - 2, total_col):
        for cell in ws[get_column_letter(column)][header_row:]:
            cell.number_format = '#,##0'
    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:{get_column_letter(total_col)}{max(header_row, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{header_row}:{header_row}"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_loss_candidate_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    lang: str = "ru",
) -> Path:
    """Create a ZUMIQ report of possible FBO losses."""

    rows = excel_safe_data(rows)
    path = _resolve_output(output, "sellerpro_loss_candidates_", ".xlsx")
    uz = str(lang).lower() == "uz"
    historical = bool(
        rows
        and all(
            isinstance(item, dict)
            and item.get("evidence_level") == "calculated_fbo_movement_gap"
            and item.get("data_source") == "historical_fbo_reconciliation"
            for item in rows
        )
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "Ehtimoliy FBO yo‘qotish" if uz else "Возможные потери FBO"
    if historical:
        headers = (
            [
                "Tovar nomi",
                "SKU",
                "Shtrix-kod",
                "Qabul qilingan FBO (quantityAccepted)",
                "Jami sotilgan",
                "Chiqarilgan FBS/DBS",
                "FBO chiqimi (yuqori chegara)",
                "Joriy FBO qoldig‘i",
                "Sotuvchiga qaytarilgan",
                "Yo‘ldagi qaytarish/bekor qilish",
                "Kompensatsiya qilingan",
                "Jami hisobga olingan",
                "Ehtimoliy yo‘qotishlar",
                "Joriy narx",
                "Komissiya, %",
                "1 dona uchun taxminiy kompensatsiya",
                "Taxminiy jami kompensatsiya",
                "Holat",
            ]
            if uz
            else [
                "Название товара",
                "SKU",
                "Штрих-код",
                "Принято FBO (quantityAccepted)",
                "Продано всего",
                "Исключено FBS/DBS",
                "Исходящие FBO (верхний предел)",
                "Текущий остаток FBO",
                "Возвраты продавцу",
                "Возвраты/отмены в пути",
                "Компенсировано",
                "Учтено всего",
                "Возможные потери",
                "Текущая цена",
                "Комиссия, %",
                "Оценка возмещения за 1 шт.",
                "Оценка возможного возмещения",
                "Статус",
            ]
        )
    else:
        headers = (
            [
                "Tovar nomi",
                "SKU",
                "Shtrix-kod",
                "FBO yaratilgan",
                "Holatlar bo‘yicha hisoblangan",
                "Ehtimoliy yo‘qotishlar",
                "Joriy narx",
                "Komissiya, %",
                "1 dona uchun taxminiy kompensatsiya",
                "Taxminiy jami kompensatsiya",
                "Holat",
            ]
            if uz
            else [
                "Название товара",
                "SKU",
                "Штрих-код",
                "Создано FBO",
                "Учтено по состояниям",
                "Возможные потери",
                "Текущая цена",
                "Комиссия, %",
                "Оценочное возмещение за 1 шт.",
                "Оценочная сумма возмещения",
                "Статус",
            ]
        )
    title = (
        "ZUMIQ  ·  FBO BO‘YICHA EHTIMOLIY YO‘QOTISHLAR"
        if uz
        else "ZUMIQ  ·  ВОЗМОЖНЫЕ ПОТЕРИ FBO"
    )
    total_units = sum(_qty(item.get("quantity")) for item in rows)
    known_estimated_value = sum(
        float(value)
        for value in (_num(item.get("estimated_value")) for item in rows)
        if value is not None
    )
    if historical:
        formula = (
            "Hisob: quantityAccepted − FBO chiqimi − qoldiq − "
            "qaytarishlar − kompensatsiyalar"
            if uz
            else "Расчёт: quantityAccepted − исходящие FBO − остаток − "
            "возвраты − компенсации"
        )
    else:
        formula = (
            "Hisob: yaratilgan FBO − barcha joriy holatlar"
            if uz
            else "Расчёт: создано FBO − все текущие состояния"
        )
    summary_line = (
        f"{len(rows)} SKU  ·  {total_units} dona  ·  {formula}"
        if uz
        else f"{len(rows)} SKU  ·  {total_units} ед.  ·  {formula}"
    )

    seller_navy = "1E3A5F"
    seller_blue = "243B53"
    seller_orange = "F97316"
    seller_orange_dark = "C2410C"
    seller_orange_pale = "FFF1E6"
    seller_orange_light = "FFF7ED"
    seller_blue_pale = "F3F7FB"
    seller_border = "CBD5E1"

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = ws.cell(1, 1, title)
    title_cell.font = Font(name="Arial", size=15, bold=True, color=WHITE)
    title_cell.fill = PatternFill("solid", fgColor=seller_navy)
    title_cell.alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[1].height = 34

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    summary_cell = ws.cell(2, 1, summary_line)
    summary_cell.font = Font(
        name="Arial", size=10, bold=True, color=seller_orange_dark
    )
    summary_cell.fill = PatternFill("solid", fgColor=seller_orange_light)
    summary_cell.alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[2].height = 30

    header_row = 3
    edge = Side(style="thin", color=seller_border)
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    for column, header in enumerate(headers, start=1):
        cell = ws.cell(header_row, column, header)
        cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=seller_blue)
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border
    ws.row_dimensions[header_row].height = 42

    status_text = "Ehtimoliy yo‘qotish" if uz else "Возможная потеря"
    for item in rows:
        if historical:
            values = [
                item.get("title"),
                item.get("sku") or _identifier(item.get("sku_id")),
                _identifier(item.get("barcode")),
                _qty(item.get("accepted")),
                _qty(item.get("total_sold")),
                _qty(item.get("fbs_dbs_sold")),
                _qty(item.get("fbo_sold")),
                _qty(item.get("current_stock")),
                _qty(item.get("seller_returns")),
                _qty(item.get("buyer_reverse_in_transit")),
                _qty(item.get("compensated")),
                _qty(item.get("accounted")),
                _qty(item.get("quantity")),
                _num(item.get("price")),
                _num(item.get("commission_percent")),
                _num(item.get("estimated_compensation")),
                _num(item.get("estimated_value")),
                status_text,
            ]
        else:
            values = [
                item.get("title"),
                item.get("sku") or _identifier(item.get("sku_id")),
                _identifier(item.get("barcode")),
                _qty(item.get("created")),
                _qty(item.get("accounted")),
                _qty(item.get("quantity")),
                _num(item.get("price")),
                _num(item.get("commission_percent")),
                _num(item.get("estimated_compensation")),
                _num(item.get("estimated_value")),
                status_text,
            ]
        ws.append(values)
        row_number = ws.max_row
        for cell in ws[row_number]:
            cell.font = Font(name="Arial", size=9)
            cell.fill = PatternFill(
                "solid",
                fgColor=WHITE if row_number % 2 == 0 else seller_blue_pale,
            )
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        quantity_cell = ws.cell(row_number, 13 if historical else 6)
        quantity_cell.font = Font(
            name="Arial", size=10, bold=True, color=seller_orange_dark
        )
        quantity_cell.fill = PatternFill("solid", fgColor=seller_orange_pale)
        quantity_cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        status_cell = ws.cell(row_number, 18 if historical else 11)
        status_cell.font = Font(
            name="Arial", size=9, bold=True, color=seller_orange_dark
        )
        status_cell.fill = PatternFill("solid", fgColor=seller_orange_light)
        status_cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        ws.row_dimensions[row_number].height = 32

    total_row = ws.max_row + 1
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    quantity_column = 13 if historical else 6
    value_column = 17 if historical else 10
    # Formula-only cells have no cached result when openpyxl creates the file;
    # Telegram/iPhone previews therefore showed 0 until Excel recalculated it.
    ws.cell(total_row, quantity_column, total_units)
    ws.cell(total_row, value_column, known_estimated_value)
    for cell in ws[total_row]:
        cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=seller_navy)
        cell.border = border
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.cell(total_row, quantity_column).font = Font(
        name="Arial", size=10, bold=True, color=WHITE
    )
    ws.cell(total_row, quantity_column).fill = PatternFill(
        "solid", fgColor=seller_orange
    )

    money_columns = (14, 16, 17) if historical else (7, 9, 10)
    commission_column = 15 if historical else 8
    for column in money_columns:
        for cell in ws[get_column_letter(column)][header_row:]:
            cell.number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[get_column_letter(commission_column)][header_row:]:
        cell.number_format = '0.00'
    for column in (2, 3):
        for cell in ws[get_column_letter(column)][header_row:total_row - 1]:
            cell.number_format = "@"
    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = (
        f"A{header_row}:{get_column_letter(len(headers))}{max(header_row, total_row - 1)}"
    )
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.sheet_properties.tabColor = seller_orange
    widths = (
        [
            48,
            22,
            20,
            20,
            15,
            17,
            22,
            18,
            18,
            22,
            17,
            17,
            18,
            17,
            14,
            22,
            24,
            20,
        ]
        if historical
        else [52, 22, 20, 15, 20, 18, 17, 14, 22, 24, 20]
    )
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.center.text = (
        "ZUMIQ · ehtimoliy FBO yo‘qotishlari"
        if uz
        else "ZUMIQ · возможные потери FBO"
    )
    ws.oddFooter.right.text = "Стр. &P / &N"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_compensation_workbook(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    lang: str = "ru",
) -> Path:
    """Create the plain loss/defect register used as a claim attachment."""

    rows = excel_safe_data(rows)
    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    historical_ledger = bool(
        normalized_kind == "loss"
        and any(
            item.get("evidence_level")
            in {
                "historical_fbo_reconciliation",
                "calculated_fbo_movement_gap",
            }
            or item.get("manual_claim_source") == "possible_loss"
            for item in rows
            if isinstance(item, dict)
        )
    )
    path = _resolve_output(output, f"sellerpro_{normalized_kind}_", ".xlsx")
    uz = str(lang).lower() == "uz"
    wb = Workbook()
    ws = wb.active
    ws.title = (
        "Yo‘qolgan tovarlar"
        if uz and normalized_kind == "loss"
        else "Brak hisoboti"
        if uz
        else "Потерянные товары"
        if normalized_kind == "loss"
        else "Отчет браков"
    )
    if normalized_kind == "loss":
        headers = (
            ["Tovar nomi", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else [
                "Название товара",
                "Штрих-код",
                "Размер возмещения",
                "Количество",
                "Итого",
            ]
        )
        widths = [82, 22, 22, 14, 22]
    else:
        headers = (
            ["Tovar ID", "Tovar nomi", "SKU", "Shtrix-kod", "Qoplama miqdori", "Soni", "Jami"]
            if uz
            else [
                "ИД товара",
                "Название товара",
                "SKU",
                "ШК",
                "Размер возмещения",
                "Кол-во",
                "Итого",
            ]
        )
        widths = [16, 65, 24, 22, 22, 12, 22]

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    edge = Side(style="thin", color="808080")
    border = Border(left=edge, right=edge, top=edge, bottom=edge)
    for column, header in enumerate(headers, start=1):
        cell = ws.cell(1, column, header)
        cell.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border
    ws.row_dimensions[1].height = 28

    for item in rows:
        compensation = _num(item.get("compensation"))
        if normalized_kind == "loss":
            values = [
                item.get("title"),
                _identifier(item.get("barcode")),
                compensation,
                _qty(item.get("quantity")),
                _num(item.get("total")),
            ]
        else:
            values = [
                _identifier(item.get("product_id")),
                item.get("title"),
                item.get("sku") or _identifier(item.get("sku_id")),
                _identifier(item.get("barcode")),
                compensation,
                _qty(item.get("quantity")),
                _num(item.get("total")),
            ]
        ws.append(values)
        row_number = ws.max_row
        for cell in ws[row_number]:
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row_number].height = 32
    if not rows:
        empty_values = ["Ma’lumot yo‘q" if uz else "Нет данных"] + [
            None
            for _ in range(len(headers) - 1)
        ]
        ws.append(empty_values)
        for cell in ws[2]:
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border

    total_row = ws.max_row + 1
    total_col = len(headers)
    qty_col = total_col - 1
    total_qty = sum(_qty(item.get("quantity")) for item in rows)
    known_total = sum(
        float(value)
        for value in (_num(item.get("total")) for item in rows)
        if value is not None
    )
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    ws.cell(total_row, qty_col, total_qty)
    ws.cell(total_row, total_col, known_total)
    for cell in ws[total_row]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
        cell.border = border
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for column in (total_col - 2, total_col):
        for cell in ws[get_column_letter(column)][1:]:
            cell.number_format = '#,##0;[Red]-#,##0;–'
    identifier_columns = (2,) if normalized_kind == "loss" else (1, 3, 4)
    for column in identifier_columns:
        for cell in ws[get_column_letter(column)][1:total_row - 1]:
            identifier = str(cell.value or "")
            cell.number_format = (
                "0" * len(identifier)
                if identifier.isdigit()
                else "@"
            )
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(total_col)}{max(1, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    ws.oddFooter.center.text = (
        "ZUMIQ · to‘liq FBO tarixi bo‘yicha hisob"
        if uz and historical_ledger
        else "ZUMIQ · расчёт по полной истории FBO"
        if historical_ledger
        else "ZUMIQ · Uzum API ma’lumotlari"
        if uz
        else "ZUMIQ · данные Uzum API"
    )
    ws.oddFooter.right.text = "Стр. &P / &N"
    if historical_ledger:
        evidence = wb.create_sheet("FBO solishtiruvi" if uz else "FBO сверка")
        evidence_headers = (
            [
                "Tovar",
                "SKU ID",
                "Shtrix-kod",
                "FBO qabul qildi",
                "FBO sotuvlari",
                "Joriy holatlar",
                "Sotuvchi qaytarishlari",
                "Xaridor qaytarishi yo‘lda",
                "Hisobga olingan kompensatsiya",
                "Jami hisobga olindi",
                "Hisobiy yo‘qotish",
            ]
            if uz
            else [
                "Товар",
                "SKU ID",
                "Штрих-код",
                "Принято FBO",
                "Продажи FBO",
                "Текущие состояния",
                "Возвраты продавцу",
                "Возвраты покупателей в пути",
                "Учтённая компенсация",
                "Всего учтено",
                "Расчётная потеря",
            ]
        )
        for column, header in enumerate(evidence_headers, start=1):
            cell = evidence.cell(1, column, header)
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.border = border
        evidence.row_dimensions[1].height = 32
        for item in rows:
            if (
                item.get("evidence_level")
                not in {
                    "historical_fbo_reconciliation",
                    "calculated_fbo_movement_gap",
                }
                and item.get("manual_claim_source") != "possible_loss"
            ):
                continue
            evidence.append(
                [
                    item.get("title"),
                    _identifier(item.get("sku_id")),
                    _identifier(item.get("barcode")),
                    _qty(item.get("accepted")),
                    _qty(item.get("fbo_sold")),
                    _qty(item.get("current_stock")),
                    _qty(item.get("seller_returns")),
                    _qty(item.get("buyer_returns_in_transit")),
                    _qty(item.get("compensated")),
                    _qty(item.get("accounted")),
                    _qty(item.get("gap") or item.get("quantity")),
                ]
            )
            for cell in evidence[evidence.max_row]:
                cell.font = Font(name="Arial", size=8.5)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border
        evidence.freeze_panes = "A2"
        evidence.auto_filter.ref = f"A1:K{max(1, evidence.max_row)}"
        evidence.sheet_view.showGridLines = False
        for index, width in enumerate(
            [52, 16, 22, 15, 15, 18, 18, 21, 21, 17, 18],
            start=1,
        ):
            evidence.column_dimensions[get_column_letter(index)].width = width
        for column in (2, 3):
            for cell in evidence[get_column_letter(column)][1:]:
                cell.number_format = "@"
        evidence.page_setup.orientation = "landscape"
        evidence.sheet_properties.pageSetUpPr.fitToPage = True
        evidence.page_setup.fitToWidth = 1
        evidence.page_setup.fitToHeight = 0
        evidence.oddFooter.center.text = (
            "ZUMIQ · to‘liq FBO tarixi bo‘yicha hisob"
            if uz
            else "ZUMIQ · расчёт по полной истории FBO"
        )
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_claim_pdf(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    shop_id: int | str | None = None,
    seller_details: dict[str, Any] | None = None,
    lang: str = "ru",
) -> Path:
    """Create a ready-to-send formal claim with prefilled seller details."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        KeepTogether,
        Paragraph,
        SimpleDocTemplate,
        Spacer,
        Table,
        TableStyle,
    )

    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    historical_ledger = bool(
        normalized_kind == "loss"
        and any(
            item.get("evidence_level")
            in {
                "historical_fbo_reconciliation",
                "calculated_fbo_movement_gap",
            }
            or item.get("manual_claim_source") == "possible_loss"
            for item in rows
            if isinstance(item, dict)
        )
    )
    path = _resolve_output(output, f"sellerpro_claim_{normalized_kind}_", ".pdf")
    uz = str(lang).lower() == "uz"
    details = dict(seller_details or {})
    details["shop_id"] = details.get("shop_id") or shop_id or ""
    required = ("full_name", "company", "tax_id", "bank_account", "mfo")
    missing_fields = [field for field in required if not _clean(details.get(field))]
    if missing_fields:
        raise ValueError(
            "seller_details are incomplete: " + ", ".join(missing_fields)
        )

    regular, bold = _pdf_fonts()
    doc = SimpleDocTemplate(
        str(path),
        pagesize=A4,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title="Pretenziya" if uz else "Претензия",
        author="ZUMIQ",
    )
    body = ParagraphStyle(
        "ClaimBody",
        fontName=regular,
        fontSize=8.4,
        leading=11,
        textColor=colors.black,
        alignment=TA_LEFT,
    )
    small = ParagraphStyle(
        "ClaimSmall",
        parent=body,
        fontSize=7,
        leading=8.5,
    )
    small_center = ParagraphStyle(
        "ClaimSmallCenter",
        parent=small,
        alignment=TA_CENTER,
    )
    small_header = ParagraphStyle(
        "ClaimSmallHeader",
        parent=small_center,
        textColor=colors.white,
    )
    heading = ParagraphStyle(
        "ClaimHeading",
        parent=body,
        fontName=bold,
        fontSize=13,
        leading=16,
        alignment=TA_CENTER,
        spaceAfter=4 * mm,
    )
    right = ParagraphStyle(
        "ClaimRight",
        parent=body,
        alignment=TA_RIGHT,
        fontSize=8,
        leading=10,
    )

    recipient = (
        "«UZUM MARKET» XK<br/>STIR 309376127<br/>"
        "O‘zbekiston Respublikasi, Toshkent shahri,<br/>"
        "Yakkasaroy tumani, Kichik Beshyog‘och ko‘chasi, 132A<br/>"
        "Ro‘yxatdan o‘tish raqami 2040163"
        if uz
        else "ИП ООО «UZUM MARKET»<br/>ИНН 309376127<br/>"
        "Республика Узбекистан, г. Ташкент,<br/>"
        "Яккасарайский район, ул. Кичик Бешагач, 132А<br/>"
        "Регистрационный № 2040163"
    )
    seller_lines = (
        [
            f"<b>Sotuvchi:</b> {xml_escape(_clean(details['full_name']))}",
            f"<b>YaTT / tashkilot:</b> {xml_escape(_clean(details['company']))}",
            f"<b>JShShIR / STIR:</b> {xml_escape(_clean(details['tax_id']))}",
            f"<b>Hisob raqami:</b> {xml_escape(_clean(details['bank_account']))}",
            f"<b>MFO:</b> {xml_escape(_clean(details['mfo']))}",
            f"<b>Do‘kon ID:</b> {xml_escape(_identifier(details['shop_id']))}",
        ]
        if uz
        else [
            f"<b>От:</b> {xml_escape(_clean(details['full_name']))}",
            f"<b>ИП / организация:</b> {xml_escape(_clean(details['company']))}",
            f"<b>ПИНФЛ / ИНН:</b> {xml_escape(_clean(details['tax_id']))}",
            f"<b>Расчётный счёт:</b> {xml_escape(_clean(details['bank_account']))}",
            f"<b>МФО:</b> {xml_escape(_clean(details['mfo']))}",
            f"<b>ID магазина:</b> {xml_escape(_identifier(details['shop_id']))}",
        ]
    )
    story: list[Any] = [
        Table(
            [
                [
                    Paragraph("<b>ZUMIQ</b>", body),
                    Paragraph(recipient, right),
                ]
            ],
            colWidths=[70 * mm, 116 * mm],
            style=TableStyle(
                [
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 0),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 0),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
                ]
            ),
        ),
        Spacer(1, 5 * mm),
        Paragraph("<br/>".join(seller_lines), body),
        Spacer(1, 5 * mm),
        Paragraph("PRETENZIYA" if uz else "ПРЕТЕНЗИЯ", heading),
        Paragraph(
            (
                "Quyida ko‘rsatilgan yo‘qolgan tovarlar uchun kompensatsiya "
                "to‘lashni so‘rayman:"
                if uz and normalized_kind == "loss"
                else "Quyida ko‘rsatilgan shikastlangan tovarlar uchun "
                "kompensatsiya to‘lashni so‘rayman:"
                if uz
                else "Прошу выплатить компенсацию за перечисленные ниже "
                "потерянные товары:"
                if normalized_kind == "loss"
                else "Прошу выплатить компенсацию за перечисленные ниже "
                "повреждённые товары:"
            ),
            body,
        ),
        Spacer(1, 3 * mm),
    ]

    reason = (
        "Yo‘qotish"
        if uz and normalized_kind == "loss"
        else "Shikastlanish"
        if uz
        else "Утеря"
        if normalized_kind == "loss"
        else "Повреждение"
    )
    headers = (
        ["Tovar nomi", "SKU / shtrix-kod", "Sabab", "Qoplama", "Soni", "Jami"]
        if uz
        else [
            "Название товара",
            "SKU / штрих-код",
            "Причина",
            "Возмещение",
            "Кол-во",
            "Итого",
        ]
    )
    table_data: list[list[Any]] = [
        [Paragraph(xml_escape(value), small_header) for value in headers]
    ]
    known_total = 0.0
    total_qty = 0
    incomplete = 0
    for item in rows:
        compensation = _num(item.get("compensation"))
        total = _num(item.get("total"))
        quantity = _qty(item.get("quantity"))
        total_qty += quantity
        if compensation is None or total is None:
            incomplete += 1
        else:
            known_total += total
        table_data.append(
            [
                Paragraph(xml_escape(_clean(item.get("title")) or "—"), small),
                Paragraph(
                    xml_escape(
                        " / ".join(
                            value
                            for value in (
                                _identifier(item.get("sku") or item.get("sku_id")),
                                _identifier(item.get("barcode")),
                            )
                            if value
                        )
                        or "—"
                    ),
                    small_center,
                ),
                Paragraph(reason, small_center),
                Paragraph(_money(compensation), small_center),
                Paragraph(str(quantity), small_center),
                Paragraph(_money(total), small_center),
            ]
        )
    table_data.append(
        [
            Paragraph("<b>Umumiy</b>" if uz else "<b>Итого</b>", small),
            "",
            "",
            "",
            Paragraph(f"<b>{total_qty}</b>", small_center),
            Paragraph(f"<b>{_money(known_total)}</b>", small_center),
        ]
    )
    table = Table(
        table_data,
        colWidths=[65 * mm, 30 * mm, 27 * mm, 27 * mm, 17 * mm, 20 * mm],
        repeatRows=1,
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#5B6065")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E7E7E7")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#808080")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("SPAN", (0, -1), (3, -1)),
            ]
        )
    )
    story.append(table)
    note = (
        "Qoplama miqdori Uzumdagi joriy narxdan aniq SKU komissiyasi "
        "ayrilgan holda hisoblangan."
        if uz
        else "Размер возмещения рассчитан по текущей цене Uzum за вычетом "
        "точной комиссии SKU."
    )
    if historical_ledger:
        note += (
            " Yo‘qotish miqdori to‘liq FBO tarixi bo‘yicha hisoblandi: qabul "
            "qilingan miqdordan sotuvlar, qoldiq, qaytarish/brak va hisobga "
            "olingan kompensatsiyalar ayrildi."
            if uz
            else " Количество потерь определено полной FBO-сверкой: из "
            "принятого количества вычтены продажи, остатки, возвраты/брак и "
            "учтённые компенсации."
        )
    if incomplete:
        note += (
            f" {incomplete} qator bo‘yicha narx yoki aniq komissiya yo‘q; "
            "summa taxmin qilinmadi."
            if uz
            else f" По {incomplete} строкам нет цены или точной комиссии; "
            "сумма не подставлялась приблизительно."
        )
    story.extend(
        [
            Spacer(1, 3 * mm),
            Paragraph(note, small),
            Spacer(1, 6 * mm),
            KeepTogether(
                [
                    Paragraph(
                        "Sana: ____________________     Imzo: ____________________"
                        if uz
                        else "Дата: ____________________     Подпись: ____________________",
                        body,
                    )
                ]
            ),
        ]
    )

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#4F4F4F"))
        canvas.drawString(
            12 * mm,
            7 * mm,
            "ZUMIQ · Uzum API ma’lumotlari"
            if uz
            else "ZUMIQ · данные Uzum API",
        )
        canvas.drawRightString(
            198 * mm,
            7 * mm,
            (f"Sahifa {document.page}" if uz else f"Страница {document.page}"),
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path


def _set_docx_run_font(run: Any, *, bold: bool | None = None, size: float | None = None) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt

    run.font.name = "Arial"
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), "Arial")
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), "Arial")
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "Arial")
    if bold is not None:
        run.bold = bold
    if size is not None:
        run.font.size = Pt(size)


def build_claim_docx(
    rows: list[dict[str, Any]],
    output: str | Path | None = None,
    *,
    kind: str,
    shop_id: int | str | None = None,
    seller_details: dict[str, Any] | None = None,
    lang: str = "ru",
) -> Path:
    """Create an editable claim with intentionally blank seller fields."""

    from docx import Document
    from docx.enum.table import (
        WD_CELL_VERTICAL_ALIGNMENT,
        WD_ROW_HEIGHT_RULE,
        WD_TABLE_ALIGNMENT,
    )
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    def cm_to_dxa(value: float) -> int:
        return int(round(value / 2.54 * 1440))

    def set_cell_fill(cell: Any, color: str) -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        shading = tc_pr.first_child_found_in("w:shd")
        if shading is None:
            shading = OxmlElement("w:shd")
            tc_pr.append(shading)
        shading.set(qn("w:fill"), color)

    def set_cell_borders(cell: Any, *, color: str = "D1D5DB") -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        borders = tc_pr.first_child_found_in("w:tcBorders")
        if borders is None:
            borders = OxmlElement("w:tcBorders")
            tc_pr.append(borders)
        for edge in ("top", "start", "bottom", "end", "insideH", "insideV"):
            element = borders.find(qn(f"w:{edge}"))
            if element is None:
                element = OxmlElement(f"w:{edge}")
                borders.append(element)
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), "4")
            element.set(qn("w:color"), color)

    def set_cell_margins(cell: Any) -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        margins = tc_pr.first_child_found_in("w:tcMar")
        if margins is None:
            margins = OxmlElement("w:tcMar")
            tc_pr.append(margins)
        for edge, width in (
            ("top", 90),
            ("bottom", 90),
            ("start", 110),
            ("end", 110),
        ):
            element = margins.find(qn(f"w:{edge}"))
            if element is None:
                element = OxmlElement(f"w:{edge}")
                margins.append(element)
            element.set(qn("w:w"), str(width))
            element.set(qn("w:type"), "dxa")

    def set_table_geometry(table: Any, widths_cm: list[float]) -> None:
        widths_dxa = [cm_to_dxa(value) for value in widths_cm]
        total_width = sum(widths_dxa)
        table.autofit = False
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_pr = table._tbl.tblPr
        tbl_width = tbl_pr.first_child_found_in("w:tblW")
        if tbl_width is None:
            tbl_width = OxmlElement("w:tblW")
            tbl_pr.append(tbl_width)
        tbl_width.set(qn("w:type"), "dxa")
        tbl_width.set(qn("w:w"), str(total_width))
        table_indent = tbl_pr.first_child_found_in("w:tblInd")
        if table_indent is None:
            table_indent = OxmlElement("w:tblInd")
            tbl_pr.append(table_indent)
        table_indent.set(qn("w:type"), "dxa")
        table_indent.set(qn("w:w"), "110")
        layout = tbl_pr.first_child_found_in("w:tblLayout")
        if layout is None:
            layout = OxmlElement("w:tblLayout")
            tbl_pr.append(layout)
        layout.set(qn("w:type"), "fixed")

        grid = table._tbl.tblGrid
        for child in list(grid):
            grid.remove(child)
        for width in widths_dxa:
            grid_column = OxmlElement("w:gridCol")
            grid_column.set(qn("w:w"), str(width))
            grid.append(grid_column)

        for row in table.rows:
            for index, cell in enumerate(row.cells):
                width = widths_dxa[index]
                cell.width = Cm(widths_cm[index])
                tc_pr = cell._tc.get_or_add_tcPr()
                tc_width = tc_pr.first_child_found_in("w:tcW")
                if tc_width is None:
                    tc_width = OxmlElement("w:tcW")
                    tc_pr.append(tc_width)
                tc_width.set(qn("w:type"), "dxa")
                tc_width.set(qn("w:w"), str(width))
                set_cell_margins(cell)

    def set_paragraph_frame(
        paragraph: Any,
        *,
        fill: str = "F3F6F8",
        border: str = "2E4E67",
    ) -> None:
        p_pr = paragraph._p.get_or_add_pPr()
        shading = p_pr.find(qn("w:shd"))
        if shading is None:
            shading = OxmlElement("w:shd")
            p_pr.append(shading)
        shading.set(qn("w:fill"), fill)
        borders = p_pr.find(qn("w:pBdr"))
        if borders is None:
            borders = OxmlElement("w:pBdr")
            p_pr.append(borders)
        left = borders.find(qn("w:left"))
        if left is None:
            left = OxmlElement("w:left")
            borders.append(left)
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "18")
        left.set(qn("w:space"), "8")
        left.set(qn("w:color"), border)

    normalized_kind = str(kind).lower()
    if normalized_kind not in {"loss", "damage"}:
        raise ValueError("kind must be 'loss' or 'damage'")
    historical_ledger = bool(
        normalized_kind == "loss"
        and any(
            item.get("evidence_level")
            in {
                "historical_fbo_reconciliation",
                "calculated_fbo_movement_gap",
            }
            or item.get("manual_claim_source") == "possible_loss"
            for item in rows
            if isinstance(item, dict)
        )
    )
    path = _resolve_output(output, f"sellerpro_claim_{normalized_kind}_", ".docx")
    uz = str(lang).lower() == "uz"
    document = Document()
    # The template is deliberately anonymous: even a stored profile must not be
    # copied into a client-facing claim without the seller editing it first.
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    investigation = normalized_kind == "loss" and bool(rows) and all(
        item.get("manual_claim_source") == "possible_loss" for item in rows
    )
    document.core_properties.title = (
        ("Tekshiruv so‘rovi" if uz else "Заявление на сверку")
        if investigation else ("Pretenziya" if uz else "Претензия")
    )
    section = document.sections[0]
    # A4 is the local-business document override for this formal claim.
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)
    section.header_distance = Cm(0.7)
    section.footer_distance = Cm(0.7)

    normal = document.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10)
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Arial")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Arial")
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.1

    eyebrow = document.add_paragraph()
    eyebrow.paragraph_format.space_after = Pt(2)
    eyebrow.paragraph_format.keep_with_next = True
    eyebrow_run = eyebrow.add_run(
        ("FBO HARAKATI" if uz else "ДВИЖЕНИЕ ТОВАРОВ FBO") if investigation
        else ("KOMPENSATSIYA BO‘YICHA MUROJAAT" if uz else "ОБРАЩЕНИЕ ПО ВОЗМЕЩЕНИЮ")
    )
    _set_docx_run_font(eyebrow_run, bold=True, size=8)
    eyebrow_run.font.color.rgb = RGBColor(46, 78, 103)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title.paragraph_format.space_after = Pt(2)
    title.paragraph_format.keep_with_next = True
    run = title.add_run(document.core_properties.title.upper())
    _set_docx_run_font(run, bold=True, size=19)
    run.font.color.rgb = RGBColor(34, 42, 48)

    if normalized_kind == "damage":
        subtitle_text = "Shikastlangan tovarlar" if uz else "Повреждённые товары"
    elif historical_ledger:
        subtitle_text = "FBO bo‘yicha ehtimoliy yo‘qotishlar" if uz else "Возможные потери FBO"
    else:
        subtitle_text = "Yo‘qolgan tovarlar" if uz else "Потерянные товары"
    subtitle = document.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(9)
    subtitle.paragraph_format.keep_with_next = True
    subtitle_run = subtitle.add_run(subtitle_text)
    _set_docx_run_font(subtitle_run, bold=True, size=10.5)
    subtitle_run.font.color.rgb = RGBColor(92, 105, 114)

    recipient = document.add_paragraph()
    recipient.paragraph_format.left_indent = Cm(0.25)
    recipient.paragraph_format.right_indent = Cm(0.2)
    recipient.paragraph_format.space_before = Pt(0)
    recipient.paragraph_format.space_after = Pt(10)
    recipient.paragraph_format.line_spacing = 1.05
    recipient.paragraph_format.keep_together = True
    set_paragraph_frame(recipient)
    recipient_label = recipient.add_run(
        "QABUL QILUVCHI\n" if uz else "ПОЛУЧАТЕЛЬ\n"
    )
    _set_docx_run_font(recipient_label, bold=True, size=7.5)
    recipient_label.font.color.rgb = RGBColor(46, 78, 103)
    recipient_name = recipient.add_run("ИП ООО «Uzum Market»\n")
    _set_docx_run_font(recipient_name, bold=True, size=9.5)
    recipient_name.font.color.rgb = RGBColor(34, 42, 48)
    recipient_details = recipient.add_run(
        (
            "STIR 309376127 · Ro‘yxat raqami 2040163\n"
            "O‘zbekiston Respublikasi, Toshkent shahri, Yakkasaroy tumani, "
            "Kichik Beshyog‘och ko‘chasi, 132A"
        )
        if uz
        else (
            "ИНН 309376127 · Рег. № 2040163\n"
            "Республика Узбекистан, г. Ташкент, Яккасарайский район, "
            "ул. Кичик Бешагач, 132A"
        )
    )
    _set_docx_run_font(recipient_details, size=8.5)
    recipient_details.font.color.rgb = RGBColor(65, 75, 82)

    sender_title = document.add_paragraph()
    sender_title.paragraph_format.space_after = Pt(4)
    sender_title.paragraph_format.keep_with_next = True
    sender_run = sender_title.add_run("JO‘NATUVCHI" if uz else "ОТПРАВИТЕЛЬ")
    _set_docx_run_font(sender_run, bold=True, size=8)
    sender_run.font.color.rgb = RGBColor(46, 78, 103)

    labels = (
        [
            "F.I.Sh.",
            "YaTT / tashkilot",
            "JShShIR / STIR",
            "Hisob raqami",
            "MFO",
            "Do‘kon ID",
        ]
        if uz
        else [
            "Ф.И.О.",
            "ИП / организация",
            "ПИНФЛ / ИНН",
            "Расчётный счёт",
            "МФО",
            "ID магазина",
        ]
    )
    details_table = document.add_table(rows=3, cols=4)
    detail_widths = [2.65, 6.25, 2.75, 6.15]
    for index, label in enumerate(labels):
        table_row = index // 2
        pair = (index % 2) * 2
        details_table.cell(table_row, pair).text = label
        details_table.cell(table_row, pair + 1).text = "\u00a0"
    set_table_geometry(details_table, detail_widths)
    for row in details_table.rows:
        for index, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_borders(cell, color="C9D4DC")
            set_cell_fill(cell, "EAF0F4" if index % 2 == 0 else "FFFFFF")
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.line_spacing = 1.05
                for item in paragraph.runs:
                    _set_docx_run_font(item, bold=index % 2 == 0, size=8.2)
                    item.font.color.rgb = RGBColor(46, 78, 103) if index % 2 == 0 else RGBColor(34, 42, 48)

    intro = document.add_paragraph()
    intro.paragraph_format.space_before = Pt(9)
    intro.paragraph_format.space_after = Pt(7)
    if normalized_kind == "damage":
        intro_text = (
            "Quyida ko‘rsatilgan shikastlangan tovarlarni tekshirishingiz va ular bo‘yicha kompensatsiya to‘lashingizni so‘rayman."
            if uz
            else "Прошу провести проверку и выплатить компенсацию по перечисленным ниже повреждённым товарам."
        )
    elif investigation:
        intro_text = (
            "FBO harakatini tekshirib, tafovutlar sababini va natijalarni yozma ravishda bildiring."
            if uz else "Прошу сверить движение товаров FBO и сообщить причины расхождений. "
            "Факт утраты и сумма компенсации требуют подтверждения."
        )
    elif historical_ledger:
        intro_text = (
            "FBO harakati solishtirilganda aniqlangan quyidagi tovarlarni tekshirishingiz va ular bo‘yicha kompensatsiya to‘lashingizni so‘rayman."
            if uz
            else "Прошу провести проверку и выплатить компенсацию по перечисленным ниже товарам, выявленным при сверке движения FBO."
        )
    else:
        intro_text = (
            "Quyida ko‘rsatilgan yo‘qolgan tovarlarni tekshirishingiz va ular bo‘yicha kompensatsiya to‘lashingizni so‘rayman."
            if uz
            else "Прошу провести проверку и выплатить компенсацию по перечисленным ниже потерянным товарам."
        )
    run = intro.add_run(intro_text)
    _set_docx_run_font(run, size=10)

    preview_qty = sum(_qty(item.get("quantity")) for item in rows)
    preview_total = sum(float(_num(item.get("total")) or 0) for item in rows)
    preview_incomplete = sum(
        1
        for item in rows
        if _num(item.get("compensation")) is None or _num(item.get("total")) is None
    )
    summary = document.add_paragraph()
    summary.paragraph_format.left_indent = Cm(0.25)
    summary.paragraph_format.right_indent = Cm(0.2)
    summary.paragraph_format.space_before = Pt(0)
    summary.paragraph_format.space_after = Pt(9)
    summary.paragraph_format.keep_with_next = True
    set_paragraph_frame(summary, fill="F7F9FA", border="7A98AD")
    summary_text = (
        f"PRETENZIYA TARKIBI  ·  {len(rows)} pozitsiya  ·  {preview_qty} dona  ·  {_money(preview_total)} so‘m"
        if uz
        else f"СОСТАВ ПРЕТЕНЗИИ  ·  {len(rows)} поз.  ·  {preview_qty} ед.  ·  {_money(preview_total)} сум"
    )
    if investigation:
        summary_text = summary_text.replace("PRETENZIYA TARKIBI", "TEKSHIRUV").replace("СОСТАВ ПРЕТЕНЗИИ", "СВЕРКА")
    if preview_incomplete:
        summary_text += (
            "\nBarcha pozitsiyalar bo‘yicha summa hisoblanmagan."
            if uz
            else "\nСумма рассчитана не для всех позиций."
        )
    summary_run = summary.add_run(summary_text)
    _set_docx_run_font(summary_run, bold=True, size=8.5)
    summary_run.font.color.rgb = RGBColor(34, 42, 48)

    register_title = document.add_paragraph()
    register_title.paragraph_format.space_before = Pt(0)
    register_title.paragraph_format.space_after = Pt(4)
    register_title.paragraph_format.keep_with_next = True
    register_run = register_title.add_run("TOVARLAR RO‘YXATI" if uz else "ПЕРЕЧЕНЬ ТОВАРОВ")
    _set_docx_run_font(register_run, bold=True, size=8)
    register_run.font.color.rgb = RGBColor(46, 78, 103)

    headers = (
        ["Tovar", "SKU", "Shtrix-kod", "Asos", "1 dona uchun", "Dona", "Summa"]
        if uz
        else ["Товар", "SKU", "Штрих-код", "Основание", "За 1 шт.", "Шт.", "Сумма"]
    )
    table = document.add_table(rows=1, cols=7)
    column_widths = [5.1, 2.65, 2.65, 2.0, 2.25, 1.1, 2.05]
    table.rows[0].height = Cm(0.75)
    table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    for index, header_text in enumerate(headers):
        cell = table.rows[0].cells[index]
        cell.text = header_text
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_fill(cell, "2E4E67")
        set_cell_borders(cell, color="2E4E67")
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            paragraph.paragraph_format.keep_together = True
            for item in paragraph.runs:
                _set_docx_run_font(item, bold=True, size=7.3)
                item.font.color.rgb = RGBColor(255, 255, 255)

    known_total = 0.0
    total_qty = 0
    for index, item in enumerate(rows, start=1):
        row = table.add_row()
        compensation = _num(item.get("compensation"))
        total = _num(item.get("total"))
        if compensation is not None and total is not None:
            known_total += total
        quantity = _qty(item.get("quantity"))
        total_qty += quantity
        title_text = _clean(item.get("title"))
        sku_text = _clean(item.get("sku")) or _identifier(item.get("sku_id"))
        if normalized_kind == "damage":
            reason = "Shikastlanish" if uz else "Брак"
        elif item.get("manual_claim_source") == "possible_loss":
            reason = "Ehtimoliy yo‘qotish" if uz else "Возможные потери"
        else:
            reason = "Yo‘qotish" if uz else "Потеря"
        values = [
            title_text,
            sku_text or "—",
            _identifier(item.get("barcode")) or "—",
            reason,
            _money(compensation),
            str(quantity),
            _money(total),
        ]
        for column, value in enumerate(values):
            cell = row.cells[column]
            cell.text = value
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if index % 2 == 0:
                set_cell_fill(cell, "F6F9FA")
            set_cell_borders(cell, color="C9D4DC")
            for paragraph in cell.paragraphs:
                paragraph.alignment = (
                    WD_ALIGN_PARAGRAPH.LEFT
                    if column in {0, 1}
                    else WD_ALIGN_PARAGRAPH.CENTER
                )
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.line_spacing = 1.05
                paragraph.paragraph_format.keep_together = True
                paragraph.paragraph_format.keep_with_next = index == len(rows)
                for item_run in paragraph.runs:
                    _set_docx_run_font(item_run, size=7.4)
        cant_split = OxmlElement("w:cantSplit")
        cant_split.set(qn("w:val"), "true")
        row._tr.get_or_add_trPr().append(cant_split)

    total_row = table.add_row()
    set_table_geometry(table, column_widths)
    total_row.cells[4].text = "Umumiy:" if uz else "Итого:"
    total_row.cells[5].text = str(total_qty)
    total_row.cells[6].text = _money(known_total)
    for cell in total_row.cells:
        set_cell_fill(cell, "EAF0F4")
        set_cell_borders(cell, color="AEBFCB")
        for paragraph in cell.paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.keep_together = True
            for item in paragraph.runs:
                _set_docx_run_font(item, bold=True, size=8)

    total_cant_split = OxmlElement("w:cantSplit")
    total_cant_split.set(qn("w:val"), "true")
    total_row._tr.get_or_add_trPr().append(total_cant_split)
    table_header = OxmlElement("w:tblHeader")
    table_header.set(qn("w:val"), "true")
    header_properties = table.rows[0]._tr.get_or_add_trPr()
    header_cant_split = OxmlElement("w:cantSplit")
    header_cant_split.set(qn("w:val"), "true")
    header_properties.insert(0, header_cant_split)
    header_properties.insert(0, table_header)

    note = document.add_paragraph()
    note.paragraph_format.space_before = Pt(8)
    note.paragraph_format.space_after = Pt(8)
    note.paragraph_format.keep_together = True
    note_text = ""
    if historical_ledger:
        note_text = (
            "FBO yo‘qotishlari hisobi: FBOga qabul qilingan miqdor − FBO savdosi − FBO qoldig‘i − qaytarish va brak − kompensatsiyalar.\n"
            if uz
            else "Расчёт возможных потерь: принято на FBO − продажи FBO − остаток FBO − возвраты и брак − компенсации.\n"
        )
    note_text += (
        "Bir dona uchun qoplama: tovarning joriy narxi − marketplace komissiyasi."
        if uz
        else "Возмещение за единицу: текущая стоимость товара − комиссия маркетплейса."
    )
    if preview_incomplete:
        note_text += (
            " Narx yoki komissiya bo‘lmagan qatorlarda summa bo‘sh qoldirilgan."
            if uz
            else " В строках без цены или комиссии сумма оставлена пустой."
        )
    note_run = note.add_run(note_text)
    _set_docx_run_font(note_run, size=8)
    note_run.font.color.rgb = RGBColor(76, 88, 96)

    signature = document.add_paragraph()
    signature.paragraph_format.space_before = Pt(4)
    signature.paragraph_format.space_after = Pt(0)
    signature.paragraph_format.keep_together = True
    signature.add_run(
        (
            "Sana: ____________________     F.I.Sh.: ______________________________     Imzo: ____________________"
            if uz
            else "Дата: ____________________     Ф.И.О.: ______________________________     Подпись: ____________________"
        )
    )
    for item in signature.runs:
        _set_docx_run_font(item, size=8.5)

    document.save(path)
    return path


def _group_daily_products(products: Iterable[dict[str, Any]]) -> list[dict[str, Any]]:
    """Aggregate finance variants under the canonical Uzum product title."""
    grouped: dict[str, dict[str, Any]] = {}
    for item in products:
        title = _clean(item.get("title")) or "—"
        key = title.casefold()
        row = grouped.setdefault(
            key,
            {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "revenue_complete": True,
                "payout": 0.0,
                "payout_complete": True,
                "cost_total": 0.0,
                "cost_complete": True,
                "tax_expense": 0.0,
                "tax_complete": True,
                "net_profit": 0.0,
                "profit_known": True,
            },
        )
        row["qty"] += float(_num(item.get("qty")) or 0)
        revenue = _num(item.get("revenue"))
        if revenue is None or not bool(
            item.get("revenue_complete", item.get("revenue") is not None)
        ):
            row["revenue_complete"] = False
        else:
            row["revenue"] += revenue
        if item.get("payout") is None or not bool(
            item.get("payout_complete", True)
        ):
            row["payout_complete"] = False
        else:
            row["payout"] += float(_num(item.get("payout")) or 0)
        cost = _num(item.get("cost_total"))
        if (
            cost is None
            or float(_num(item.get("missing_cost_qty")) or 0) > 0
        ):
            row["cost_complete"] = False
        else:
            row["cost_total"] += cost
        tax = _num(item.get("tax_expense"))
        if tax is None or not bool(
            item.get("tax_complete", item.get("tax_expense") is not None)
        ):
            row["tax_complete"] = False
        else:
            row["tax_expense"] += tax
        profit = _num(item.get("net_profit"))
        if profit is not None:
            row["net_profit"] += profit
        else:
            row["profit_known"] = False
    values = list(grouped.values())
    for row in values:
        if not row.get("payout_complete"):
            row["payout"] = None
        if not row.get("revenue_complete"):
            row["revenue"] = None
        if not row.get("cost_complete"):
            row["cost_total"] = None
        if not row.get("profit_known"):
            row["net_profit"] = None
        if not row.get("tax_complete"):
            row["tax_expense"] = None
    return sorted(
        values,
        key=lambda item: float(item.get("revenue") or 0),
        reverse=True,
    )


def build_daily_finance_workbook(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    """Create a two-sheet daily workbook with plain labels and no charts."""

    payload = excel_safe_data(payload)
    path = _resolve_output(output, "sellerpro_daily_", ".xlsx")
    uz = str(lang).lower() == "uz"
    accepted = dict(payload.get("accepted") or {})
    issued = dict(payload.get("issued") or {})
    business = dict(payload.get("business") or {})
    products = _group_daily_products(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    complete = bool(payload.get("complete"))
    finance_data_available = bool(
        payload.get(
            "finance_data_available",
            complete or bool(accepted) or bool(products),
        )
    )
    if not finance_data_available:
        products = []
    payout_value = (
        _num(business.get("calculation_payout"))
        if finance_data_available
        else None
    )
    cost_value = (
        _num(business.get("cost_total"))
        if finance_data_available
        else None
    )
    tax_value = (
        _num(business.get("tax_expense"))
        if finance_data_available
        else None
    )
    uzum_expense_value = (
        float(business["uzum_expense_deductions"])
        - float(business["uzum_expense_refunds"])
        if finance_data_available
        and business.get("uzum_expense_deductions") is not None
        and business.get("uzum_expense_refunds") is not None
        else None
    )
    external_expense_value = (
        _num(business.get("external_expense_total"))
        if finance_data_available
        else None
    )
    result_components = (
        payout_value,
        cost_value,
        tax_value,
        uzum_expense_value,
        external_expense_value,
    )
    calculated_result = (
        float(payout_value)
        - float(cost_value)
        - float(tax_value)
        - float(uzum_expense_value)
        - float(external_expense_value)
        if all(value is not None for value in result_components)
        else None
    )
    declared_result = _num(business.get("net_profit"))
    declared_result_matches = bool(
        declared_result is None
        or calculated_result is None
        or abs(float(declared_result) - float(calculated_result)) <= 0.01
    )
    result_available = bool(
        finance_data_available
        and all(value is not None for value in result_components)
        and declared_result_matches
        and business.get(
            "result_available",
            declared_result is not None or complete,
        )
    )

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    side = Side(style="thin", color="808080")
    border = Border(left=side, right=side, top=side, bottom=side)

    def style_header(ws: Any, row: int) -> None:
        for cell in ws[row]:
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = border
        ws.row_dimensions[row].height = 27

    def style_rows(ws: Any, start: int, end: int) -> None:
        for row in ws.iter_rows(min_row=start, max_row=end):
            for cell in row:
                cell.font = Font(name="Arial", size=9)
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    wb = Workbook()
    ws = wb.active
    ws.title = "Xulosa" if uz else "Сводка"
    ws.merge_cells("A1:C1")
    ws["A1"] = (
        f"ZUMIQ · Kunlik hisobot · {report_date}"
        if uz
        else f"ZUMIQ · Дневной отчёт · {report_date}"
    )
    ws["A1"].font = Font(name="Arial", size=15, bold=True)
    ws["A2"] = "Do‘kon" if uz else "Магазин"
    ws["B2"] = shop_label
    ws.append(
        ["Ko‘rsatkich", "Qiymat", "Nimani anglatadi"]
        if uz
        else ["Показатель", "Значение", "Что означает"]
    )
    style_header(ws, 3)
    summary_rows = [
        (
            "Qabul qilingan buyurtmalar" if uz else "Принято заказов",
            int(accepted.get("orders") or 0)
            if finance_data_available
            and bool(
                accepted.get(
                    "orders_complete",
                    accepted.get("orders") is not None,
                )
            )
            else None,
            "Foyda hisobiga kiradi" if uz else "Входит в расчёт прибыли",
        ),
        (
            "Sotilgan birliklar" if uz else "Продано, шт.",
            float(accepted.get("units") or 0)
            if finance_data_available
            else None,
            "Bekor va qaytarishsiz" if uz else "Без отмен и возвратов",
        ),
        (
            "Tushum" if uz else "Выручка",
            _num(business.get("calculation_revenue"))
            if finance_data_available
            else None,
            "Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов",
        ),
        (
            "To‘lovga" if uz else "К выплате",
            payout_value,
            "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum",
        ),
        (
            "Tannarx" if uz else "Себестоимость",
            cost_value,
            "Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice",
        ),
        (
            "Soliq" if uz else "Налог",
            tax_value,
            f"{float(business.get('tax_percent') or 0):.2f}%"
        ),
        (
            "Uzum xarajatlari" if uz else "Расходы Uzum",
            uzum_expense_value,
            "Xarajat qaytarishlari hisobga olingan"
            if uz
            else "С учётом возвратов расходов",
        ),
        (
            "Tashqi xarajatlar" if uz else "Внешние расходы",
            external_expense_value,
            "Sozlamalardan" if uz else "Из настроек",
        ),
        (
            "Berilgan buyurtmalar" if uz else "Выдано заказов",
            int(issued.get("orders") or 0)
            if finance_data_available
            and bool(
                issued.get(
                    "orders_complete",
                    issued.get("orders") is not None,
                )
            )
            else None,
            "Ma’lumot uchun, foydaga ikkinchi marta kirmaydi"
            if uz
            else "Справочно, повторно в прибыль не входит",
        ),
        (
            "Bekor buyurtmalar" if uz else "Отменено заказов",
            int(payload.get("cancellations") or 0)
            if finance_data_available
            and bool(
                payload.get(
                    "cancellations_complete",
                    payload.get("cancellations") is not None,
                )
            )
            else None,
            "Alohida tekshirish kerak" if uz else "Нужно проверить отдельно",
        ),
    ]
    for row in summary_rows:
        ws.append(row)
    result_row = ws.max_row + 1
    ws.cell(
        result_row,
        1,
        "Sof foyda" if uz and complete else
        "Ma’lumot vaqtincha mavjud emas" if uz and not result_available else
        "Ma’lum ma’lumotlar bo‘yicha natija" if uz else
        "Чистая прибыль" if complete else
        "Данные временно недоступны" if not result_available else
        "Результат по известным данным",
    )
    ws.cell(
        result_row,
        2,
        "=B7-B8-B9-B10-B11" if result_available else None,
    )
    ws.cell(
        result_row,
        3,
        "Barcha ma’lumotlar to‘liq" if uz and complete else
        "Ayrim tannarx yoki xarajatlar yetishmaydi" if uz else
        "Все данные получены" if complete else
        "Не хватает части себестоимости или расходов",
    )
    style_rows(ws, 4, result_row)
    for row_number in range(4, result_row + 1):
        ws.cell(row_number, 2).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[result_row]:
        cell.fill = total_fill
        cell.font = Font(name="Arial", size=9, bold=True)
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 52
    ws.page_setup.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_title_rows = "3:3"

    ws = wb.create_sheet("Tovarlar" if uz else "Товары")
    headers = (
        ["Tovar nomi", "Soni", "Tushum", "To‘lov", "Tannarx", "Soliq", "Foyda"]
        if uz
        else [
            "Название товара",
            "Кол-во",
            "Выручка",
            "К выплате",
            "Себестоимость",
            "Налог",
            "Прибыль товара",
        ]
    )
    ws.append(headers)
    style_header(ws, 1)
    for item in products:
        ws.append(
            [
                item.get("title"),
                float(item.get("qty") or 0),
                _num(item.get("revenue")),
                _num(item.get("payout")),
                _num(item.get("cost_total")),
                _num(item.get("tax_expense")),
                _num(item.get("net_profit")),
            ]
        )
    if not products:
        ws.append(
            [
                "Savdo yo‘q" if uz else "Нет продаж",
                0,
                0,
                0,
                0,
                0,
                0,
            ]
            if finance_data_available
            else [
                "Ma’lumot vaqtincha mavjud emas"
                if uz
                else "Данные временно недоступны",
                None,
                None,
                None,
                None,
                None,
                None,
            ]
        )
    total_row = ws.max_row + 1
    ws.cell(total_row, 1, "Umumiy" if uz else "Итого")
    fields = {
        2: "qty",
        3: "revenue",
        4: "payout",
        5: "cost_total",
        6: "tax_expense",
        7: "net_profit",
    }
    for column, field in fields.items():
        values = [item.get(field) for item in products]
        ws.cell(
            total_row,
            column,
            sum(float(value or 0) for value in values)
            if products and all(value is not None for value in values)
            else 0.0
            if not products and finance_data_available
            else None,
        )
    style_rows(ws, 2, total_row)
    for row_number in range(2, total_row + 1):
        for column in range(3, 8):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[total_row]:
        cell.fill = total_fill
        cell.font = Font(name="Arial", size=9, bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(1, total_row - 1)}"
    ws.sheet_view.showGridLines = False
    for index, width in enumerate([61, 12, 18, 18, 18, 18, 25], start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"

    for sheet in wb.worksheets:
        sheet.oddFooter.center.text = (
            "ZUMIQ · Uzum API ma’lumotlari"
            if uz
            else "ZUMIQ · данные Uzum API"
        )
        sheet.oddFooter.right.text = "Стр. &P / &N"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(path)
    wb.close()
    return path


def build_daily_finance_pdf(
    payload: dict[str, Any],
    output: str | Path | None = None,
    *,
    lang: str = "uz",
) -> Path:
    """Create a plain daily PDF with one summary and one product table."""

    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    path = _resolve_output(output, "sellerpro_daily_", ".pdf")
    uz = str(lang).lower() == "uz"
    regular, bold = _pdf_fonts()
    accepted = dict(payload.get("accepted") or {})
    business = dict(payload.get("business") or {})
    products = _group_daily_products(payload.get("products") or [])
    report_date = _date_label(payload.get("date"))
    shop_label = _clean(payload.get("shop_label") or payload.get("shop_id") or "—")
    complete = bool(payload.get("complete"))
    finance_data_available = bool(
        payload.get(
            "finance_data_available",
            complete or bool(accepted) or bool(products),
        )
    )
    if not finance_data_available:
        products = []
    result_available = bool(
        finance_data_available
        and business.get(
            "result_available",
            business.get("net_profit") is not None,
        )
    )
    doc = SimpleDocTemplate(
        str(path),
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=14 * mm,
        title="Kunlik hisobot" if uz else "Дневной отчёт",
        author="ZUMIQ",
    )
    body = ParagraphStyle(
        "DailyPlain",
        fontName=regular,
        fontSize=8,
        leading=10,
        alignment=TA_LEFT,
    )
    center = ParagraphStyle("DailyCenter", parent=body, alignment=TA_CENTER)
    right = ParagraphStyle("DailyRight", parent=body, alignment=TA_RIGHT)
    title_style = ParagraphStyle(
        "DailyTitle",
        parent=body,
        fontName=bold,
        fontSize=15,
        leading=19,
        spaceAfter=3 * mm,
    )
    section = ParagraphStyle(
        "DailySection",
        parent=body,
        fontName=bold,
        fontSize=11,
        leading=14,
        spaceBefore=3 * mm,
        spaceAfter=2 * mm,
    )

    def paragraph(value: Any, style: ParagraphStyle = body, *, bold_value: bool = False) -> Paragraph:
        text = xml_escape(_clean(value) or "—")
        return Paragraph(f"<b>{text}</b>" if bold_value else text, style)

    def table(rows: list[list[Any]], widths: list[float], *, total: bool = False) -> Table:
        for column_index, cell in enumerate(rows[0]):
            if isinstance(cell, Paragraph):
                header_style = ParagraphStyle(
                    f"DailyHeader{column_index}",
                    parent=cell.style,
                    textColor=colors.white,
                )
                rows[0][column_index] = Paragraph(cell.text, header_style)
        result = Table(rows, colWidths=widths, repeatRows=1)
        commands: list[tuple[Any, ...]] = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#5B6065")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), bold),
            ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#808080")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        if total:
            commands.extend(
                [
                    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E7E7E7")),
                    ("FONTNAME", (0, -1), (-1, -1), bold),
                ]
            )
        result.setStyle(TableStyle(commands))
        return result

    result_label = (
        "Sof foyda" if uz and complete else
        "Tasdiqlangan natija" if uz and result_available else
        "Ma’lumot vaqtincha mavjud emas" if uz else
        "Чистая прибыль" if complete else
        "Подтверждённый результат" if result_available else
        "Данные временно недоступны"
    )
    story: list[Any] = [
        Paragraph(
            f"ZUMIQ · {'Kunlik hisobot' if uz else 'Дневной отчёт'}",
            title_style,
        ),
        Paragraph(
            (
                f"Sana: {report_date} · Do‘kon: {xml_escape(shop_label)}"
                if uz
                else f"Дата: {report_date} · Магазин: {xml_escape(shop_label)}"
            ),
            body,
        ),
        Paragraph("Asosiy" if uz else "Главное", section),
    ]
    summary = [
        [
            paragraph("Ko‘rsatkich" if uz else "Показатель", center, bold_value=True),
            paragraph("Qiymat" if uz else "Значение", center, bold_value=True),
            paragraph("Nimani anglatadi" if uz else "Что означает", center, bold_value=True),
        ],
        [
            paragraph("Buyurtmalar" if uz else "Заказы"),
            paragraph(
                int(accepted.get("orders") or 0)
                if finance_data_available
                and bool(
                    accepted.get(
                        "orders_complete",
                        accepted.get("orders") is not None,
                    )
                )
                else "—",
                right,
            ),
            paragraph("Qabul qilingan" if uz else "Приняты за день"),
        ],
        [
            paragraph("Sotildi" if uz else "Продано"),
            paragraph(
                _qty(accepted.get("units"))
                if finance_data_available
                else "—",
                right,
            ),
            paragraph("Bekor va qaytarishsiz" if uz else "Без отмен и возвратов"),
        ],
        [
            paragraph("Tushum" if uz else "Выручка"),
            paragraph(
                _money(accepted.get("revenue"))
                if finance_data_available
                and bool(
                    accepted.get(
                        "revenue_complete",
                        accepted.get("revenue") is not None,
                    )
                )
                else "—",
                right,
            ),
            paragraph("Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов"),
        ],
        [
            paragraph("To‘lovga" if uz else "К выплате"),
            paragraph(
                _money(accepted.get("payout_total"))
                if finance_data_available and accepted.get("payout_complete")
                else "—",
                right,
            ),
            paragraph("Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum"),
        ],
        [
            paragraph("Tannarx" if uz else "Себестоимость"),
            paragraph(
                _money(business.get("cost_total"))
                if result_available
                else "—",
                right,
            ),
            paragraph("Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice"),
        ],
        [
            paragraph(result_label, bold_value=True),
            paragraph(
                _money(business.get("net_profit"))
                if result_available
                else "—",
                right,
                bold_value=True,
            ),
            paragraph(
                "Barcha ma’lumotlar to‘liq" if uz and complete else
                "Ma’lumot yetishmaydi" if uz else
                "Все данные получены" if complete else
                "Не хватает части данных"
            ),
        ],
    ]
    story.extend(
        [
            table(summary, [55 * mm, 50 * mm, 156 * mm], total=True),
            Spacer(1, 3 * mm),
            Paragraph(
                (
                    "<b>Savdo</b> aylanmani, <b>foyda</b> esa barcha ma’lum "
                    "xarajatlardan keyingi qoldiqni ko‘rsatadi."
                    if uz
                    else "<b>Продажи</b> показывают оборот, а <b>прибыль</b> — "
                    "остаток после всех известных расходов."
                ),
                body,
            ),
            Paragraph("Tovarlar" if uz else "Товары", section),
        ]
    )
    product_rows: list[list[Any]] = [
        [
            paragraph("Tovar nomi" if uz else "Название товара", center, bold_value=True),
            paragraph("Soni" if uz else "Кол-во", center, bold_value=True),
            paragraph("Tushum" if uz else "Выручка", center, bold_value=True),
            paragraph("To‘lov" if uz else "К выплате", center, bold_value=True),
            paragraph("Tannarx" if uz else "Себестоимость", center, bold_value=True),
            paragraph("Tovar foydasi" if uz else "Прибыль товара", center, bold_value=True),
        ]
    ]
    for item in products:
        product_rows.append(
            [
                paragraph(item.get("title")),
                paragraph(_qty(item.get("qty")), right),
                paragraph(_money(item.get("revenue")), right),
                paragraph(_money(item.get("payout")), right),
                paragraph(_money(item.get("cost_total")) if item.get("profit_known") else "—", right),
                paragraph(_money(item.get("net_profit")) if item.get("profit_known") else "—", right),
            ]
        )
    if len(product_rows) == 1:
        product_rows.append(
            [
                paragraph(
                    "Savdo yo‘q" if uz and finance_data_available else
                    "Продаж нет" if finance_data_available else
                    "Ma’lumot vaqtincha mavjud emas" if uz else
                    "Данные временно недоступны"
                ),
                *[paragraph("—", center) for _ in range(5)],
            ]
        )
    story.append(
        table(
            product_rows,
            [116 * mm, 25 * mm, 33 * mm, 33 * mm, 28 * mm, 32 * mm],
        )
    )
    story.extend(
        [
            Spacer(1, 2 * mm),
            Paragraph(
                (
                    "Tovar foydasi soliqdan keyin, lekin umumiy Uzum va tashqi "
                    "xarajatlarni tovarlarga taqsimlamasdan ko‘rsatiladi."
                    if uz
                    else "Прибыль товара показана после налога, но без "
                    "распределения общих расходов Uzum и внешних расходов."
                ),
                body,
            ),
        ]
    )

    page_width, _ = landscape(A4)

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setFont(regular, 7)
        canvas.setFillColor(colors.HexColor("#4F4F4F"))
        canvas.drawString(
            12 * mm,
            7 * mm,
            "ZUMIQ · Uzum API ma’lumotlari"
            if uz
            else "ZUMIQ · данные Uzum API",
        )
        canvas.drawRightString(
            page_width - 12 * mm,
            7 * mm,
            f"Sahifa {document.page}" if uz else f"Страница {document.page}",
        )
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return path
