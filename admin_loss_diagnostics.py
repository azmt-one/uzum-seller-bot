from __future__ import annotations

import asyncio
import logging
import math
import re
import time
from collections.abc import Mapping, MutableMapping, Sequence
from html import escape, unescape
from io import BytesIO
from typing import Any

from aiogram import Dispatcher, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class AdminLossDiagnosticStates(StatesGroup):
    waiting_for_shop_id = State()


_DIAGNOSTIC_TIMEOUT_SECONDS = 45 * 60
# Shop ID is globally unique in Uzum. A shop-level lock prevents two admins or
# duplicate saved connections from launching the same deep reconciliation at
# the same time and multiplying Seller API traffic.
_ADMIN_LOSS_DIAG_LOCKS: dict[int, asyncio.Lock] = {}
_ADMIN_LOSS_DIAG_TASKS: set[asyncio.Task[None]] = set()
_REGISTERED_DISPATCHERS: set[int] = set()
LOGGER = logging.getLogger("admin_loss_diagnostics")

_DIRECT_MISSING_SOURCES = {"seller_openapi", "manager_cabinet", "mixed"}
_HISTORICAL_SOURCE = "historical_fbo_reconciliation"
_MARKETPLUS_REFERENCE_SOURCE = "market_plus_verified_baseline"
_OFFICIAL_LEFT_OUT_SOURCE = "official_left_out_report"
_SOURCE_MODE_HYBRID = "hybrid"
_SOURCE_MODE_MANAGER = "manager"
_TELEGRAM_DIAGNOSTIC_TEXT_LIMIT = 2800
_HTML_TAG = re.compile(r"</?[A-Za-z][^>]*>")


def _source_mode(value: Any) -> str:
    return (
        _SOURCE_MODE_MANAGER
        if str(value or "").strip().lower() == _SOURCE_MODE_MANAGER
        else _SOURCE_MODE_HYBRID
    )


def _integer(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError, OverflowError):
        return 0


def _number(value: Any) -> float:
    try:
        number = float(str(value or 0).strip().replace(" ", "").replace(",", "."))
    except (TypeError, ValueError, OverflowError):
        return 0.0
    return max(0.0, number) if math.isfinite(number) else 0.0


def _telegram_text_units(value: str) -> int:
    """Count Telegram's UTF-16 text units, including astral emoji pairs."""

    return len(str(value).encode("utf-16-le")) // 2


def _escape_limited(value: str, *, limit: int) -> str:
    """Escape HTML while keeping the rendered source within a hard unit limit."""

    normalized_limit = max(1, int(limit))
    rendered: list[str] = []
    used = 0
    truncated = False
    for character in value:
        escaped = escape(character)
        cost = _telegram_text_units(escaped)
        reserve = 1
        if used + cost + reserve > normalized_limit:
            truncated = True
            break
        rendered.append(escaped)
        used += cost
    if not truncated:
        return "".join(rendered)
    return "".join(rendered) + "…"


def _safe_text(value: Any, *, limit: int = 180) -> str:
    normalized = " ".join(str(value or "").split())
    if not normalized:
        return "none"
    return _escape_limited(normalized, limit=limit)


def _plain_html_line_chunks(line: str, *, limit: int) -> list[str]:
    """Split one oversized line as escaped plain text without losing content."""

    plain = unescape(_HTML_TAG.sub("", str(line)))
    chunks: list[str] = []
    current: list[str] = []
    used = 0
    for character in plain:
        escaped = escape(character)
        cost = _telegram_text_units(escaped)
        if current and used + cost > limit:
            chunks.append("".join(current))
            current = []
            used = 0
        current.append(escaped)
        used += cost
    if current or not chunks:
        chunks.append("".join(current))
    return chunks


def _split_admin_diagnostic_text(
    text: str,
    *,
    limit: int = _TELEGRAM_DIAGNOSTIC_TEXT_LIMIT,
) -> list[str]:
    """Pack complete HTML lines into Telegram-safe diagnostic messages."""

    normalized_limit = max(256, min(int(limit), 4000))
    chunks: list[str] = []
    current = ""
    for line in str(text or "").split("\n"):
        line_parts = (
            [line]
            if _telegram_text_units(line) <= normalized_limit
            else _plain_html_line_chunks(line, limit=normalized_limit)
        )
        for line_part in line_parts:
            candidate = line_part if not current else current + "\n" + line_part
            if _telegram_text_units(candidate) <= normalized_limit:
                current = candidate
                continue
            if current:
                chunks.append(current)
            current = line_part
    if current or not chunks:
        chunks.append(current)
    return chunks


def _yes_no(value: Any) -> str:
    return "✅ да" if bool(value) else "❌ нет"


def _items(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value] if value.strip() else []
    if isinstance(value, Sequence) and not isinstance(value, (bytes, bytearray)):
        return [str(item) for item in value if str(item).strip()]
    return []


def _counts(value: Any) -> str:
    if not isinstance(value, Mapping) or not value:
        return "none"
    parts: list[str] = []
    for key, count in sorted(value.items(), key=lambda item: str(item[0])):
        normalized = _integer(count)
        if normalized > 0:
            parts.append(f"{key}={normalized}")
    return ", ".join(parts) or "none"


def _trusted_historical_base(status: Mapping[str, Any]) -> bool:
    return bool(
        status.get("history_model_supported")
        and status.get("history_sources_loaded")
        and int(status.get("history_formula_version") or 0) >= 7
    )


def _trusted_positive_missing_source(source: Any, status: Mapping[str, Any]) -> bool:
    normalized = str(source or "unavailable")
    if normalized == _OFFICIAL_LEFT_OUT_SOURCE:
        return bool(
            status.get("history_left_out_available")
            and int(status.get("history_left_out_rows") or 0) > 0
            and int(status.get("history_left_out_units") or 0) > 0
        )
    if normalized in _DIRECT_MISSING_SOURCES:
        return True
    if normalized == _MARKETPLUS_REFERENCE_SOURCE:
        return False
    if normalized != _HISTORICAL_SOURCE or not _trusted_historical_base(status):
        return False
    # Partial lower bounds remain visible in the diagnostic workbook, but they
    # are not promoted to the exact client-facing loss count.
    return bool(status.get("history_authoritative"))


def _trusted_zero_missing_source(source: Any, status: Mapping[str, Any]) -> bool:
    normalized = str(source or "unavailable")
    if normalized == _OFFICIAL_LEFT_OUT_SOURCE:
        return False
    if normalized in _DIRECT_MISSING_SOURCES:
        return bool(status.get("missing_data_available"))
    if normalized != _HISTORICAL_SOURCE or not _trusted_historical_base(status):
        return False
    return bool(
        status.get("history_authoritative")
        and status.get("history_zero_authoritative")
        and not status.get("history_partial_verified")
    )


def _trusted_missing_source(source: Any, status: Mapping[str, Any]) -> bool:
    """Compatibility alias: positive-row trust, never zero authorization."""

    return _trusted_positive_missing_source(source, status)


def loss_diagnostic_verdict(
    *,
    lost_skus: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
) -> tuple[str, str]:
    """Return a verdict without turning incomplete history into a false zero."""

    truncated = bool(_items(status.get("truncated_filters")))
    missing_source = str(status.get("missing_source") or "unavailable")
    historical_partial = bool(status.get("history_partial_verified"))
    if missing_source == _OFFICIAL_LEFT_OUT_SOURCE:
        source_incomplete = not bool(
            status.get("history_left_out_parse_complete")
            and status.get("history_left_out_scope_complete")
            and status.get("history_left_out_positive_authoritative")
        )
    else:
        source_incomplete = bool(unavailable_filters) or truncated or historical_partial

    if int(lost_skus) > 0:
        if not _trusted_positive_missing_source(missing_source, status):
            return (
                "failure",
                "Расчётные строки отклонены: точный реестр потерь недоступен",
            )
        if source_incomplete:
            return "warning", "Потери найдены, но проверка завершена частично"
        return "success", "Потери найдены"

    if _integer(status.get("admin_candidate_loss_rows")) > 0:
        return (
            "warning",
            "Расчётные кандидаты найдены; точный реестр не подтверждён",
        )

    if (
        bool(status.get("missing_data_available"))
        and not source_incomplete
        and _trusted_zero_missing_source(missing_source, status)
    ):
        return "success", "Полная проверка завершена: потери не обнаружены"

    return (
        "failure",
        "Точный реестр потерь недоступен — нулевой результат не сформирован",
    )


def build_admin_loss_diagnostic_text(
    *,
    shop_id: int,
    shop_title: str,
    owner_id: int,
    owner_label: str,
    lost_skus: int,
    lost_units: int,
    merged_rows: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
    elapsed_seconds: float,
) -> str:
    verdict_code, verdict = loss_diagnostic_verdict(
        lost_skus=lost_skus,
        status=status,
        unavailable_filters=unavailable_filters,
    )
    verdict_icon = {
        "success": "✅",
        "warning": "⚠️",
        "failure": "❌",
    }[verdict_code]

    truncated = _items(status.get("truncated_filters"))
    unavailable = [str(item) for item in unavailable_filters if str(item).strip()]
    history_error = _safe_text(status.get("history_error"))
    history_strategy = _safe_text(status.get("history_mapping_strategy"))
    cabinet_error = _safe_text(status.get("cabinet_fallback_error"))
    missing_source = _safe_text(status.get("missing_source") or "unavailable")
    formula_version = _integer(status.get("history_formula_version"))
    diagnostic_rows = status.get("stock_counter_diagnostics")
    snapshot_rows = len(diagnostic_rows) if isinstance(diagnostic_rows, list) else 0
    ledger_rows = status.get("history_sku_diagnostics")
    ledger_count = len(ledger_rows) if isinstance(ledger_rows, list) else 0
    candidate_loss_rows = _integer(status.get("admin_candidate_loss_rows"))
    candidate_loss_units = _integer(status.get("admin_candidate_loss_units"))
    rejected_loss_rows = _integer(status.get("admin_rejected_untrusted_loss_rows"))
    manager_only = bool(status.get("manager_only_diagnostic"))
    method_lines = (
        [
            "<b>Режим проверки:</b>",
            (
                "• Полная историческая сверка через подтверждённую "
                "менеджерскую сессию Uzum."
            ),
            (
                "• Персональный Seller API не используется; команда читает "
                "поставки, продажи, остатки, возвраты и компенсации из "
                "менеджерского кабинета."
            ),
            (
                "• Результат этой команды не обновляет клиентские snapshots "
                "и не отправляет клиентские уведомления."
            ),
            "<b>R111 — баланс ответственности FBO:</b>",
            "• База ответственности: <code>quantityAccepted</code>.",
            (
                "• Разрыв = принято FBO − продажи FBO − физический остаток Uzum "
                "− возвраты продавцу − текущие отмены/возвраты покупателей "
                "− подтверждённая компенсация."
            ),
            (
                "• Новая поставка того же SKU сама по себе не стирает старый "
                "разрыв: она одновременно попадает в приёмку и дальнейший учёт."
            ),
        ]
        if manager_only
        else [
            "<b>R111 — баланс ответственности FBO:</b>",
            "• База ответственности: <code>quantityAccepted</code>.",
            (
                "• Разрыв = принято FBO − продажи FBO − физический остаток Uzum "
                "− возвраты продавцу − текущие отмены/возвраты покупателей "
                "− подтверждённая компенсация."
            ),
            (
                "• Новая поставка того же SKU сама по себе не стирает старый "
                "разрыв: она одновременно попадает в приёмку и дальнейший учёт."
            ),
        ]
    )
    history_lines = [
            (
                f"• Формула истории: <b>v{formula_version}</b> · "
                f"источники загружены: {_yes_no(status.get('history_sources_loaded'))} · "
                f"авторитетна: {_yes_no(status.get('history_authoritative'))}."
            ),
            (
                "• Частичный подтверждённый минимум: "
                f"{_yes_no(status.get('history_partial_verified'))}."
            ),
            (
                "• Принято FBO: "
                f"<b>{_integer(status.get('history_flow_shipped_units'))}</b> ед. · "
                "возвраты продавцу: "
                f"<b>{_integer(status.get('history_flow_seller_return_units'))}</b> · "
                "обратный путь покупателя: "
                f"<b>{_integer(status.get('history_flow_finance_reverse_units'))}</b>."
            ),
            (
                "• FBS/DBS исключено из FBO-продаж: "
                f"<b>{_integer(status.get('history_flow_fbs_dbs_sold_units'))}</b> ед."
            ),
        ]
    if str(status.get("missing_source") or "") == _OFFICIAL_LEFT_OUT_SOURCE:
        history_lines = [
            (
                "• Официальный <code>LEFT_OUT_REPORT</code>: "
                f"<b>{_integer(status.get('history_left_out_rows'))}</b> SKU · "
                f"<b>{_integer(status.get('history_left_out_units'))}</b> ед."
            ),
            (
                "• XLSX разобран полностью: "
                f"{_yes_no(status.get('history_left_out_parse_complete'))} · "
                "охват реестра подтверждён: "
                f"{_yes_no(status.get('history_left_out_scope_complete'))}."
            ),
            (
                "• Пустой/отсутствующий LEFT_OUT-файл никогда не используется "
                "как доказательство нулевых потерь."
            ),
        ]

    lines = [
        "🧪 <b>Администраторская диагностика потерь</b>",
        "",
        (
            f"🏪 Магазин: <b>{_safe_text(shop_title or '—', limit=160)}</b> "
            f"(<code>{int(shop_id)}</code>)"
        ),
        (
            f"👤 Подключение: <code>{int(owner_id)}</code> · "
            f"{_safe_text(owner_label or '—', limit=220)}"
        ),
        f"⏱ Время проверки: <b>{max(0.0, float(elapsed_seconds)):.1f} сек.</b>",
        "",
        f"{verdict_icon} <b>{_safe_text(verdict, limit=220)}</b>",
        (
            "• Подтверждено для точного контура: "
            f"<b>{_integer(lost_skus)}</b> SKU · "
            f"<b>{_integer(lost_units)}</b> ед."
        ),
        (
            "• Кандидатов с положительным количеством до строгого фильтра: "
            f"<b>{candidate_loss_rows}</b> SKU · "
            f"<b>{candidate_loss_units}</b> ед. · "
            f"отложено из-за неполного/недоверенного источника: "
            f"<b>{rejected_loss_rows}</b>."
        ),
        f"• Строк клиентского результата: <b>{_integer(merged_rows)}</b>",
        "",
        *method_lines,
        "",
        "<b>Источники и полнота:</b>",
        (
            "• Прямое поле Uzum <code>quantityMissing</code> используется, "
            "когда оно доступно и пригодно."
        ),
        (
            f"• Поле присутствует: {_yes_no(status.get('missing_field_present'))} · "
            f"пригодные значения: {_yes_no(status.get('missing_data_available'))} · "
            f"источник: <code>{missing_source}</code>"
        ),
        *history_lines,
        "",
        "<b>Диагностика текущих счётчиков:</b>",
        (
            "• Расчётные разрывы старой модели исключены из потерь: "
            f"<b>{_integer(status.get('stock_balance_untrusted_gap_rows'))}</b> SKU · "
            f"<b>{_integer(status.get('stock_balance_untrusted_gap_units'))}</b> ед."
        ),
        (
            "• Причины несовместимости: <code>"
            + _safe_text(_counts(status.get("stock_balance_reason_counts")), limit=500)
            + "</code>"
        ),
        "",
        "<b>Автономный снимок:</b>",
        f"• SKU в листе текущих счётчиков: <b>{snapshot_rows}</b>.",
        (
            f"• Строк в полном <code>FBO ledger</code>: <b>{ledger_count}</b>. "
            "В нём видны заявленная отгрузка, фактическая приёмка FBO, "
            "исходящие единицы, остаток, возвраты и расчётный разрыв."
        ),
        (
            "• Excel больше не скрывает положительные кандидаты строгим фильтром; "
            "для каждой строки указан источник и статус подтверждения."
        ),
        "",
        f"Стратегия истории: <code>{history_strategy}</code>",
        f"Код состояния истории: <code>{history_error}</code>",
        f"Ошибка кабинета: <code>{cabinet_error}</code>",
        "Недоступные фильтры: <code>"
        + _safe_text(",".join(unavailable) if unavailable else "none")
        + "</code>",
        "Обрезанные фильтры: <code>"
        + _safe_text(",".join(truncated) if truncated else "none")
        + "</code>",
        "",
        "Клиенту сообщения не отправлялись.",
    ]
    return "\n".join(lines)


def _excel_cell(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "да" if value else "нет"
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else ""
    text = str(value)
    if text.startswith(("=", "+", "-", "@")):
        return "'" + text
    return text


def _row_value(source: Mapping[str, Any], primary: str, *fallbacks: str) -> Any:
    value = source.get(primary)
    if value is not None:
        return value
    for key in fallbacks:
        value = source.get(key)
        if value is not None:
            return value
    return None


def build_admin_loss_diagnostic_workbook(
    *,
    shop_id: int,
    shop_title: str,
    owner_id: int,
    status: Mapping[str, Any],
    loss_rows: Sequence[Mapping[str, Any]] | None = None,
) -> bytes:
    """Build an admin-only loss list and formula-free source snapshot."""

    workbook = Workbook()
    losses = workbook.active
    if losses is None:  # pragma: no cover - openpyxl always creates one
        losses = workbook.create_sheet("Потерянные SKU")
    losses.title = "Потерянные SKU"
    loss_headers = [
        ("product_id", "Product ID"),
        ("sku_id", "SKU ID"),
        ("barcode", "Штрих-код"),
        ("seller_item_code", "Артикул продавца"),
        ("product_title", "Товар"),
        ("sku_title", "Вариант"),
        ("shipped_to_stock", "База ответственности FBO"),
        ("invoice_accepted", "Принято FBO (источник)"),
        ("fbo_sold", "Продано FBO"),
        ("current_stock", "Физический остаток"),
        ("seller_returns", "Возвраты продавцу"),
        ("buyer_reverse_in_transit", "Отмены/возвраты в пути"),
        ("missing", "Потеряно"),
        ("price", "Возмещение за 1 шт."),
        ("estimated_amount", "Оценка суммы"),
        ("missing_source", "Источник"),
        ("diagnostic_status", "Подтверждение"),
    ]
    losses.append([label for _field, label in loss_headers])
    normalized_losses = [row for row in (loss_rows or []) if isinstance(row, Mapping)]
    for source in normalized_losses:
        values: list[Any] = []
        for field, _label in loss_headers:
            if field in {"shipped_to_stock", "invoice_accepted"}:
                value = _row_value(source, field, "accepted")
            elif field == "fbo_sold":
                value = _row_value(source, field, "fbo_net_sold")
            elif field == "buyer_reverse_in_transit":
                value = _row_value(source, field, "buyer_returns_in_transit")
            elif field == "estimated_amount":
                exact_amount = source.get("estimated_amount")
                value = (
                    _number(exact_amount)
                    if exact_amount is not None
                    else _integer(source.get("missing")) * _number(source.get("price"))
                )
            elif field == "missing_source":
                value = _row_value(source, "missing_source", "data_source")
            else:
                value = source.get(field)
            values.append(_excel_cell(value))
        losses.append(values)

    ledger = workbook.create_sheet("FBO ledger")
    ledger_headers = [
        ("sku_key", "Ключ SKU"),
        ("product_id", "Product ID"),
        ("sku_id", "SKU ID"),
        ("barcode", "Штрих-код"),
        ("seller_item_code", "Артикул продавца"),
        ("product_title", "Товар"),
        ("sku_title", "Вариант"),
        ("shipped_to_stock", "База ответственности FBO"),
        ("invoice_accepted", "Принято FBO (источник)"),
        ("total_sold", "quantitySold всего"),
        ("fbs_dbs_sold", "Завершено FBS/DBS"),
        ("fbo_sold", "Продажи FBO"),
        ("current_stock", "Физический остаток"),
        ("seller_returns", "Возвраты продавцу"),
        ("buyer_reverse_in_transit", "Отмены/возвраты в пути"),
        ("compensated", "Компенсировано"),
        ("accounted", "Учтено"),
        ("calculated_missing", "Расчётная потеря"),
        ("surplus", "Излишек"),
        ("complete", "Строка полностью сверена"),
        ("reason", "Причина/статус"),
    ]
    ledger.append([label for _field, label in ledger_headers])
    ledger_rows = status.get("history_sku_diagnostics")
    if not isinstance(ledger_rows, list):
        ledger_rows = []
    for source in ledger_rows:
        if isinstance(source, Mapping):
            ledger.append(
                [_excel_cell(source.get(field)) for field, _label in ledger_headers]
            )

    worksheet = workbook.create_sheet("SKU audit")
    headers = [
        ("sku_key", "Ключ SKU"),
        ("product_id", "Product ID"),
        ("sku_id", "SKU ID"),
        ("barcode", "Штрих-код"),
        ("seller_item_code", "Артикул продавца"),
        ("product_title", "Товар"),
        ("sku_title", "Вариант"),
        ("created", "quantityCreated"),
        ("active", "quantityActive"),
        ("additional", "quantityAdditional"),
        ("photo_studio", "quantityOnPhotoStudio"),
        ("archived", "quantityArchived"),
        ("sold", "quantitySold"),
        ("returned", "quantityReturned"),
        ("defected", "quantityDefected"),
        ("pending", "quantityPending"),
        ("official_missing", "quantityMissing"),
        ("official_missing_present", "Поле missing присутствует"),
        ("current_stock", "Сумма текущих состояний"),
        ("accounted", "Расчёт accounted (аудит)"),
        ("audit_gap", "Расчётный gap (не потеря)"),
        ("complete", "Счётчики полные"),
        ("consistent", "Формула совместима"),
        ("reason", "Причина аудита"),
        ("duplicate_conflict", "Конфликт дублей"),
        ("source_filters", "Фильтры источника"),
    ]
    worksheet.append([label for _field, label in headers])
    rows = status.get("stock_counter_diagnostics")
    if not isinstance(rows, list):
        rows = []
    for source in rows:
        if not isinstance(source, Mapping):
            continue
        values: list[Any] = []
        for field, _label in headers:
            value = source.get(field)
            if (
                field == "source_filters"
                and isinstance(value, Sequence)
                and not isinstance(value, (str, bytes, bytearray))
            ):
                value = ", ".join(str(item) for item in value)
            values.append(_excel_cell(value))
        worksheet.append(values)

    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(color="FFFFFF", bold=True)
    for sheet in (losses, ledger, worksheet):
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        sheet.row_dimensions[1].height = 30

    for column, width in {
        "A": 14,
        "B": 14,
        "C": 20,
        "D": 20,
        "E": 42,
        "F": 28,
        "G": 18,
        "H": 18,
        "I": 18,
        "J": 20,
        "K": 20,
        "L": 24,
        "M": 14,
        "N": 20,
        "O": 20,
        "P": 28,
        "Q": 34,
    }.items():
        losses.column_dimensions[column].width = width

    for column, width in {
        "A": 24,
        "B": 14,
        "C": 14,
        "D": 20,
        "E": 20,
        "F": 42,
        "G": 28,
        "H": 18,
        "I": 18,
        "J": 18,
        "K": 20,
        "L": 18,
        "M": 20,
        "N": 20,
        "O": 24,
        "P": 18,
        "Q": 16,
        "R": 18,
        "S": 14,
        "T": 20,
        "U": 34,
    }.items():
        ledger.column_dimensions[column].width = width

    for column, width in {
        "A": 24,
        "B": 14,
        "C": 14,
        "D": 20,
        "E": 20,
        "F": 42,
        "G": 28,
        "X": 34,
        "Z": 22,
    }.items():
        worksheet.column_dimensions[column].width = width
    for column in range(8, 26):
        letter = get_column_letter(column)
        if letter not in {"X", "Z"}:
            worksheet.column_dimensions[letter].width = 18

    metadata = workbook.create_sheet("Статус")
    metadata.append(["Параметр", "Значение"])
    formula = status.get("history_flow_formula") or (
        "quantityAccepted-fboOutboundUpperBound-currentFboStock-"
        "sellerReturns-currentBuyerReverse-compensated"
    )
    rejected_count = _integer(status.get("admin_rejected_untrusted_loss_rows"))
    confirmed_count = max(0, len(normalized_losses) - rejected_count)
    metadata_rows = [
        ("Shop ID", int(shop_id)),
        ("Магазин", shop_title or "—"),
        ("Владелец подключения", int(owner_id)),
        (
            "Режим диагностики",
            status.get("diagnostic_source_mode") or "seller_api_with_verified_fallback",
        ),
        ("Кандидатов потерь", len(normalized_losses)),
        ("Подтвержденных SKU", confirmed_count),
        ("Отложено строгим фильтром", rejected_count),
        ("SKU в снимке", len(rows)),
        ("SKU в FBO ledger", len(ledger_rows)),
        ("Источник потерь", status.get("missing_source") or "unavailable"),
        ("quantityMissing пригоден", bool(status.get("missing_data_available"))),
        ("Историческая модель допущена", bool(status.get("history_model_supported"))),
        ("История авторитетна", bool(status.get("history_authoritative"))),
        (
            "Частичный подтверждённый минимум",
            bool(status.get("history_partial_verified")),
        ),
        ("Версия исторической формулы", status.get("history_formula_version") or 0),
        ("Формула движения", formula),
        ("Код истории", status.get("history_error") or ""),
        (
            "Важно",
            (
                "R111: клиентский положительный реестр формируется только из "
                "официального LEFT_OUT_REPORT либо другого прямо подтверждённого "
                "источника Uzum. Расчётный FBO-разрыв хранится отдельно и не "
                "выдаётся за подтверждённую потерю. Market Plus остаётся только "
                "QA-сверкой. Пустой LEFT_OUT-файл не разрешает нулевой результат."
            ),
        ),
    ]
    for key, value in metadata_rows:
        metadata.append([key, _excel_cell(value)])
    for cell in metadata[1]:
        cell.fill = header_fill
        cell.font = header_font
    metadata.column_dimensions["A"].width = 44
    metadata.column_dimensions["B"].width = 100
    metadata.freeze_panes = "A2"

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _allowed_sync(runtime: Mapping[str, Any], actor_id: int) -> bool:
    has_permission = runtime["has_admin_permission"]
    return bool(
        has_permission(actor_id, "health.view")
        and has_permission(actor_id, "connections.view")
    )


async def _allowed(runtime: Mapping[str, Any], actor_id: int) -> bool:
    # AccessControl.has performs SQLite reads. Keep them off the aiogram event
    # loop so a busy database cannot freeze unrelated bot updates.
    return bool(await asyncio.to_thread(_allowed_sync, runtime, int(actor_id)))


def _targets(
    runtime: Mapping[str, Any],
    shop_id: int,
    *,
    owner_id: int | None = None,
    manager_only: bool = False,
) -> list[dict[str, Any]]:
    connection = runtime["db"].connect()
    try:
        if manager_only:
            rows = connection.execute(
                """
                SELECT u.telegram_id, u.username, u.first_name,
                       COALESCE(s.title, '—') AS shop_title
                FROM shop_connection_modes AS mode
                JOIN users AS u
                  ON u.telegram_id = mode.telegram_id
                LEFT JOIN shops AS s
                  ON s.telegram_id = mode.telegram_id
                 AND s.shop_id = mode.shop_id
                WHERE mode.shop_id = ?
                  AND mode.mode = 'manager'
                  AND (? IS NULL OR u.telegram_id = ?)
                ORDER BY
                  CASE WHEN u.default_shop_id = mode.shop_id THEN 0 ELSE 1 END,
                  mode.updated_at DESC,
                  u.telegram_id
                """,
                (
                    int(shop_id),
                    int(owner_id) if owner_id is not None else None,
                    int(owner_id) if owner_id is not None else None,
                ),
            ).fetchall()
            return [dict(row) for row in rows]
        rows = connection.execute(
            """
            SELECT u.telegram_id, u.username, u.first_name,
                   COALESCE(s.title, '—') AS shop_title
            FROM users AS u
            LEFT JOIN shops AS s
              ON s.telegram_id = u.telegram_id AND s.shop_id = ?
            WHERE TRIM(COALESCE(u.uzum_token_encrypted, '')) <> ''
              AND (s.shop_id IS NOT NULL OR u.default_shop_id = ?)
              AND (? IS NULL OR u.telegram_id = ?)
            ORDER BY
              CASE WHEN u.default_shop_id = ? THEN 0 ELSE 1 END,
              u.updated_at DESC,
              u.telegram_id
            """,
            (
                int(shop_id),
                int(shop_id),
                int(owner_id) if owner_id is not None else None,
                int(owner_id) if owner_id is not None else None,
                int(shop_id),
            ),
        ).fetchall()
        return [dict(row) for row in rows]
    finally:
        connection.close()


def _owner_label(target: Mapping[str, Any]) -> str:
    username = str(target.get("username") or "").strip().lstrip("@")
    first_name = str(target.get("first_name") or "").strip()
    parts = [f"@{username}"] if username else []
    if first_name:
        parts.append(first_name)
    return " · ".join(parts) or "без имени"


def _retry_markup(
    shop_id: int,
    owner_id: int,
    *,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> InlineKeyboardMarkup:
    prefix = (
        "admin_loss_diag_manager"
        if _source_mode(source_mode) == _SOURCE_MODE_MANAGER
        else "admin_loss_diag"
    )
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🔄 Повторить диагностику",
                    callback_data=f"{prefix}:{int(shop_id)}:{int(owner_id)}",
                )
            ]
        ]
    )


async def _send_snapshot(
    message: Message,
    *,
    shop_id: int,
    content: bytes,
) -> bool:
    document = BufferedInputFile(
        content,
        filename=f"loss_diagnostic_{int(shop_id)}.xlsx",
    )
    await message.answer_document(
        document,
        caption=(
            "📎 Администраторский Excel: положительные кандидаты потерь, "
            "статус их подтверждения и исходное движение по каждому SKU."
        ),
    )
    return True


async def _send_admin_diagnostic_text(
    answer_message: Any,
    message: Message,
    text: str,
    *,
    reply_markup: InlineKeyboardMarkup,
) -> int:
    """Deliver the complete admin diagnostic without crossing Telegram limits."""

    chunks = _split_admin_diagnostic_text(text)
    for index, chunk in enumerate(chunks):
        if index == len(chunks) - 1:
            await answer_message(message, chunk, reply_markup=reply_markup)
        else:
            await answer_message(message, chunk)
    return len(chunks)


async def _prompt(
    runtime: Mapping[str, Any],
    message: Message,
    state: FSMContext,
    actor_id: int,
) -> None:
    await state.set_state(AdminLossDiagnosticStates.waiting_for_shop_id)
    try:
        await runtime["answer_message"](
            message,
            "🧪 <b>Диагностика потерь</b>\n\n"
            "Отправьте Shop ID цифрами, например: <code>41000</code>.\n"
            "Бот проверит движение FBO через Seller OpenAPI и приложит Excel "
            "с исходными данными. Клиенту ничего не отправляется.",
            reply_markup=runtime["cancel_input_menu_for_user"](actor_id),
        )
    except asyncio.CancelledError:
        await state.clear()
        raise
    except Exception:
        await state.clear()
        raise


def _finish_scheduled(task: asyncio.Task[None]) -> None:
    _ADMIN_LOSS_DIAG_TASKS.discard(task)
    if task.cancelled():
        return
    try:
        task.result()
    except Exception:
        LOGGER.exception("Admin loss diagnostic background task crashed")


def _schedule(
    runtime: Mapping[str, Any],
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
    normalized_mode = _source_mode(source_mode)
    task = asyncio.create_task(
        _run(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=shop_id,
            requested_owner_id=requested_owner_id,
            source_mode=normalized_mode,
        ),
        # request_priority() recognizes deep/report/reconciliation task names
        # and assigns priority 30 instead of competing with foreground actions.
        name=(
            f"deep-loss-diagnostic:{normalized_mode}:{int(shop_id)}:"
            f"{int(requested_owner_id or 0)}"
        ),
    )
    _ADMIN_LOSS_DIAG_TASKS.add(task)
    task.add_done_callback(_finish_scheduled)


def _network_failure_hint(error: BaseException) -> str:
    error_name = type(error).__name__
    text = str(error).lower()
    if error_name == "UzumNetworkUnavailableError" or "name resolution" in text:
        return (
            "\n\n🌐 Seller API недоступен с сервера после автоматических "
            "повторов. Если в деталях есть <code>name resolution</code>, это "
            "DNS/сеть BotHost, а не расчёт потерь."
        )
    if error_name in {"ConnectError", "ConnectTimeout", "ReadTimeout", "ReadError"}:
        return "\n\n🌐 Временная сетевая ошибка Seller API; автоповторы исчерпаны."
    return ""


async def _load_manager_only_loss_rows(
    runtime: Mapping[str, Any],
    shop_id: int,
    *,
    telegram_id: int,
    force_refresh: bool = True,
) -> tuple[list[dict[str, Any]], list[str], dict[str, Any]]:
    """Reconcile full manager-cabinet history without Seller API/cache writes."""

    if not runtime["cabinet_loss_access_enabled_for_shop"](
        int(telegram_id),
        int(shop_id),
    ):
        raise RuntimeError("manager_connection_required_for_shop")
    cabinet = runtime["get_fbo_cabinet_client"]()
    if cabinet is None:
        raise RuntimeError("manager_session_missing")

    filters = ("ALL", "ARCHIVED")
    pages_per_filter = min(
        int(runtime["LOSS_REPORT_MAX_PAGES"]),
        max(1, int(runtime["LOSS_REPORT_MAX_REQUESTS"]) // len(filters)),
    )
    merged: dict[str, dict[str, Any]] = {}
    history_products: list[Any] = []
    unavailable_filters: list[str] = []
    first_error: Exception | None = None
    successful_filters = 0
    scan_status = runtime["new_loss_scan_status"]()
    scan_status.update(
        {
            "manager_connection_enabled": True,
            "cabinet_fallback_attempted": True,
            "manager_only_diagnostic": True,
            "diagnostic_source_mode": "manager_cabinet_historical",
            "seller_api_attempted": False,
            "seller_api_unavailable": True,
            "history_attempted": False,
            "history_scan_skipped_reason": "",
            "history_mapping_strategy": "manager_cabinet_full_history_pending",
            "history_error": "",
        }
    )
    cabinet_error_type = runtime["CabinetApiError"]

    for cabinet_filter in filters:
        try:
            products = await runtime["load_cabinet_loss_products"](
                cabinet,
                int(shop_id),
                max_pages=pages_per_filter,
                page_size=100,
                product_filter=cabinet_filter,
            )
            successful_filters += 1
            history_products.extend(products)
            LOGGER.info(
                "Manager-only loss diagnostic shop=%s filter=%s products=%s "
                "max_pages=%s",
                shop_id,
                cabinet_filter,
                len(products),
                pages_per_filter,
            )
            runtime["merge_loss_products"](
                products,
                cabinet_filter,
                source="manager_cabinet",
                language="ru",
                merged=merged,
                scan_status=scan_status,
                row_key=runtime["_loss_row_key"],
                quantity=runtime["_loss_qty"],
            )
        except Exception as error:  # noqa: BLE001 -- independent source boundary; unavailable filter recorded
            first_error = first_error or error
            unavailable_filter = f"CABINET_{cabinet_filter}"
            if unavailable_filter not in unavailable_filters:
                unavailable_filters.append(unavailable_filter)
            if isinstance(error, cabinet_error_type):
                status_code = int(getattr(error, "status", 0) or 0)
                error_code = str(getattr(error, "code", "") or "error")
                scan_status["cabinet_fallback_error"] = (
                    f"cabinet_{status_code}_{error_code}"
                )
                LOGGER.warning(
                    "Manager-only loss diagnostic unavailable shop=%s "
                    "filter=%s status=%s code=%s",
                    shop_id,
                    cabinet_filter,
                    status_code,
                    error_code,
                )
                if status_code in {401, 403, 404}:
                    break
                continue
            scan_status["cabinet_fallback_error"] = type(error).__name__
            LOGGER.warning(
                "Manager-only loss diagnostic failed shop=%s filter=%s "
                "error_type=%s",
                shop_id,
                cabinet_filter,
                type(error).__name__,
            )
            break

    if successful_filters == 0 and first_error is not None:
        scan_status["manager_product_scan_error"] = type(first_error).__name__

    cabinet_rows = int(scan_status.get("cabinet_sku_rows_scanned") or 0)
    cabinet_field_rows = int(scan_status.get("cabinet_missing_field_rows") or 0)
    complete_missing_scope = bool(
        cabinet_rows > 0 and cabinet_field_rows == cabinet_rows
    )
    scan_status["manager_missing_scope_complete"] = complete_missing_scope

    unavailable_filters = await runtime["merge_historical_fbo_report"](
        cabinet,
        int(shop_id),
        history_products,
        scan_status,
        merged,
        runtime["_loss_row_key"],
        successful_filters=int(successful_filters),
        total_filters=len(filters),
        unavailable_filters=list(unavailable_filters),
        cabinet_client=None,
    )
    historical_evidence_available = bool(
        scan_status.get("history_authoritative")
        or (
            scan_status.get("history_available")
            and scan_status.get("history_partial_verified")
            and int(scan_status.get("history_candidate_rows") or 0) > 0
        )
    )
    scan_status["manager_history_evidence_available"] = (
        historical_evidence_available
    )
    if not historical_evidence_available:
        marker = "MANAGER_HISTORY_INCOMPLETE"
        if marker not in unavailable_filters:
            unavailable_filters.append(marker)
    if not complete_missing_scope and not historical_evidence_available:
        marker = "CABINET_QUANTITY_MISSING_INCOMPLETE"
        if marker not in unavailable_filters:
            unavailable_filters.append(marker)

    rows = list(merged.values())
    scan_status["successful_filters"] = int(successful_filters)
    scan_status["total_filters"] = len(filters)
    scan_status["unavailable_filters"] = list(unavailable_filters)
    runtime["finalize_loss_scan"](
        rows,
        scan_status=scan_status,
        shop_id=int(shop_id),
        filters=filters,
        unavailable_filters=unavailable_filters,
        force_refresh=force_refresh,
        quantity=runtime["_loss_qty"],
    )
    scan_status["loss_truth_snapshot"] = runtime["_build_loss_truth_snapshot"](
        rows,
        scan_status=scan_status,
        shop_id=int(shop_id),
        telegram_id=int(telegram_id),
        unavailable_filters=unavailable_filters,
        kind="loss",
    )
    return rows, unavailable_filters, scan_status


async def _run(
    runtime: Mapping[str, Any],
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
    normalized_mode = _source_mode(source_mode)
    manager_only = normalized_mode == _SOURCE_MODE_MANAGER
    answer_message = runtime["answer_message"]
    admin_menu = runtime["admin_menu_for_user"]
    targets = await asyncio.to_thread(
        _targets,
        runtime,
        int(shop_id),
        owner_id=requested_owner_id,
        manager_only=manager_only,
    )

    if not targets:
        suffix = (
            f" у пользователя <code>{int(requested_owner_id)}</code>"
            if requested_owner_id is not None
            else ""
        )
        await answer_message(
            message,
            f"❌ Магазин <code>{int(shop_id)}</code>{suffix} не найден "
            + (
                "среди подтверждённых менеджерских подключений."
                if manager_only
                else "среди сохранённых API-подключений."
            ),
            reply_markup=admin_menu(actor_id),
        )
        return

    if len(targets) > 1 and requested_owner_id is None:
        command_name = "loss_diag_manager" if manager_only else "loss_diag"
        choices: list[str] = []
        for target in targets[:20]:
            target_owner_id = int(target["telegram_id"])
            choices.append(
                f"• <code>{target_owner_id}</code> · {escape(_owner_label(target))}\n"
                f"  <code>/{command_name} {int(shop_id)} {target_owner_id}</code>"
            )
        await answer_message(
            message,
            "⚠️ Этот Shop ID сохранён у нескольких пользователей. "
            "Выберите нужное подключение:\n\n" + "\n".join(choices),
            reply_markup=admin_menu(actor_id),
        )
        return

    target = targets[0]
    owner_id = int(target["telegram_id"])
    lock_key = int(shop_id)
    lock = _ADMIN_LOSS_DIAG_LOCKS.setdefault(lock_key, asyncio.Lock())
    if lock.locked():
        await answer_message(
            message,
            "⏳ Диагностика этого магазина уже выполняется. Дождитесь результата.",
            reply_markup=admin_menu(actor_id),
        )
        return

    try:
        async with lock:
            await answer_message(
                message,
                f"⏳ Проверка магазина <code>{int(shop_id)}</code> запущена "
                "в фоновом режиме. Можно продолжать пользоваться ботом.\n\n"
                + (
                    "Источник: только подтверждённая менеджерская сессия; "
                    "Seller API не используется, полная история движения "
                    "сверяется через кабинет.\n\n"
                    if manager_only
                    else ""
                )
                + "Итог и Excel-список появятся здесь автоматически. Повторных "
                "уведомлений во время проверки не будет.",
                reply_markup=admin_menu(actor_id),
            )
            started = time.monotonic()
            try:
                if manager_only:
                    rows, unavailable_filters, status = await asyncio.wait_for(
                        _load_manager_only_loss_rows(
                            runtime,
                            int(shop_id),
                            telegram_id=owner_id,
                            force_refresh=True,
                        ),
                        timeout=_DIAGNOSTIC_TIMEOUT_SECONDS,
                    )
                else:
                    client = await asyncio.to_thread(
                        runtime["get_uzum_for_user"],
                        owner_id,
                    )
                    if client is None:
                        raise RuntimeError("saved_api_token_missing")

                    rows, unavailable_filters = await asyncio.wait_for(
                        runtime["_load_all_time_loss_rows"](
                            client,
                            int(shop_id),
                            telegram_id=owner_id,
                            force_refresh=True,
                        ),
                        timeout=_DIAGNOSTIC_TIMEOUT_SECONDS,
                    )
                    status = runtime["_loss_report_scan_status"](
                        client,
                        int(shop_id),
                        telegram_id=owner_id,
                    )
                quantity = runtime["_loss_qty"]
                reported_loss_rows = [
                    row for row in rows if _integer(quantity(row, "missing")) > 0
                ]
                diagnostic_loss_rows: list[dict[str, Any]] = []
                lost_rows: list[Mapping[str, Any]] = []
                for row in reported_loss_rows:
                    source = (
                        row.get("missing_source")
                        or row.get("data_source")
                        or ""
                    )
                    trusted = _trusted_positive_missing_source(source, status)
                    if str(source) == _HISTORICAL_SOURCE:
                        trusted = bool(
                            trusted
                            and row.get("reconciliation_complete")
                            and row.get("claim_eligible")
                            and row.get("confirmed_loss") is not False
                        )
                    annotated = dict(row)
                    annotated["diagnostic_status"] = (
                        "подтверждено"
                        if trusted
                        else (
                            "расчётный кандидат — не точная потеря"
                            if str(source) == _HISTORICAL_SOURCE
                            else "кандидат — источник неполный/недоверенный"
                        )
                    )
                    diagnostic_loss_rows.append(annotated)
                    if trusted:
                        lost_rows.append(row)

                rejected_loss_rows = len(reported_loss_rows) - len(lost_rows)
                status["admin_candidate_loss_rows"] = len(reported_loss_rows)
                status["admin_candidate_loss_units"] = sum(
                    _integer(quantity(row, "missing"))
                    for row in reported_loss_rows
                )
                status["admin_rejected_untrusted_loss_rows"] = rejected_loss_rows
                if rejected_loss_rows:
                    LOGGER.warning(
                        "Admin loss diagnostic kept untrusted candidates visible "
                        "actor=%s owner=%s shop=%s rows=%s source=%s",
                        actor_id,
                        owner_id,
                        shop_id,
                        rejected_loss_rows,
                        str(status.get("missing_source") or "unavailable"),
                    )

                lost_units = sum(
                    _integer(quantity(row, "missing")) for row in lost_rows
                )
                elapsed = time.monotonic() - started
                text = build_admin_loss_diagnostic_text(
                    shop_id=int(shop_id),
                    shop_title=str(target.get("shop_title") or "—"),
                    owner_id=owner_id,
                    owner_label=_owner_label(target),
                    lost_skus=len(lost_rows),
                    lost_units=lost_units,
                    merged_rows=len(rows),
                    status=status,
                    unavailable_filters=unavailable_filters,
                    elapsed_seconds=elapsed,
                )

                # openpyxl workbook creation is CPU/file-format work and can be
                # substantial for thousands of ledger rows. Never block the
                # aiogram event loop with it.
                snapshot = await asyncio.to_thread(
                    build_admin_loss_diagnostic_workbook,
                    shop_id=int(shop_id),
                    shop_title=str(target.get("shop_title") or "—"),
                    owner_id=owner_id,
                    status=status,
                    loss_rows=diagnostic_loss_rows,
                )
                snapshot_rows_value = status.get("stock_counter_diagnostics")
                snapshot_rows = (
                    len(snapshot_rows_value)
                    if isinstance(snapshot_rows_value, list)
                    else 0
                )

                # Audit logging is synchronous SQLite I/O; move it off-loop.
                await asyncio.to_thread(
                    runtime["access_control"].audit,
                    actor_id=actor_id,
                    action="loss.diagnostic",
                    target_type="shop",
                    target_id=str(int(shop_id)),
                    details={
                        "owner_id": owner_id,
                        "source_mode": normalized_mode,
                        "candidate_loss_rows": len(reported_loss_rows),
                        "lost_skus": len(lost_rows),
                        "lost_units": lost_units,
                        "rejected_untrusted_loss_rows": rejected_loss_rows,
                        "history_authoritative": bool(status.get("history_authoritative")),
                        "history_partial_verified": bool(status.get("history_partial_verified")),
                        "history_error": str(status.get("history_error") or ""),
                        "snapshot_rows": snapshot_rows,
                        "unavailable_filters": list(unavailable_filters),
                    },
                )

                LOGGER.info(
                    "Admin loss diagnostic completed actor=%s owner=%s shop=%s mode=%s "
                    "candidate_skus=%s trusted_skus=%s lost_units=%s snapshot_rows=%s "
                    "history_formula=%s authoritative=%s partial=%s error=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                    normalized_mode,
                    len(reported_loss_rows),
                    len(lost_rows),
                    lost_units,
                    snapshot_rows,
                    _integer(status.get("history_formula_version")),
                    bool(status.get("history_authoritative")),
                    bool(status.get("history_partial_verified")),
                    str(status.get("history_error") or "none"),
                )
                diagnostic_chunks = await _send_admin_diagnostic_text(
                    answer_message,
                    message,
                    text,
                    reply_markup=_retry_markup(
                        int(shop_id),
                        owner_id,
                        source_mode=normalized_mode,
                    ),
                )
                LOGGER.info(
                    "Admin loss diagnostic text delivered actor=%s owner=%s "
                    "shop=%s chunks=%s utf16_units=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                    diagnostic_chunks,
                    _telegram_text_units(text),
                )
                try:
                    await _send_snapshot(
                        message,
                        shop_id=int(shop_id),
                        content=snapshot,
                    )
                except Exception:
                    LOGGER.warning(
                        "Admin loss diagnostic snapshot delivery failed "
                        "actor=%s owner=%s shop=%s",
                        actor_id,
                        owner_id,
                        shop_id,
                        exc_info=True,
                    )
            except asyncio.TimeoutError:
                LOGGER.warning(
                    "Admin loss diagnostic hard timeout actor=%s owner=%s shop=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                )
                await answer_message(
                    message,
                    "❌ Диагностика не завершилась за 45 минут. "
                    "Это аварийный предел; уже сохранённые immutable detail-данные "
                    "не будут загружаться заново при повторе. Клиенту сообщения "
                    "не отправлялись.",
                    reply_markup=_retry_markup(
                        int(shop_id),
                        owner_id,
                        source_mode=normalized_mode,
                    ),
                )
            except asyncio.CancelledError:
                LOGGER.info(
                    "Admin loss diagnostic cancelled actor=%s owner=%s shop=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                )
                raise
            except Exception as error:
                LOGGER.exception(
                    "Admin loss diagnostic failed actor=%s owner=%s shop=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                )
                status_code = getattr(error, "status", None)
                status_text = (
                    f" · HTTP {int(status_code)}"
                    if isinstance(status_code, int)
                    else ""
                )
                safe_error = _safe_text(
                    runtime["redact_sensitive"](error, limit=220),
                    limit=900,
                )
                await answer_message(
                    message,
                    "❌ <b>Диагностика не выполнена</b>\n\n"
                    f"Ошибка: <code>{escape(type(error).__name__)}</code>"
                    f"{status_text}\n"
                    f"Детали: <code>{safe_error}</code>"
                    f"{_network_failure_hint(error)}\n\n"
                    "Клиенту сообщения не отправлялись.",
                    reply_markup=_retry_markup(
                        int(shop_id),
                        owner_id,
                        source_mode=normalized_mode,
                    ),
                )
    finally:
        current = _ADMIN_LOSS_DIAG_LOCKS.get(lock_key)
        if current is lock and not lock.locked():
            _ADMIN_LOSS_DIAG_LOCKS.pop(lock_key, None)


def register_admin_loss_diagnostics(runtime: MutableMapping[str, Any]) -> None:
    """Register aiogram 3 handlers; runtime functions are resolved lazily."""

    dispatcher = runtime["dp"]
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    dispatcher_key = id(dispatcher)
    if dispatcher_key in _REGISTERED_DISPATCHERS:
        return

    @dispatcher.message(Command("loss_diag"))
    async def command(message: Message, state: FSMContext) -> None:
        actor_id = int(
            await asyncio.to_thread(runtime["upsert_from_message"], message)
        )
        if not await _allowed(runtime, actor_id):
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return

        args = runtime["parse_args"](message.text or "").split()
        if not args:
            await _prompt(runtime, message, state, actor_id)
            return
        if (
            len(args) > 2
            or not args[0].isdigit()
            or int(args[0]) <= 0
            or (len(args) == 2 and (not args[1].isdigit() or int(args[1]) <= 0))
        ):
            await runtime["answer_message"](
                message,
                "Формат: <code>/loss_diag SHOP_ID</code> или "
                "<code>/loss_diag SHOP_ID TELEGRAM_ID</code>.",
                reply_markup=runtime["admin_menu_for_user"](actor_id),
            )
            return

        await state.clear()
        _schedule(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=int(args[0]),
            requested_owner_id=int(args[1]) if len(args) == 2 else None,
        )

    @dispatcher.message(Command("loss_diag_manager"))
    async def manager_command(message: Message, state: FSMContext) -> None:
        actor_id = int(
            await asyncio.to_thread(runtime["upsert_from_message"], message)
        )
        if not await _allowed(runtime, actor_id):
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return

        args = runtime["parse_args"](message.text or "").split()
        if (
            not args
            or len(args) > 2
            or not args[0].isdigit()
            or int(args[0]) <= 0
            or (len(args) == 2 and (not args[1].isdigit() or int(args[1]) <= 0))
        ):
            await runtime["answer_message"](
                message,
                "Формат: <code>/loss_diag_manager SHOP_ID</code> или "
                "<code>/loss_diag_manager SHOP_ID TELEGRAM_ID</code>.\n\n"
                "Команда использует только подтверждённую менеджерскую сессию; "
                "Seller API не вызывается, полная история движения сверяется "
                "через кабинет.",
                reply_markup=runtime["admin_menu_for_user"](actor_id),
            )
            return

        await state.clear()
        _schedule(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=int(args[0]),
            requested_owner_id=int(args[1]) if len(args) == 2 else None,
            source_mode=_SOURCE_MODE_MANAGER,
        )

    @dispatcher.message(
        F.text.in_({"🧪 Диагностика потерь", "🧪 Yo‘qotish diagnostikasi"})
    )
    async def button(message: Message, state: FSMContext) -> None:
        actor_id = int(
            await asyncio.to_thread(runtime["upsert_from_message"], message)
        )
        if not await _allowed(runtime, actor_id):
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return
        await _prompt(runtime, message, state, actor_id)

    @dispatcher.message(AdminLossDiagnosticStates.waiting_for_shop_id, F.text)
    async def shop_input(message: Message, state: FSMContext) -> None:
        actor_id = int(
            await asyncio.to_thread(runtime["upsert_from_message"], message)
        )
        if not await _allowed(runtime, actor_id):
            await state.clear()
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return
        value = str(message.text or "").strip()
        if not value.isdigit() or int(value) <= 0:
            await runtime["answer_message"](
                message,
                "Введите только Shop ID цифрами, например: <code>41000</code>.",
                reply_markup=runtime["cancel_input_menu_for_user"](actor_id),
            )
            return

        await state.clear()
        _schedule(runtime, message, actor_id=actor_id, shop_id=int(value))

    @dispatcher.callback_query(F.data.startswith("admin_loss_diag:"))
    @dispatcher.callback_query(F.data.startswith("admin_loss_diag_manager:"))
    async def retry(callback: CallbackQuery) -> None:
        actor_id = int(callback.from_user.id) if callback.from_user else 0
        if not await _allowed(runtime, actor_id):
            await callback.answer("Недостаточно прав", show_alert=True)
            return
        parts = str(callback.data or "").split(":")
        if (
            len(parts) != 3
            or not parts[1].isdigit()
            or not parts[2].isdigit()
            or int(parts[1]) <= 0
            or int(parts[2]) <= 0
        ):
            await callback.answer("Некорректная команда", show_alert=True)
            return
        if not isinstance(callback.message, Message):
            await callback.answer("Исходное сообщение уже недоступно", show_alert=True)
            return
        await callback.answer("Запускаю диагностику")
        retry_mode = (
            _SOURCE_MODE_MANAGER
            if parts[0] == "admin_loss_diag_manager"
            else _SOURCE_MODE_HYBRID
        )
        _schedule(
            runtime,
            callback.message,
            actor_id=actor_id,
            shop_id=int(parts[1]),
            requested_owner_id=int(parts[2]),
            source_mode=retry_mode,
        )

    # Mark registration only after every decorator above succeeded. A partial
    # registration error can therefore be retried instead of becoming sticky.
    _REGISTERED_DISPATCHERS.add(dispatcher_key)
    LOGGER.info(
        "LOSS_DIAGNOSTICS_R113_LOADED: background_hard_timeout=45m "
        "deep_scheduler_priority=True workbook_off_event_loop=True "
        "sqlite_reads_off_event_loop=True shop_global_lock=True "
        "r75_ledger_fields=True partial_positive_safe=True "
        "admin_candidates_visible=True marketplus_qa_only=True "
        "official_left_out_positive=True official_left_out_zero=False "
        "quantity_accepted_custody=True truth_layers=True "
        "exact_estimated_amount=True manager_only_command=True "
        "manager_full_history=True manager_direct_missing_only=False "
        "manager_only_cache_writes=False telegram_safe_chunks=True "
        "telegram_chunk_utf16_limit=2800"
    )
