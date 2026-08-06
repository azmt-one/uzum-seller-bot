from __future__ import annotations

import asyncio
import base64
import hashlib
import hmac
import json
import logging
import math
import os
import random
import sqlite3
import tempfile
import threading
import time
import urllib.error
import urllib.request
from datetime import date, datetime, time as dt_time, timedelta, timezone
from html import escape
from urllib.parse import urlencode, urlparse
from pathlib import Path
from typing import Any, Iterable

from aiogram import BaseMiddleware, Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest, TelegramForbiddenError
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import CallbackQuery, FSInputFile, InlineKeyboardButton, InlineKeyboardMarkup, KeyboardButton, Message, ReplyKeyboardMarkup
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from db import Database, TokenCipher
from seller_pdf_report import build_seller_detail_pdf, build_seller_pdf_report
from seller_reports import (
    build_claim_pdf,
    build_compensation_workbook,
    build_daily_finance_pdf,
    build_daily_finance_workbook,
    build_stock_products_pdf,
    prepare_compensation_rows,
    prepare_stock_product_rows,
)
from review_auto_reply import (
    apply_review_reply_tone,
    build_review_auto_reply_notification,
    detect_review_language,
    load_review_reply_preferences,
    reconcile_stale_review_auto_reply_publish,
    recent_review_reply_texts,
    review_auto_reply_claim_is_stale,
    review_has_negative_cue,
    review_reply_is_near_duplicate,
    review_reply_is_safe,
    review_reply_topic,
)
from subscription_automation import (
    build_reminder_draft,
    parse_reminder_days,
    select_milestone,
)
from formatters import (
    clean_num,
    compact_json_preview,
    excel_value,
    extract_items,
    flatten_sku_rows,
    format_order_line,
    format_product_line,
    format_shop_line,
    format_sku_stock_line,
    localized_product_title,
    localized_sku_title,
    pick,
    safe,
    status_display,
)
from loss_monitoring import (
    empty_loss_report_text as _empty_loss_report_text,
    finalize_loss_scan,
    loss_report_source_note,
    loss_rows_from_snapshot as _loss_rows_from_snapshot,
    merge_loss_products,
    new_loss_scan_status,
    preserve_unavailable_quantities,
    stock_balance_source_note,
)
from loss_history import load_historical_fbo_losses
from uzum_client import UzumClient
from uzum_cabinet import (
    CabinetApiError,
    SlotUnavailableError,
    UzumCabinetClient,
    filter_time_slots,
    parse_slot_datetime,
    same_slot_time,
)
from uzum_finance import (
    build_stock_records,
    expense_display_name,
    expense_display_source,
    expense_items,
    parse_api_datetime,
    return_reminder_bucket,
    summarize_expenses,
    supply_reminder_bucket,
)
from uzum_reviews import (
    build_review_list_payload,
    build_review_reply_payload,
    extract_review_items,
    review_list_candidates,
    review_reply_candidates,
    review_text_sections,
)
from app.access_control import AccessControl
from app.analytics import product_metrics_snapshot, record_event
from app.artifacts import (
    artifact_path,
    enforce_private_file,
    private_artifact_workspace,
)
from app.connection_notifications import build_connection_admin_notice
from app.metrics import ApiMetrics
from app.observability import BackgroundSupervisor, persist_worker_state
from app.pdf_support import (
    resolve_pdf_font_paths,
    validate_pdf_file,
    validate_xlsx_file,
)
from app.release_r34 import (
    apply_release_migrations,
    consume_confirmation,
    create_web_nonce,
    durable_fbs_snapshot,
    issue_confirmation,
    loss_event_revision_key,
)
from app.request_scheduler import PriorityRequestScheduler, request_priority
from app.security import (
    classify_client_error,
    excel_safe_data,
    excel_safe_text,
    log_exception_with_id,
    redact_sensitive,
)
from app.stock_availability import (
    annotate_stock_availability,
    stock_availability_label,
    stock_availability_rank,
    stock_physical_quantity,
    stock_restriction_reason,
    stock_sale_eligible,
    stock_sellable_quantity,
)

# --- Самостоятельный генератор управленческого Excel-отчёта ---
NAVY = "17365D"
BLUE = "5B9BD5"
LIGHT_BLUE = "D9EAF7"
GREEN = "70AD47"
LIGHT_GREEN = "E2F0D9"
AMBER = "FFC000"
LIGHT_AMBER = "FFF2CC"
RED = "C00000"
LIGHT_RED = "FCE4D6"
GRAY = "F2F2F2"
WHITE = "FFFFFF"
THIN_GRAY = Side(style="thin", color="D9E1F2")


def schema_once(function: Any) -> Any:
    """Run one schema initializer once per process, retrying after failure."""

    completed = False
    lock = threading.Lock()

    def wrapper(*args: Any, **kwargs: Any) -> Any:
        nonlocal completed
        if completed:
            return None
        with lock:
            if completed:
                return None
            result = function(*args, **kwargs)
            completed = True
            return result

    wrapper.__name__ = getattr(function, "__name__", "schema_initializer")
    wrapper.__doc__ = getattr(function, "__doc__", None)
    return wrapper


def _t(lang: str, ru: str, uz: str) -> str:
    return uz if str(lang).lower() == "uz" else ru


def _sheet_name(lang: str, ru: str, uz: str) -> str:
    return _t(lang, ru, uz)[:31]


def _safe_table_name(value: str) -> str:
    result = "".join(ch if ch.isalnum() else "_" for ch in value)
    if not result or result[0].isdigit():
        result = "T_" + result
    return result[:250]


def _title(ws, text: str, *, end_col: int = 12) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    cell = ws.cell(1, 1, text)
    cell.font = Font(size=18, bold=True, color=WHITE)
    cell.fill = PatternFill("solid", fgColor=NAVY)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30


def _header(ws, row: int, start_col: int, end_col: int) -> None:
    for cell in ws[row][start_col - 1:end_col]:
        cell.font = Font(bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=THIN_GRAY)
    ws.row_dimensions[row].height = 34


def _style_body(ws, start_row: int, end_row: int, start_col: int, end_col: int) -> None:
    if end_row < start_row:
        return
    for row in ws.iter_rows(
        min_row=start_row,
        max_row=end_row,
        min_col=start_col,
        max_col=end_col,
    ):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=THIN_GRAY)


def _add_table(ws, start_row: int, end_row: int, end_col: int, name: str) -> None:
    if end_row <= start_row:
        return
    ref = f"A{start_row}:{ws.cell(start_row, end_col).column_letter}{end_row}"
    table = Table(displayName=_safe_table_name(name), ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)


def _autowidth(ws, *, max_width: int = 42) -> None:
    for index, column in enumerate(ws.columns, start=1):
        letter = get_column_letter(index)
        length = 0
        for cell in column:
            value = cell.value
            if value is None:
                continue
            text = str(value)
            length = max(length, max((len(x) for x in text.splitlines()), default=0))
        ws.column_dimensions[letter].width = min(max(length + 2, 10), max_width)


def _money(ws, columns: Iterable[str], start_row: int = 2) -> None:
    for column in columns:
        for cell in ws[column][start_row - 1:]:
            cell.number_format = '#,##0'


def _percent(ws, columns: Iterable[str], start_row: int = 2) -> None:
    for column in columns:
        for cell in ws[column][start_row - 1:]:
            cell.number_format = '0.0%'


def _date_format(ws, columns: Iterable[str], start_row: int = 2) -> None:
    for column in columns:
        for cell in ws[column][start_row - 1:]:
            if isinstance(cell.value, (date, datetime)):
                cell.number_format = 'dd.mm.yyyy hh:mm'


def _excel_datetime(value: Any) -> Any:
    """OpenPyXL rejects timezone-aware datetimes; keep report wall time safely."""
    if isinstance(value, datetime) and value.tzinfo is not None:
        return value.replace(tzinfo=None)
    return value


def _finalize(ws, *, freeze: str = "A2", max_width: int = 42) -> None:
    ws.freeze_panes = freeze
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4
    _autowidth(ws, max_width=max_width)


def _period_label(key: str, lang: str) -> str:
    labels = {
        "today": ("Сегодня", "Bugun"),
        "yesterday": ("Вчера", "Kecha"),
        "7d": ("7 дней", "7 kun"),
        "30d": ("30 дней", "30 kun"),
        "prev30d": ("Предыдущие 30 дней", "Oldingi 30 kun"),
    }
    ru, uz = labels.get(key, (key, key))
    return _t(lang, ru, uz)


def _kind_label(kind: str, lang: str) -> str:
    labels = {
        "sale": ("Продажа", "Savdo"),
        "cancel": ("Отмена", "Bekor qilish"),
        "return": ("Возврат", "Qaytarish"),
    }
    ru, uz = labels.get(kind, (kind, kind))
    return _t(lang, ru, uz)


def _priority_label(priority: str, lang: str) -> str:
    labels = {
        "critical": ("Критично", "Jiddiy"),
        "warning": ("Внимание", "Diqqat"),
        "info": ("Рекомендация", "Tavsiya"),
    }
    ru, uz = labels.get(priority, (priority, priority))
    return _t(lang, ru, uz)


def _build_legacy_premium_workbook(
    payload: dict[str, Any],
    output_path: str | Path,
    *,
    lang: str = "ru",
) -> Path:
    """Build the user-facing management workbook from normalized report data."""

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    periods = list(payload.get("periods") or [])
    sales = list(payload.get("sales") or [])
    daily = list(payload.get("daily") or [])
    products = list(payload.get("products") or [])
    stock = list(payload.get("stock") or [])
    actions = list(payload.get("actions") or [])
    lost = list(payload.get("lost") or [])
    notes = list(payload.get("notes") or [])
    business_profit = dict(payload.get("business_profit") or {})
    finance_settings = dict(payload.get("finance_settings") or {})

    # 1. Executive dashboard
    ws = wb.active
    ws.title = _sheet_name(lang, "Сводка", "Xulosa")
    _title(ws, _t(lang, "Управленческий отчёт Uzum Seller", "Uzum Seller boshqaruv hisoboti"), end_col=12)
    generated_at = _excel_datetime(payload.get("generated_at"))
    ws["A2"] = _t(lang, "Магазин", "Do‘kon")
    ws["B2"] = str(payload.get("shop_id") or "—")
    ws["D2"] = _t(lang, "Сформирован", "Yaratildi")
    ws["E2"] = generated_at
    ws["G2"] = _t(lang, "Покрытие себестоимостью", "Tannarx bilan qamrov")
    ws["H2"] = float(payload.get("cost_coverage") or 0)
    ws["H2"].number_format = "0.0%"
    ws["J2"] = _t(lang, "Строк продаж загружено", "Yuklangan savdo qatorlari")
    ws["K2"] = len(sales)
    if isinstance(generated_at, datetime):
        ws["E2"].number_format = "dd.mm.yyyy hh:mm"

    summary_headers = [
        _t(lang, "Период", "Davr"),
        _t(lang, "Заказы", "Buyurtmalar"),
        _t(lang, "Позиций", "Pozitsiyalar"),
        _t(lang, "Товаров", "Tovarlar"),
        _t(lang, "Отмены", "Bekor qilish"),
        _t(lang, "Возвраты", "Qaytarish"),
        _t(lang, "Выручка", "Tushum"),
        _t(lang, "Комиссия", "Komissiya"),
        _t(lang, "Логистика", "Logistika"),
        _t(lang, "К выплате", "To‘lovga"),
        _t(lang, "Расчётная прибыль", "Hisobiy foyda"),
        _t(lang, "Покрытие затрат", "Xarajatlar qamrovi"),
    ]
    ws.append([])
    ws.append(summary_headers)
    summary_start = ws.max_row
    for period in periods:
        ws.append([
            _period_label(str(period.get("key") or ""), lang),
            int(period.get("orders") or 0),
            int(period.get("rows") or 0),
            float(period.get("units") or 0),
            int(period.get("cancelled") or 0),
            float(period.get("returns") or 0),
            float(period.get("revenue") or 0),
            float(period.get("commission") or 0),
            float(period.get("logistics") or 0),
            float(period.get("payout_total") or 0),
            period.get("profit"),
            float(period.get("cost_coverage") or 0),
        ])
    summary_end = ws.max_row
    _header(ws, summary_start, 1, 12)
    _style_body(ws, summary_start + 1, summary_end, 1, 12)
    _money(ws, ("G", "H", "I", "J", "K"), summary_start + 1)
    _percent(ws, ("L",), summary_start + 1)
    _add_table(ws, summary_start, summary_end, 12, "DashboardPeriods")

    action_row = summary_end + 3
    ws.cell(action_row, 1, _t(lang, "Что требует внимания", "Nimaga e'tibor kerak"))
    ws.cell(action_row, 1).font = Font(size=14, bold=True, color=NAVY)
    action_headers = [
        _t(lang, "Приоритет", "Ustuvorlik"),
        _t(lang, "Категория", "Toifa"),
        _t(lang, "Проблема", "Muammo"),
        _t(lang, "Что сделать", "Nima qilish kerak"),
        _t(lang, "Сумма/эффект", "Summa/ta'sir"),
    ]
    ws.append(action_headers)
    action_header = ws.max_row
    for action in actions[:12]:
        ws.append([
            _priority_label(str(action.get("priority") or "info"), lang),
            action.get("category_uz") if lang == "uz" else action.get("category_ru"),
            action.get("problem_uz") if lang == "uz" else action.get("problem_ru"),
            action.get("recommendation_uz") if lang == "uz" else action.get("recommendation_ru"),
            float(action.get("amount") or 0),
        ])
    action_end = ws.max_row
    _header(ws, action_header, 1, 5)
    _style_body(ws, action_header + 1, action_end, 1, 5)
    _money(ws, ("E",), action_header + 1)
    if action_end > action_header:
        for row in range(action_header + 1, action_end + 1):
            priority = str(ws.cell(row, 1).value or "")
            fill = LIGHT_RED if priority in {"Критично", "Jiddiy"} else LIGHT_AMBER if priority in {"Внимание", "Diqqat"} else LIGHT_GREEN
            for col in range(1, 6):
                ws.cell(row, col).fill = PatternFill("solid", fgColor=fill)

    note_row = action_end + 3
    ws.cell(note_row, 1, _t(lang, "Важно", "Muhim"))
    ws.cell(note_row, 1).font = Font(bold=True, color=RED)
    default_note = _t(
        lang,
        (
            "Результат учитывает налог, расходы Uzum и внешние расходы. Себестоимость берётся "
            "только из Uzum purchasePrice; при неполных данных итог не считается окончательной чистой прибылью."
            if business_profit
            else "Расчётная прибыль учитывает комиссию, логистику и себестоимость Uzum purchasePrice. Налог и дополнительные расходы в неё не входят."
        ),
        (
            "Natija soliq, Uzum xarajatlari va tashqi xarajatlarni hisobga oladi. Tannarx faqat "
            "Uzum purchasePrice’dan olinadi; ma’lumot to‘liq bo‘lmasa, yakuniy sof foyda deb ko‘rsatilmaydi."
            if business_profit
            else "Hisobiy foyda komissiya, logistika va Uzum purchasePrice tannarxini hisobga oladi. Soliq va qo‘shimcha xarajatlar kiritilmagan."
        ),
    )
    ws.cell(note_row + 1, 1, default_note)
    ws.merge_cells(start_row=note_row + 1, start_column=1, end_row=note_row + 1, end_column=12)
    ws.cell(note_row + 1, 1).alignment = Alignment(wrap_text=True, vertical="top")
    for index, note in enumerate(notes, start=note_row + 2):
        ws.cell(index, 1, str(note))
        ws.merge_cells(start_row=index, start_column=1, end_row=index, end_column=12)
        ws.cell(index, 1).alignment = Alignment(wrap_text=True, vertical="top")

    if summary_end > summary_start:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = _t(lang, "Выручка и выплаты", "Tushum va to‘lov")
        chart.y_axis.title = _t(lang, "сум", "so‘m")
        chart.x_axis.title = _t(lang, "Период", "Davr")
        data = Reference(ws, min_col=7, max_col=10, min_row=summary_start, max_row=summary_end)
        cats = Reference(ws, min_col=1, min_row=summary_start + 1, max_row=summary_end)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 8
        chart.width = 16
        ws.add_chart(chart, "N4")
    _finalize(ws, freeze=f"A{summary_start + 1}", max_width=48)

    # 2. Business result with Uzum ledger and seller-entered external expenses
    if business_profit:
        result_is_complete = bool(business_profit.get("complete"))
        result_name = _t(
            lang,
            "Чистая прибыль" if result_is_complete else "Результат по известным данным",
            "Sof foyda" if result_is_complete else "Ma’lum ma’lumotlar natijasi",
        )
        ws = wb.create_sheet(_sheet_name(lang, "Прибыль", "Foyda"))
        _title(ws, f"{result_name} — 30 {_t(lang, 'дней', 'kun')}", end_col=4)
        ws.append([
            _t(lang, "Шаг расчёта", "Hisob bosqichi"),
            _t(lang, "Знак", "Belgi"),
            _t(lang, "Сумма", "Summa"),
            _t(lang, "Что означает", "Nimani anglatadi"),
        ])
        calculation_revenue = float(
            business_profit.get("calculation_revenue", business_profit.get("revenue")) or 0
        )
        calculation_payout = float(
            business_profit.get("calculation_payout", business_profit.get("payout_total")) or 0
        )
        calculation_commission = float(
            business_profit.get("calculation_commission", business_profit.get("commission")) or 0
        )
        calculation_logistics = float(
            business_profit.get("calculation_logistics", business_profit.get("logistics")) or 0
        )
        payout_residual = calculation_revenue - calculation_payout - calculation_commission - calculation_logistics
        signed_uzum_expenses = float(business_profit.get("uzum_expense_total") or 0)
        uzum_deductions = float(
            business_profit.get("uzum_expense_deductions", max(0.0, signed_uzum_expenses)) or 0
        )
        uzum_refunds = float(
            business_profit.get("uzum_expense_refunds", max(0.0, -signed_uzum_expenses)) or 0
        )
        ws.append([
            _t(lang, "Выручка для расчёта", "Hisob uchun tushum"),
            "+",
            calculation_revenue,
            _t(lang, "Все продажи; при неполном покрытии — только SKU с purchasePrice", "Barcha savdo; qamrov to‘liq bo‘lmasa — faqat purchasePrice bor SKU"),
        ])
        ws.append([_t(lang, "Комиссия Uzum", "Uzum komissiyasi"), "−", calculation_commission, _t(lang, "Уже учтена в выплате", "To‘lovda allaqachon hisobga olingan")])
        ws.append([_t(lang, "Логистика", "Logistika"), "−", calculation_logistics, _t(lang, "Уже учтена в выплате", "To‘lovda allaqachon hisobga olingan")])
        ws.append([_t(lang, "Другие удержания внутри выплаты", "To‘lov ichidagi boshqa ushlanmalar"), "−", float(business_profit.get("other_payout_deductions", max(0.0, payout_residual)) or 0), "Uzum Finance API"])
        ws.append([_t(lang, "Корректировка выплаты", "To‘lov tuzatishi"), "+", float(business_profit.get("payout_adjustment", max(0.0, -payout_residual)) or 0), "Uzum Finance API"])
        payout_row = ws.max_row + 1
        ws.append([_t(lang, "К выплате", "To‘lovga"), "=", f"=C3-C4-C5-C6+C7", _t(lang, "Комиссия и логистика второй раз не вычитаются", "Komissiya va logistika ikkinchi marta ayrilmaydi")])
        ws.append([_t(lang, "Себестоимость", "Tannarx"), "−", float(business_profit.get("cost_total") or 0), "Uzum purchasePrice"])
        profit_before_tax_row = ws.max_row + 1
        ws.append([_t(lang, "Прибыль до налога", "Soliqdan oldingi foyda"), "=", f"=C{payout_row}-C{payout_row + 1}", _t(lang, "К выплате минус себестоимость", "To‘lovga minus tannarx")])
        ws.append([_t(lang, "Налог", "Soliq"), "−", float(business_profit.get("tax_expense") or 0), f"{float(finance_settings.get('tax_percent') or 0):.2f}%"])
        ws.append([_t(lang, "Доп. расходы Uzum", "Uzum qo‘shimcha xarajatlari"), "−", uzum_deductions, _t(lang, "Без комиссии и логистики", "Komissiya va logistikasiz")])
        ws.append([_t(lang, "Возвраты от Uzum", "Uzum qaytargan mablag‘"), "+", uzum_refunds, "Uzum Finance API"])
        ws.append([_t(lang, "Внешняя реклама", "Tashqi reklama"), "−", float(business_profit.get("advertising_expense") or 0), _t(lang, "Настройка продавца", "Sotuvchi sozlamasi")])
        ws.append([_t(lang, "Другие внешние расходы", "Boshqa tashqi xarajat"), "−", float(business_profit.get("other_expense") or 0), _t(lang, "Настройка продавца", "Sotuvchi sozlamasi")])
        result_row = ws.max_row + 1
        ws.append([
            result_name,
            "=",
            f"=C{profit_before_tax_row}-C{profit_before_tax_row + 1}-C{profit_before_tax_row + 2}+C{profit_before_tax_row + 3}-C{profit_before_tax_row + 4}-C{profit_before_tax_row + 5}",
            _t(lang, "Итог по показанной формуле", "Ko‘rsatilgan formula bo‘yicha yakun"),
        ])
        end = ws.max_row
        _header(ws, 2, 1, 4)
        _style_body(ws, 3, end, 1, 4)
        _money(ws, ("C",), 3)
        for row_number in (payout_row, profit_before_tax_row, result_row):
            for col in range(1, 5):
                ws.cell(row_number, col).font = Font(bold=True)
                ws.cell(row_number, col).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        for col in range(1, 5):
            ws.cell(end, col).font = Font(bold=True, color=WHITE)
            ws.cell(end, col).fill = PatternFill("solid", fgColor=GREEN if float(business_profit.get("net_profit") or 0) >= 0 else RED)
        note_row = end + 2
        coverage = float(business_profit.get("coverage") or 0) * 100
        ws.cell(note_row, 1, _t(lang, "Полнота себестоимости", "Tannarx to‘liqligi"))
        ws.cell(note_row, 2, coverage / 100)
        ws.cell(note_row, 2).number_format = "0.0%"
        ws.cell(note_row + 1, 1, _t(
            lang,
            "Себестоимость берётся только из Uzum purchasePrice. Комиссия и логистика находятся внутри суммы «К выплате» и не вычитаются повторно. Если покрытие ниже 100% или API расходов недоступен, показан только результат по известным данным.",
            "Tannarx faqat Uzum purchasePrice’dan olinadi. Komissiya va logistika «To‘lovga» summasida va qayta ayrilmaydi. Qamrov 100% dan past yoki xarajatlar API mavjud bo‘lmasa, faqat ma’lum ma’lumotlar natijasi ko‘rsatiladi.",
        ))
        ws.merge_cells(start_row=note_row + 1, start_column=1, end_row=note_row + 1, end_column=4)
        _finalize(ws, freeze="A3", max_width=55)

    # Complete sales ledger
    ws = wb.create_sheet(_sheet_name(lang, "Продажи", "Savdolar"))
    _title(ws, _t(lang, "Все операции за 30 дней", "30 kunlik barcha operatsiyalar"), end_col=12)
    headers = [
        _t(lang, "Дата", "Sana"), _t(lang, "Тип", "Turi"), _t(lang, "Статус", "Holat"),
        _t(lang, "ID заказа", "Buyurtma ID"), _t(lang, "Товар", "Tovar"), "SKU",
        _t(lang, "Количество", "Soni"), _t(lang, "Выручка", "Tushum"),
        _t(lang, "Комиссия", "Komissiya"), _t(lang, "Логистика", "Logistika"),
        _t(lang, "К выплате", "To‘lovga"), _t(lang, "Выведено", "Chiqarilgan"),
    ]
    ws.append(headers)
    for row in sales:
        ws.append([
            _excel_datetime(row.get("date")), _kind_label(str(row.get("kind") or "sale"), lang), row.get("status"),
            str(row.get("order_id") or "—"), row.get("title"), str(row.get("sku") or "—"),
            float(row.get("qty") or 0), float(row.get("revenue") or 0),
            float(row.get("commission") or 0), float(row.get("logistics") or 0),
            float(row.get("payout") or 0), float(row.get("withdrawn") or 0),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 12)
    _style_body(ws, 3, end, 1, 12)
    _date_format(ws, ("A",), 3)
    _money(ws, ("H", "I", "J", "K", "L"), 3)
    _add_table(ws, 2, end, 12, "SalesLedger")
    _finalize(ws, freeze="A3", max_width=50)

    # 3. Daily trend
    ws = wb.create_sheet(_sheet_name(lang, "Динамика", "Dinamika"))
    _title(ws, _t(lang, "Динамика продаж по дням", "Kunlik savdo dinamikasi"), end_col=9)
    headers = [
        _t(lang, "Дата", "Sana"), _t(lang, "Заказы", "Buyurtmalar"),
        _t(lang, "Товаров", "Tovarlar"), _t(lang, "Отмены", "Bekor qilish"),
        _t(lang, "Возвраты", "Qaytarish"), _t(lang, "Выручка", "Tushum"),
        _t(lang, "Комиссия", "Komissiya"), _t(lang, "Логистика", "Logistika"),
        _t(lang, "К выплате", "To‘lovga"),
    ]
    ws.append(headers)
    for row in daily:
        ws.append([
            _excel_datetime(row.get("date")), int(row.get("orders") or 0), float(row.get("units") or 0),
            int(row.get("cancelled") or 0), float(row.get("returns") or 0),
            float(row.get("revenue") or 0), float(row.get("commission") or 0),
            float(row.get("logistics") or 0), float(row.get("payout") or 0),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 9)
    _style_body(ws, 3, end, 1, 9)
    _date_format(ws, ("A",), 3)
    _money(ws, ("F", "G", "H", "I"), 3)
    _add_table(ws, 2, end, 9, "DailyTrend")
    if end >= 3:
        chart = LineChart()
        chart.style = 13
        chart.title = _t(lang, "Выручка по дням", "Kunlik tushum")
        chart.y_axis.title = _t(lang, "сум", "so‘m")
        data = Reference(ws, min_col=6, max_col=9, min_row=2, max_row=end)
        cats = Reference(ws, min_col=1, min_row=3, max_row=end)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.height = 9
        chart.width = 18
        ws.add_chart(chart, "K2")
    _finalize(ws, freeze="A3", max_width=24)

    # 4. Product profitability; formulas keep calculations auditable.
    ws = wb.create_sheet(_sheet_name(lang, "Товары и прибыль", "Tovar va foyda"))
    _title(ws, _t(lang, "Аналитика товаров и расчётная прибыль", "Tovarlar va hisobiy foyda tahlili"), end_col=12)
    headers = [
        _t(lang, "Товар", "Tovar"), "SKU", _t(lang, "Продано", "Sotildi"),
        _t(lang, "Выручка", "Tushum"), _t(lang, "Комиссия", "Komissiya"),
        _t(lang, "Логистика", "Logistika"), _t(lang, "К выплате", "To‘lovga"),
        _t(lang, "Себестоимость/шт", "Tannarx/dona"), _t(lang, "Себестоимость всего", "Jami tannarx"),
        _t(lang, "Расчётная прибыль", "Hisobiy foyda"), _t(lang, "Маржа", "Marja"),
        _t(lang, "Себестоимость заполнена", "Tannarx kiritilgan"),
    ]
    ws.append(headers)
    for product in products:
        row_number = ws.max_row + 1
        cost = product.get("cost_per_unit")
        ws.append([
            product.get("title"), str(product.get("sku") or "—"), float(product.get("qty") or 0),
            float(product.get("revenue") or 0), float(product.get("commission") or 0),
            float(product.get("logistics") or 0), float(product.get("payout") or 0),
            float(cost) if cost is not None else None,
            f'=IF(H{row_number}="","",C{row_number}*H{row_number})',
            f'=IF(I{row_number}="","",G{row_number}-I{row_number})',
            f'=IFERROR(J{row_number}/D{row_number},"")',
            _t(lang, "Да", "Ha") if cost is not None else _t(lang, "Нет", "Yo‘q"),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 12)
    _style_body(ws, 3, end, 1, 12)
    _money(ws, ("D", "E", "F", "G", "H", "I", "J"), 3)
    _percent(ws, ("K",), 3)
    _add_table(ws, 2, end, 12, "ProductProfitability")
    if end >= 3:
        ws.conditional_formatting.add(f"J3:J{end}", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=LIGHT_RED)))
        ws.conditional_formatting.add(f"K3:K{end}", ColorScaleRule(start_type="min", start_color=RED, mid_type="percentile", mid_value=50, mid_color=AMBER, end_type="max", end_color=GREEN))
    _finalize(ws, freeze="A3", max_width=50)

    # 5. Cancellations and returns
    ws = wb.create_sheet(_sheet_name(lang, "Отмены и возвраты", "Bekor va qaytarish"))
    _title(ws, _t(lang, "Отмены и возвраты — контроль потерь", "Bekor qilish va qaytarish nazorati"), end_col=9)
    headers = [
        _t(lang, "Дата", "Sana"), _t(lang, "Тип", "Turi"), _t(lang, "Статус", "Holat"),
        _t(lang, "ID заказа", "Buyurtma ID"), _t(lang, "Товар", "Tovar"), "SKU",
        _t(lang, "Количество", "Soni"), _t(lang, "Сумма", "Summa"), _t(lang, "Потеря выплаты", "Yo‘qotilgan to‘lov"),
    ]
    ws.append(headers)
    for row in (x for x in sales if x.get("kind") in {"cancel", "return"}):
        ws.append([
            _excel_datetime(row.get("date")), _kind_label(str(row.get("kind")), lang), row.get("status"),
            str(row.get("order_id") or "—"), row.get("title"), str(row.get("sku") or "—"),
            float(row.get("qty") or 0), float(row.get("revenue") or 0), float(row.get("payout") or 0),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 9)
    _style_body(ws, 3, end, 1, 9)
    _date_format(ws, ("A",), 3)
    _money(ws, ("H", "I"), 3)
    _add_table(ws, 2, end, 9, "CancellationsReturns")
    _finalize(ws, freeze="A3", max_width=50)

    # 6. Stock with sell-through forecast
    ws = wb.create_sheet(_sheet_name(lang, "Остатки", "Qoldiqlar"))
    _title(ws, _t(lang, "Остатки и прогноз пополнения", "Qoldiq va to‘ldirish prognozi"), end_col=20)
    headers = [
        "Product ID", "SKU ID", "Barcode", _t(lang, "Товар", "Tovar"), "SKU",
        _t(lang, "Цена продажи", "Sotuv narxi"), _t(lang, "Себестоимость Uzum", "Uzum tannarxi"),
        "ИКПУ / МХИК", _t(lang, "Платное хранение", "Pullik saqlash"),
        _t(lang, "Тариф хранения", "Saqlash tarifi"), _t(lang, "Начислено хранения", "Saqlash hisoblandi"),
        "FBO", "FBS/DBS", _t(lang, "Итого", "Jami"),
        _t(lang, "Продано за 7 дней", "7 kunda sotildi"), _t(lang, "Хватит, дней", "Yetadi, kun"),
        _t(lang, "Потеряно", "Yo‘qolgan"), _t(lang, "Брак", "Yaroqsiz"),
        _t(lang, "Статус", "Holat"), _t(lang, "Рекомендуемое действие", "Tavsiya etilgan amal"),
    ]
    ws.append(headers)
    for row in stock:
        ws.append([
            str(row.get("product_id") or ""), str(row.get("sku_id") or ""), str(row.get("barcode") or ""),
            row.get("title"), str(row.get("sku") or ""), float(row.get("price") or 0),
            row.get("purchase_price"), str(row.get("ikpu") or ""),
            _t(lang, "Да", "Ha") if row.get("paid_storage") else _t(lang, "Нет", "Yo‘q"),
            row.get("paid_storage_price_item"), row.get("paid_storage_amount"),
            float(row.get("fbo") or 0), float(row.get("fbs") or 0), float(row.get("total") or 0),
            float(row.get("sold_7") or 0), row.get("days_left"), float(row.get("missing") or 0),
            float(row.get("defected") or 0), row.get("status"),
            row.get("action_uz") if lang == "uz" else row.get("action_ru"),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 20)
    _style_body(ws, 3, end, 1, 20)
    _money(ws, ("F", "G", "J", "K"), 3)
    _add_table(ws, 2, end, 20, "StockForecast")
    if end >= 3:
        ws.conditional_formatting.add(f"N3:N{end}", ColorScaleRule(start_type="min", start_color=RED, mid_type="percentile", mid_value=50, mid_color=AMBER, end_type="max", end_color=GREEN))
        ws.conditional_formatting.add(f"P3:P{end}", ColorScaleRule(start_type="min", start_color=RED, mid_type="percentile", mid_value=50, mid_color=AMBER, end_type="max", end_color=GREEN))
    _finalize(ws, freeze="A3", max_width=48)

    # 7. Full action list
    ws = wb.create_sheet(_sheet_name(lang, "Требует внимания", "E'tibor kerak"))
    _title(ws, _t(lang, "Готовый список действий для селлера", "Seller uchun tayyor amallar ro‘yxati"), end_col=8)
    headers = [
        _t(lang, "Приоритет", "Ustuvorlik"), _t(lang, "Категория", "Toifa"),
        _t(lang, "Товар", "Tovar"), "SKU", _t(lang, "Проблема", "Muammo"),
        _t(lang, "Что сделать", "Nima qilish kerak"), _t(lang, "Сумма/эффект", "Summa/ta'sir"),
        _t(lang, "Источник", "Manba"),
    ]
    ws.append(headers)
    for action in actions:
        ws.append([
            _priority_label(str(action.get("priority") or "info"), lang),
            action.get("category_uz") if lang == "uz" else action.get("category_ru"),
            action.get("title"), str(action.get("sku") or ""),
            action.get("problem_uz") if lang == "uz" else action.get("problem_ru"),
            action.get("recommendation_uz") if lang == "uz" else action.get("recommendation_ru"),
            float(action.get("amount") or 0), action.get("source"),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 8)
    _style_body(ws, 3, end, 1, 8)
    _money(ws, ("G",), 3)
    _add_table(ws, 2, end, 8, "SellerActions")
    if end >= 3:
        for row in range(3, end + 1):
            priority = str(ws.cell(row, 1).value or "")
            fill = LIGHT_RED if priority in {"Критично", "Jiddiy"} else LIGHT_AMBER if priority in {"Внимание", "Diqqat"} else LIGHT_GREEN
            for col in range(1, 9):
                ws.cell(row, col).fill = PatternFill("solid", fgColor=fill)
    _finalize(ws, freeze="A3", max_width=52)

    # 8. All-time lost and defective stock reported by Uzum per SKU
    ws = wb.create_sheet(_sheet_name(lang, "Потери за весь период", "Barcha davr yo‘qotish"))
    _title(ws, _t(lang, "Потерянные товары и брак за весь период", "Barcha davrdagi yo‘qolgan va yaroqsiz tovarlar"), end_col=13)
    headers = [
        "Product ID", "SKU ID", "Barcode", _t(lang, "Товар", "Tovar"), "SKU", _t(lang, "Цена продажи", "Sotuv narxi"),
        _t(lang, "Потеряно", "Yo‘qolgan"), _t(lang, "Брак", "Yaroqsiz"),
        _t(lang, "Всего проблемных", "Jami muammoli"),
        _t(lang, "Ориентировочная стоимость", "Taxminiy qiymat"),
        _t(lang, "Текущий остаток", "Joriy qoldiq"),
        _t(lang, "Карточка", "Kartochka"), _t(lang, "Статус", "Holat"),
    ]
    ws.append(headers)
    for row in lost:
        missing = float(row.get("missing") or 0)
        defected = float(row.get("defected") or 0)
        ws.append([
            str(row.get("product_id") or ""), str(row.get("sku_id") or ""), str(row.get("barcode") or ""),
            row.get("title"), str(row.get("sku") or ""), float(row.get("price") or 0),
            missing, defected, missing + defected, float(row.get("estimated_loss") or 0),
            float(row.get("total") or 0),
            _t(lang, "В архиве", "Arxivda") if row.get("archived") else _t(lang, "Активная", "Faol"),
            row.get("status"),
        ])
    end = ws.max_row
    _header(ws, 2, 1, 13)
    _style_body(ws, 3, end, 1, 13)
    _money(ws, ("F", "J"), 3)
    _add_table(ws, 2, end, 13, "LostDefectiveAllTime")
    _finalize(ws, freeze="A3", max_width=50)

    wb.save(output)
    return output


def build_premium_workbook(
    payload: dict[str, Any],
    output_path: str | Path,
    *,
    lang: str = "ru",
) -> Path:
    """Build a plain management workbook without decorative charts or cards."""

    # Keep the builder safe when it is reused as a standalone report function.
    from app.security import excel_safe_data

    payload = excel_safe_data(payload)
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    uz = normalize_lang(lang) == "uz"
    periods = list(payload.get("periods") or [])
    sales = list(payload.get("sales") or [])
    products = list(payload.get("products") or [])
    stock = list(payload.get("stock") or [])
    actions = list(payload.get("actions") or [])
    lost = list(payload.get("lost") or [])
    loss_data_available = bool(payload.get("loss_data_available", True))
    business = dict(payload.get("business_profit") or {})
    generated_at = payload.get("generated_at")
    shop_id = payload.get("shop_id") or "—"

    header_fill = PatternFill("solid", fgColor="5B6065")
    total_fill = PatternFill("solid", fgColor="E7E7E7")
    border_side = Side(style="thin", color="A6A6A6")
    thin_border = Border(
        left=border_side,
        right=border_side,
        top=border_side,
        bottom=border_side,
    )

    def plain_title(ws: Any, title: str, end_col: int) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        cell = ws.cell(1, 1, title)
        cell.font = Font(name="Arial", size=15, bold=True, color="000000")
        cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 25
        ws.cell(2, 1, "Do‘kon ID" if uz else "ID магазина")
        ws.cell(2, 2, str(shop_id))
        ws.cell(2, 3, "Tuzilgan" if uz else "Сформирован")
        ws.cell(
            2,
            4,
            generated_at.strftime("%d.%m.%Y %H:%M")
            if isinstance(generated_at, datetime)
            else str(generated_at or "—"),
        )
        for cell_item in ws[2]:
            cell_item.font = Font(name="Arial", size=9)

    def plain_header(ws: Any, row_number: int, headers: list[str]) -> None:
        for column, value in enumerate(headers, start=1):
            cell = ws.cell(row_number, column, value)
            cell.font = Font(name="Arial", size=9, bold=True, color=WHITE)
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )
            cell.border = thin_border
        ws.row_dimensions[row_number].height = 28

    def plain_rows(
        ws: Any,
        start_row: int,
        end_row: int,
        *,
        center_columns: set[int] | None = None,
    ) -> None:
        centers = center_columns or set()
        for row in ws.iter_rows(min_row=start_row, max_row=end_row):
            for cell in row:
                cell.font = Font(name="Arial", size=9)
                cell.alignment = Alignment(
                    horizontal="center" if cell.column in centers else "left",
                    vertical="top",
                    wrap_text=True,
                )
                cell.border = thin_border

    def finish_sheet(
        ws: Any,
        widths: list[float],
        *,
        freeze: str = "A4",
        landscape: bool = True,
    ) -> None:
        ws.freeze_panes = freeze
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = (
            f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
            if ws.max_row >= 3
            else None
        )
        for index, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(index)].width = width
        ws.page_setup.orientation = "landscape" if landscape else "portrait"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = "3:3"
        ws.oddFooter.center.text = (
            "Seller.pro.uz · Uzum API ma’lumotlari"
            if uz
            else "Seller.pro.uz · данные Uzum API"
        )
        ws.oddFooter.right.text = "Стр. &P / &N"

    wb = Workbook()

    # 1. One-page summary.
    ws = wb.active
    ws.title = "Xulosa" if uz else "Сводка"
    plain_title(
        ws,
        "Seller.pro.uz · 30 kunlik hisobot"
        if uz
        else "Seller.pro.uz · Отчёт за 30 дней",
        4,
    )
    plain_header(
        ws,
        3,
        ["Ko‘rsatkich", "Qiymat", "Nimani anglatadi", "Manba"]
        if uz
        else ["Показатель", "Значение", "Что означает", "Источник"],
    )
    period_30 = next(
        (item for item in periods if str(item.get("key")) == "30d"),
        {},
    )
    summary_rows = [
        (
            "Buyurtmalar" if uz else "Заказы",
            int(period_30.get("orders") or 0),
            "Davrdagi buyurtmalar soni" if uz else "Количество заказов за период",
            "Finance API",
        ),
        (
            "Sotilgan birliklar" if uz else "Продано, шт.",
            float(period_30.get("units") or 0),
            "Bekor va qaytarishsiz" if uz else "Без отмен и возвратов",
            "Finance API",
        ),
        (
            "Tushum" if uz else "Выручка",
            float(period_30.get("revenue") or 0),
            "Xarajatlarni ayrishdan oldin" if uz else "До вычета расходов",
            "Finance API",
        ),
        (
            "To‘lovga" if uz else "К выплате",
            float(period_30.get("payout_total") or 0),
            "Uzum ushlanmalaridan keyin" if uz else "После удержаний Uzum",
            "Finance API",
        ),
        (
            "Tannarx" if uz else "Себестоимость",
            float(business.get("cost_total") or 0),
            "Faqat Uzum purchasePrice" if uz else "Только Uzum purchasePrice",
            "Products API",
        ),
        (
            "Soliq" if uz else "Налог",
            float(business.get("tax_expense") or 0),
            f"{float(business.get('tax_percent') or 0):.2f}% tushumdan"
            if uz
            else f"{float(business.get('tax_percent') or 0):.2f}% от выручки",
            "Sozlamalar" if uz else "Настройки",
        ),
        (
            "Uzum xarajatlari" if uz else "Доп. расходы Uzum",
            float(business.get("uzum_expense_total") or 0),
            "Qaytarishlar hisobga olingan" if uz else "С учётом возвратов расходов",
            "Expenses API",
        ),
        (
            "Tashqi xarajatlar" if uz else "Внешние расходы",
            float(business.get("external_expense_total") or 0),
            "Reklama va boshqa xarajatlar" if uz else "Реклама и прочие расходы",
            "Sozlamalar" if uz else "Настройки",
        ),
    ]
    for row in summary_rows:
        ws.append(row)
    result_row = ws.max_row + 1
    ws.cell(result_row, 1, "Natija" if uz else "Результат")
    ws.cell(
        result_row,
        2,
        "=B7-B8-B9-B10-B11",
    )
    ws.cell(
        result_row,
        3,
        "Ma’lumot to‘liq bo‘lsa sof foyda"
        if uz
        else "Чистая прибыль при полных данных",
    )
    ws.cell(result_row, 4, "Hisob" if uz else "Расчёт")
    plain_rows(ws, 4, result_row, center_columns={2})
    for row_number in range(4, result_row + 1):
        ws.cell(row_number, 2).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[result_row]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [26, 20, 48, 20], freeze="A4", landscape=False)

    # 2. Sales ledger. Variant is shown only when it differs from product title.
    ws = wb.create_sheet("Savdo" if uz else "Продажи")
    plain_title(ws, "30 kunlik savdo" if uz else "Продажи за 30 дней", 10)
    plain_header(
        ws,
        3,
        [
            "Sana", "Holat", "Buyurtma", "Tovar nomi", "Variant",
            "Soni", "Tushum", "Komissiya", "Logistika", "To‘lov",
        ]
        if uz
        else [
            "Дата", "Статус", "Заказ", "Название товара", "Вариант",
            "Кол-во", "Выручка", "Комиссия", "Логистика", "К выплате",
        ],
    )
    for item in sales:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        ws.append([
            item.get("date").strftime("%d.%m.%Y %H:%M")
            if isinstance(item.get("date"), datetime)
            else str(item.get("date") or ""),
            _kind_label(str(item.get("kind") or ""), lang),
            str(item.get("order_id") or ""),
            title,
            variant,
            float(item.get("qty") or 0),
            float(item.get("revenue") or 0),
            float(item.get("commission") or 0),
            float(item.get("logistics") or 0),
            float(item.get("payout") or 0),
        ])
    if not sales:
        ws.append([
            "—",
            "Savdo yo‘q" if uz else "Нет продаж",
            "",
            "—",
            "",
            0,
            0,
            0,
            0,
            0,
        ])
    sales_total = ws.max_row + 1
    ws.cell(sales_total, 1, "Umumiy" if uz else "Итого")
    for column in (6, 7, 8, 9, 10):
        letter = get_column_letter(column)
        ws.cell(sales_total, column, f"=SUM({letter}4:{letter}{sales_total - 1})")
    plain_rows(ws, 4, sales_total, center_columns={1, 2, 3, 6})
    for row_number in range(4, sales_total + 1):
        if isinstance(ws.cell(row_number, 1).value, datetime):
            ws.cell(row_number, 1).number_format = "dd.mm.yyyy hh:mm"
        for column in (7, 8, 9, 10):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[sales_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [18, 16, 20, 52, 26, 10, 16, 16, 16, 16])

    # 3. Product profitability.
    ws = wb.create_sheet("Tovarlar" if uz else "Товары")
    plain_title(ws, "Tovarlar bo‘yicha natija" if uz else "Результат по товарам", 8)
    plain_header(
        ws,
        3,
        [
            "Tovar nomi", "Variant", "Soni", "Tushum", "To‘lov",
            "Tannarx", "Soliq", "Foyda",
        ]
        if uz
        else [
            "Название товара", "Вариант", "Кол-во", "Выручка", "К выплате",
            "Себестоимость", "Налог", "Прибыль товара",
        ],
    )
    for item in products:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        ws.append([
            title,
            variant,
            float(item.get("qty") or 0),
            float(item.get("revenue") or 0),
            float(item.get("payout") or 0),
            item.get("cost_total"),
            float(item.get("tax_expense") or 0),
            item.get("net_profit"),
        ])
    if not products:
        ws.append(["Savdo yo‘q" if uz else "Нет продаж", "", 0, 0, 0, None, 0, None])
    product_total = ws.max_row + 1
    ws.cell(product_total, 1, "Umumiy" if uz else "Итого")
    for column in range(3, 9):
        letter = get_column_letter(column)
        ws.cell(product_total, column, f"=SUM({letter}4:{letter}{product_total - 1})")
    plain_rows(ws, 4, product_total, center_columns={3})
    for row_number in range(4, product_total + 1):
        for column in range(4, 9):
            ws.cell(row_number, column).number_format = '#,##0;[Red]-#,##0;–'
    for cell in ws[product_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [58, 28, 10, 17, 17, 17, 17, 17])

    # 4. Stock, one clear row per Uzum product/variant.
    ws = wb.create_sheet("Ombor" if uz else "Склад")
    plain_title(
        ws,
        "Jismoniy va sotuvga mavjud qoldiq"
        if uz
        else "Физический и доступный остаток",
        11,
    )
    plain_header(
        ws,
        3,
        [
            "Tovar nomi", "Variant", "FBO omborda", "FBS omborda",
            "Jami omborda", "Sotuvga", "Mavjud emas", "7 kunda sotildi",
            "Kun qoldi", "Holat", "Nima qilish",
        ]
        if uz
        else [
            "Название товара", "Вариант", "FBO физически", "FBS физически",
            "Всего на складе", "Доступно к продаже", "Недоступно",
            "Продано за 7 дней", "Хватит на дней", "Статус", "Что сделать",
        ],
    )
    for item in stock:
        title = str(item.get("title") or "—").strip()
        variant = str(item.get("sku") or "").strip()
        if variant.casefold() == title.casefold() or variant in {"", "-", "—"}:
            variant = ""
        physical_total = item.get("physical_total")
        if physical_total is None:
            physical_total = float(item.get("fbo") or 0) + float(
                item.get("fbs") or 0
            )
        sellable_total = item.get("sellable_total")
        if sellable_total is None:
            sellable_total = item.get("total")
        unavailable_total = item.get("unavailable_total")
        if unavailable_total is None:
            unavailable_total = max(
                0.0,
                float(physical_total or 0) - float(sellable_total or 0),
            )
        availability = (
            item.get("availability_uz")
            if uz
            else item.get("availability_ru")
        )
        if not availability:
            availability = (
                "Sotuvga mavjud"
                if uz and float(unavailable_total or 0) <= 0
                else "Доступен к продаже"
                if float(unavailable_total or 0) <= 0
                else "Sotuvga qisman mavjud"
                if uz
                else "Частично доступен"
            )
        ws.append([
            title,
            variant,
            float(item.get("fbo") or 0),
            float(item.get("fbs") or 0),
            float(physical_total or 0),
            float(sellable_total or 0),
            float(unavailable_total or 0),
            float(item.get("sold_7") or 0),
            item.get("days_left"),
            availability,
            item.get("action_uz") if uz else item.get("action_ru"),
        ])
    if not stock:
        ws.append([
            "Omborda qoldiq yo‘q" if uz else "Остатков на складе нет",
            "",
            0,
            0,
            0,
            0,
            0,
            0,
            None,
            "—",
            "Keyinroq qayta tekshiring" if uz else "Повторите проверку позже",
        ])
    stock_total = ws.max_row + 1
    ws.cell(stock_total, 1, "Umumiy" if uz else "Итого")
    for column in (3, 4, 5, 6, 7, 8):
        letter = get_column_letter(column)
        ws.cell(stock_total, column, f"=SUM({letter}4:{letter}{stock_total - 1})")
    plain_rows(ws, 4, stock_total, center_columns={3, 4, 5, 6, 7, 8, 9})
    for cell in ws[stock_total]:
        cell.font = Font(name="Arial", size=9, bold=True)
        cell.fill = total_fill
    finish_sheet(ws, [52, 25, 14, 14, 16, 17, 15, 16, 14, 24, 44])

    # 5. Problems are kept separate so unlike sums are never added together.
    ws = wb.create_sheet("Muammolar" if uz else "Проблемы")
    plain_title(
        ws,
        "Tekshirish kerak" if uz else "Что требует проверки",
        6,
    )
    plain_header(
        ws,
        3,
        ["Muhimlik", "Bo‘lim", "Tovar nomi", "Muammo", "Nima qilish", "Manba"]
        if uz
        else ["Важность", "Раздел", "Название товара", "Проблема", "Что сделать", "Источник"],
    )
    for item in actions:
        ws.append([
            _priority_label(str(item.get("priority") or ""), lang),
            item.get("category_uz") if uz else item.get("category_ru"),
            item.get("title"),
            item.get("problem_uz") if uz else item.get("problem_ru"),
            item.get("recommendation_uz") if uz else item.get("recommendation_ru"),
            item.get("source"),
        ])
    if not actions:
        ws.append([
            "—",
            "—",
            "—",
            (
                "Tekshirilgan bo‘limlarda faol muammo topilmadi"
                if uz and loss_data_available
                else "Tekshirilgan bo‘limlarda muammo topilmadi; yo‘qotishlar tekshirilmadi"
                if uz
                else "В проверенных разделах активных проблем не найдено"
                if loss_data_available
                else "В проверенных разделах проблем не найдено; потери не проверены"
            ),
            "—",
            "Uzum API",
        ])
    plain_rows(ws, 4, ws.max_row, center_columns={1})
    finish_sheet(ws, [15, 22, 48, 48, 52, 22])

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(output)
    wb.close()
    return output

load_dotenv()
logging.basicConfig(level=logging.INFO)
logging.getLogger("httpx").setLevel(logging.WARNING)
APP_BUILD = "2026.08.04-auto-access-review-losses-v2"

TELEGRAM_BOT_TOKEN = (
    os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    or os.getenv("TELEGRAM_TOKEN", "").strip()
    or os.getenv("TOKEN", "").strip()
)
UZUM_API_BASE_URL = os.getenv(
    "UZUM_API_BASE_URL", "https://api-seller.uzum.uz/api/seller-openapi"
).strip()
DB_PATH = (
    os.getenv("DB_PATH", "").strip()
    or os.getenv("BOT_DB_PATH", "").strip()
    or "bot.db"
)
ENCRYPTION_KEY = os.getenv("ENCRYPTION_KEY", "").strip()
ENCRYPTION_KEYS = os.getenv("ENCRYPTION_KEYS", "").strip() or ENCRYPTION_KEY
SELLER_ENCRYPTION_KEYS = (
    os.getenv("SELLER_ENCRYPTION_KEYS", "").strip() or ENCRYPTION_KEYS
)
MANAGER_ENCRYPTION_KEYS = (
    os.getenv("MANAGER_ENCRYPTION_KEYS", "").strip() or ENCRYPTION_KEYS
)
PROFILE_ENCRYPTION_KEYS = (
    os.getenv("PROFILE_ENCRYPTION_KEYS", "").strip() or ENCRYPTION_KEYS
)
ORDER_CHECK_INTERVAL_SECONDS = int(os.getenv("ORDER_CHECK_INTERVAL_SECONDS", "900") or "900")
FBS_ORDER_WATCH_PAGES = max(
    1,
    min(10, int(os.getenv("FBS_ORDER_WATCH_PAGES", "3") or "3")),
)
# Uzum /v2/fbs/orders rejects page sizes above 50 with
# illegal-argument-001. Keep this limit code-owned so a deployment setting
# cannot accidentally break every connected shop.
FBS_ORDER_WATCH_PAGE_SIZE = 50
FBS_INITIAL_LOOKBACK_MINUTES = max(
    0,
    min(
        1440,
        int(os.getenv("FBS_INITIAL_LOOKBACK_MINUTES", "60") or "60"),
    ),
)
NEW_ORDER_NOTIFICATIONS = (
    os.getenv("NEW_ORDER_NOTIFICATIONS", "0").strip().lower()
    not in {"0", "false", "no", "off"}
)
LOW_STOCK_NOTIFICATIONS = (
    os.getenv("LOW_STOCK_NOTIFICATIONS", "1").strip().lower()
    not in {"0", "false", "no", "off"}
)
LOW_STOCK_CHECK_INTERVAL_SECONDS = int(
    os.getenv("LOW_STOCK_CHECK_INTERVAL_SECONDS", "1800") or "1800"
)
LOW_STOCK_THRESHOLD = int(os.getenv("LOW_STOCK_THRESHOLD", "5") or "5")
OUT_OF_STOCK_NOTIFICATIONS = (
    os.getenv("OUT_OF_STOCK_NOTIFICATIONS", "1").strip().lower()
    not in {"0", "false", "no", "off"}
)
OUT_OF_STOCK_CHECK_INTERVAL_SECONDS = int(
    os.getenv("OUT_OF_STOCK_CHECK_INTERVAL_SECONDS", "1800") or "1800"
)
SALE_NOTIFICATIONS = (
    os.getenv("SALE_NOTIFICATIONS", "1").strip().lower()
    not in {"0", "false", "no", "off"}
)
SALE_CHECK_INTERVAL_SECONDS = int(os.getenv("SALE_CHECK_INTERVAL_SECONDS", "300") or "300")
SALES_DIGEST_INTERVAL_SECONDS = max(
    900,
    int(os.getenv("SALES_DIGEST_INTERVAL_SECONDS", "3600") or "3600"),
)
INSTANT_SALE_BURST_LIMIT = max(
    1,
    min(50, int(os.getenv("INSTANT_SALE_BURST_LIMIT", "10") or "10")),
)
STOCK_CHANGE_NOTIFICATIONS = (
    os.getenv("STOCK_CHANGE_NOTIFICATIONS", "0").strip().lower()
    not in {"0", "false", "no", "off"}
)
STOCK_CHANGE_CHECK_INTERVAL_SECONDS = int(
    os.getenv("STOCK_CHANGE_CHECK_INTERVAL_SECONDS", "900") or "900"
)
LOSS_DEFECT_CHECK_INTERVAL_SECONDS = int(
    os.getenv("LOSS_DEFECT_CHECK_INTERVAL_SECONDS", "1800") or "1800"
)
FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS = int(
    os.getenv("FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS", "600") or "600"
)
FBO_ACCEPTANCE_INVOICE_PAGES = max(
    1,
    min(20, int(os.getenv("FBO_ACCEPTANCE_INVOICE_PAGES", "5") or "5")),
)
LOGISTICS_REMINDER_CHECK_INTERVAL_SECONDS = max(
    300,
    int(os.getenv("LOGISTICS_REMINDER_CHECK_INTERVAL_SECONDS", "1800") or "1800"),
)
LOGISTICS_REMINDER_INVOICE_PAGES = max(
    1,
    min(20, int(os.getenv("LOGISTICS_REMINDER_INVOICE_PAGES", "5") or "5")),
)
LOGISTICS_REMINDER_RETURN_PAGES = max(
    1,
    min(20, int(os.getenv("LOGISTICS_REMINDER_RETURN_PAGES", "5") or "5")),
)
UZUM_API_MIN_INTERVAL_SECONDS = max(
    0.1,
    float(os.getenv("UZUM_API_MIN_INTERVAL_SECONDS", "1.0") or "1.0"),
)
UZUM_API_429_RETRIES = max(
    0,
    min(5, int(os.getenv("UZUM_API_429_RETRIES", "3") or "3")),
)
UZUM_API_429_BASE_DELAY_SECONDS = max(
    2.0,
    float(os.getenv("UZUM_API_429_BASE_DELAY_SECONDS", "10") or "10"),
)
UZUM_API_429_MAX_DELAY_SECONDS = max(
    UZUM_API_429_BASE_DELAY_SECONDS,
    float(os.getenv("UZUM_API_429_MAX_DELAY_SECONDS", "60") or "60"),
)
WATCH_STOCK_CACHE_SECONDS = max(
    30,
    int(os.getenv("WATCH_STOCK_CACHE_SECONDS", "240") or "240"),
)
SALES_WATCH_FAST_LOOKBACK_HOURS = max(
    24,
    int(os.getenv("SALES_WATCH_FAST_LOOKBACK_HOURS", "36") or "36"),
)
SALES_WATCH_FULL_SCAN_INTERVAL_SECONDS = max(
    900,
    int(os.getenv("SALES_WATCH_FULL_SCAN_INTERVAL_SECONDS", "3600") or "3600"),
)
FBO_ACCEPTANCE_FAST_PAGES = max(
    1,
    min(
        FBO_ACCEPTANCE_INVOICE_PAGES,
        int(os.getenv("FBO_ACCEPTANCE_FAST_PAGES", "2") or "2"),
    ),
)
FBO_ACCEPTANCE_FULL_SCAN_INTERVAL_SECONDS = max(
    1800,
    int(os.getenv("FBO_ACCEPTANCE_FULL_SCAN_INTERVAL_SECONDS", "3600") or "3600"),
)
FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS = max(
    900,
    int(
        os.getenv(
            "FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS",
            "3600",
        )
        or "3600"
    ),
)

# Узум периодически отвечает 429. В r34 запросы распределяются по отпечатку
# API-ключа и приоритету: действие пользователя не стоит за глубоким фоновым
# отчётом другого магазина.
_UZUM_API_SCHEDULER = PriorityRequestScheduler(
    min_interval=UZUM_API_MIN_INTERVAL_SECONDS,
    max_concurrent=max(
        1,
        min(32, int(os.getenv("UZUM_API_MAX_CONCURRENT", "8") or "8")),
    ),
)
_UZUM_API_METRICS = ApiMetrics(
    max_samples=max(
        1000,
        int(os.getenv("UZUM_API_METRICS_MAX_SAMPLES", "20000") or "20000"),
    )
)
_USER_OPERATION_METRICS = ApiMetrics(
    max_samples=max(
        1000,
        int(
            os.getenv("USER_OPERATION_METRICS_MAX_SAMPLES", "20000")
            or "20000"
        ),
    )
)


def _is_uzum_rate_limit_error(error: BaseException) -> bool:
    text = str(error).lower()
    return (
        "error 429" in text
        or " 429:" in text
        or "status 429" in text
        or "too many requests" in text
        or "rate limit" in text
    )


def _uzum_access_error_kind(error: BaseException) -> str | None:
    """Classify expected Uzum access failures without exposing tokens."""
    text = str(error).lower()
    if not ("403" in text or "forbidden" in text):
        return None
    if "token inactive" in text:
        return "token_inactive"
    if "shop is not available" in text:
        return "shop_unavailable"
    return "forbidden"


_WATCHER_ERROR_LOGGED_AT: dict[tuple[str, int, tuple[int, ...], str], float] = {}
WATCHER_ACCESS_ERROR_LOG_INTERVAL_SECONDS = max(
    300,
    int(os.getenv("WATCHER_ACCESS_ERROR_LOG_INTERVAL_SECONDS", "3600") or "3600"),
)


def _uzum_request_token_key(client: UzumClient) -> str:
    headers = getattr(client, "headers", {}) or {}
    authorization = str(headers.get("Authorization") or "")
    return _UZUM_API_SCHEDULER.token_key(authorization)


async def _rate_limited_uzum_request(
    client: UzumClient,
    method: str,
    path: str,
    **kwargs: Any,
) -> Any:
    token_key = _uzum_request_token_key(client)
    priority = request_priority(path)
    for attempt in range(UZUM_API_429_RETRIES + 1):
        queued_at = time.monotonic()
        await _UZUM_API_SCHEDULER.wait(token_key, priority=priority)
        queue_wait_ms = (time.monotonic() - queued_at) * 1000
        started_at = time.monotonic()
        try:
            async with _UZUM_API_SCHEDULER.semaphore():
                result = await client._request_transport(method, path, **kwargs)
            _UZUM_API_METRICS.record(
                path=path,
                status=200,
                duration_ms=(time.monotonic() - started_at) * 1000,
                queue_wait_ms=queue_wait_ms,
                priority=priority,
            )
            return result
        except Exception as error:
            _UZUM_API_METRICS.record(
                path=path,
                status=int(getattr(error, "status", 0) or 0),
                duration_ms=(time.monotonic() - started_at) * 1000,
                queue_wait_ms=queue_wait_ms,
                priority=priority,
            )
            if not _is_uzum_rate_limit_error(error):
                raise
            retry_after = float(getattr(error, "retry_after", 0) or 0)
            delay = max(
                retry_after,
                min(
                UZUM_API_429_MAX_DELAY_SECONDS,
                UZUM_API_429_BASE_DELAY_SECONDS * (2 ** attempt),
                ),
            )
            delay = min(
                UZUM_API_429_MAX_DELAY_SECONDS,
                delay + random.uniform(0.0, min(2.0, delay * 0.15)),
            )
            _UZUM_API_SCHEDULER.cooldown(token_key, delay)
            safe_path = str(path).split("?", 1)[0][:120]
            if attempt >= UZUM_API_429_RETRIES:
                logging.warning(
                    "Uzum API 429: retries exhausted method=%s path=%s; "
                    "token cooldown %.1fs remains active",
                    method,
                    safe_path,
                    delay,
                )
                raise
            logging.warning(
                "Uzum API 429: retry %s/%s in %.1fs method=%s path=%s",
                attempt + 1,
                UZUM_API_429_RETRIES,
                delay,
                method,
                safe_path,
            )
    raise RuntimeError("Unreachable Uzum API retry state")


UzumClient.configure_request_policy(_rate_limited_uzum_request)


def _log_watcher_api_failure(
    watcher: str,
    error: BaseException,
    *,
    shop_id: int,
    telegram_ids: list[int],
) -> None:
    if _is_uzum_rate_limit_error(error):
        logging.warning(
            "%s: Uzum API rate limit for shop=%s users=%s; "
            "snapshot kept, retry on next cycle",
            watcher,
            shop_id,
            telegram_ids,
        )
        return

    access_kind = _uzum_access_error_kind(error)
    if access_kind:
        users_key = tuple(sorted(int(value) for value in telegram_ids))
        throttle_key = (str(watcher), int(shop_id), users_key, access_kind)
        now_mono = time.monotonic()
        last_logged = float(_WATCHER_ERROR_LOGGED_AT.get(throttle_key, 0.0))
        if now_mono - last_logged < WATCHER_ACCESS_ERROR_LOG_INTERVAL_SECONDS:
            return
        _WATCHER_ERROR_LOGGED_AT[throttle_key] = now_mono

        if access_kind == "token_inactive":
            reason = "API token is inactive; user must reconnect with a new Uzum API key"
        elif access_kind == "shop_unavailable":
            reason = "shop is unavailable for this token; reconnect or select an accessible shop"
        else:
            reason = "Uzum denied access to this shop or endpoint"
        logging.warning(
            "%s: access unavailable shop=%s users=%s reason=%s; "
            "watcher state kept, retry will continue without traceback spam",
            watcher,
            shop_id,
            telegram_ids,
            reason,
        )
        return

    logging.exception(
        "%s: failed shop=%s users=%s",
        watcher,
        shop_id,
        telegram_ids,
    )
TRIAL_DAYS = int(os.getenv("TRIAL_DAYS", "3") or "3")
SUBSCRIPTION_PRICE_TEXT = os.getenv("SUBSCRIPTION_PRICE_TEXT", "300 000 сум / 1 месяц").strip()
PAYMENT_TEXT = os.getenv(
    "PAYMENT_TEXT",
    "Нажмите кнопку ниже, напишите администратору и отправьте чек. После проверки доступ будет продлён."
).strip()
PAYMENT_REQUISITES = os.getenv("PAYMENT_REQUISITES", "").strip().replace("\\n", "\n")
PAYMENT_PLANS: dict[int, dict[str, Any]] = {
    1: {"months": 1, "days": 30, "amount": 300_000, "ru": "1 месяц", "uz": "1 oy"},
    3: {"months": 3, "days": 90, "amount": 800_000, "ru": "3 месяца", "uz": "3 oy"},
    6: {"months": 6, "days": 180, "amount": 1_500_000, "ru": "6 месяцев", "uz": "6 oy"},
}
SUBSCRIPTION_PLANS_TEXT = os.getenv(
    "SUBSCRIPTION_PLANS_TEXT",
    "1 месяц — 300 000 сум\n3 месяца — 800 000 сум\n6 месяцев — 1 500 000 сум\n\nБез ограничений по количеству магазинов продавца"
).strip()
SUBSCRIPTION_PLANS_TEXT_UZ = os.getenv(
    "SUBSCRIPTION_PLANS_TEXT_UZ",
    "1 oy — 300 000 so‘m\n3 oy — 800 000 so‘m\n6 oy — 1 500 000 so‘m\n\nSotuvchining do‘konlari soni cheklanmagan"
).strip()
ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "azmt_one").strip().lstrip("@")
ADMIN_CONTACT_URL = os.getenv("ADMIN_CONTACT_URL", "").strip()
VIDEO_INSTRUCTION_URL = os.getenv("VIDEO_INSTRUCTION_URL", "https://t.me/uzum_assist_bot/2").strip()

# Telegram ↔ веб-кабинет.
# WEB_SYNC_SECRET должен полностью совпадать с BOT_SYNC_SECRET на сайте.
WEB_APP_URL = os.getenv("WEB_APP_URL", "").strip().rstrip("/")
WEB_SYNC_SECRET = os.getenv("WEB_SYNC_SECRET", "").strip()
WEB_ALLOWED_ORIGINS = {
    value.strip().rstrip("/")
    for value in os.getenv("WEB_ALLOWED_ORIGINS", WEB_APP_URL).split(",")
    if value.strip()
}
WEB_SYNC_TIMEOUT_SECONDS = max(5, min(60, int(os.getenv("WEB_SYNC_TIMEOUT_SECONDS", "25") or "25")))

# Два уровня подключения магазина:
# 1) личный Seller OpenAPI-ключ продавца — продажи, остатки, финансы, отчёты и
#    уведомления, но без отзывов и FBO-таймслотов;
# 2) полное подключение — тот же личный OpenAPI-ключ продавца плюс отдельная
#    веб-сессия служебного менеджера Seller.pro.uz для отзывов и таймслотов.
#
# Uzum не разрешает сотруднику-менеджеру выпускать OpenAPI-ключ магазина.
# Поэтому служебного OpenAPI-ключа не существует и сервер его не запрашивает.
# Клиент не передаёт пароль, SMS-код или токены веб-сессии: он отправляет свой
# обычный API-ключ и добавляет служебный номер менеджером выбранного магазина.
# Привязка Shop ID к Telegram-пользователю подтверждается администратором.
STAFF_PHONE = (
    os.getenv("FBO_SERVICE_PHONE", "").strip()
    or os.getenv("MANAGER_SERVICE_PHONE", "").strip()
    or os.getenv("STAFF_PHONE", "").strip()
    or os.getenv("BOT_STAFF_PHONE", "").strip()
    or os.getenv("TECHNICAL_STAFF_PHONE", "").strip()
)
STAFF_CONNECT_ENABLED = (
    os.getenv("MANAGER_CONNECT_ENABLED", "1").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)

FBO_BOOKING_ENABLED = (
    os.getenv("FBO_BOOKING_ENABLED", "0").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)
_FBO_BOOKING_LIVE_REQUESTED = (
    os.getenv("FBO_BOOKING_LIVE_ENABLED", "0").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)
FBO_BOOKING_LIVE_ENABLED = (
    _FBO_BOOKING_LIVE_REQUESTED
    and os.getenv("FBO_BOOKING_LIVE_ACK", "").strip()
    == "R34-I-ACCEPT-LIVE-BOOKING-RISK"
)
if _FBO_BOOKING_LIVE_REQUESTED and not FBO_BOOKING_LIVE_ENABLED:
    logging.warning(
        "FBO live booking request ignored: R34 safety acknowledgement is absent"
    )
_FBO_RESCHEDULE_REQUESTED = (
    os.getenv("FBO_RESCHEDULE_ENABLED", "0").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)
FBO_RESCHEDULE_ENABLED = (
    FBO_BOOKING_LIVE_ENABLED
    and _FBO_RESCHEDULE_REQUESTED
    and os.getenv("FBO_RESCHEDULE_ACK", "").strip()
    == "R42-I-ACCEPT-ONE-TIMESLOT-CHANGE"
)
if _FBO_RESCHEDULE_REQUESTED and not FBO_RESCHEDULE_ENABLED:
    logging.warning(
        "FBO reschedule request ignored: live booking or the r42 "
        "reschedule acknowledgement is absent"
    )
FBO_CABINET_BASE_URL = os.getenv(
    "FBO_CABINET_BASE_URL",
    "https://api-seller.uzum.uz/api",
).strip().rstrip("/")
FBO_CABINET_ACCESS_TOKEN = os.getenv("FBO_CABINET_ACCESS_TOKEN", "").strip()
FBO_CABINET_REFRESH_TOKEN = os.getenv("FBO_CABINET_REFRESH_TOKEN", "").strip()
FBO_CABINET_SESSION_RESET = (
    os.getenv("FBO_CABINET_SESSION_RESET", "0").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)
FBO_SERVICE_PHONE = (
    os.getenv("FBO_SERVICE_PHONE", "").strip()
    or STAFF_PHONE
)
FBO_SLOT_CHECK_INTERVAL_SECONDS = max(
    30,
    int(os.getenv("FBO_SLOT_CHECK_INTERVAL_SECONDS", "60") or "60"),
)
FBO_SLOT_URGENT_INTERVAL_SECONDS = max(
    10,
    min(
        30,
        int(os.getenv("FBO_SLOT_URGENT_INTERVAL_SECONDS", "12") or "12"),
    ),
)
FBO_SLOT_MAX_REQUESTS_PER_CYCLE = max(
    1,
    min(
        100,
        int(os.getenv("FBO_SLOT_MAX_REQUESTS_PER_CYCLE", "20") or "20"),
    ),
)
FBO_SLOT_LOOKAHEAD_DAYS = max(
    1,
    min(30, int(os.getenv("FBO_SLOT_LOOKAHEAD_DAYS", "14") or "14")),
)
FBO_CABINET_TIMEOUT_SECONDS = max(
    5,
    min(60, int(os.getenv("FBO_CABINET_TIMEOUT_SECONDS", "25") or "25")),
)
FINANCE_REPORT_MAX_PAGES = max(
    10, min(500, int(os.getenv("FINANCE_REPORT_MAX_PAGES", "100") or "100"))
)
SMART_LOW_STOCK_DAYS = int(os.getenv("SMART_LOW_STOCK_DAYS", "3") or "3")
TOP_PRODUCTS_DAYS = int(os.getenv("TOP_PRODUCTS_DAYS", "30") or "30")
DEAD_STOCK_DAYS = int(os.getenv("DEAD_STOCK_DAYS", "30") or "30")
LOW_MARGIN_THRESHOLD_PERCENT = float(os.getenv("LOW_MARGIN_THRESHOLD_PERCENT", "10") or "10")
DAILY_REPORTS = (
    os.getenv("DAILY_REPORTS", "0").strip().lower()
    not in {"0", "false", "no", "off"}
)
DAILY_REPORT_HOUR_UZT = int(os.getenv("DAILY_REPORT_HOUR_UZT", "9") or "9")
SUBSCRIPTION_REMINDERS = (
    os.getenv("SUBSCRIPTION_REMINDERS", "1").strip().lower()
    not in {"0", "false", "no", "off"}
)
SUBSCRIPTION_REMINDER_DAYS = parse_reminder_days(
    os.getenv("SUBSCRIPTION_REMINDER_DAYS", "7,3,1")
)
SUBSCRIPTION_EXPIRED_QUEUE_DAYS = max(
    1, int(os.getenv("SUBSCRIPTION_EXPIRED_QUEUE_DAYS", "7") or "7")
)
SUBSCRIPTION_ADMIN_DIGEST_HOUR_UZT = max(
    0, min(23, int(os.getenv("SUBSCRIPTION_ADMIN_DIGEST_HOUR_UZT", "9") or "9"))
)

# Печать SKU-этикеток через официальный Uzum Seller OpenAPI.
# Swagger разрешает до 100 SKU и до 100 этикеток на один SKU.
BARCODE_MAX_SKUS = min(100, max(1, int(os.getenv("BARCODE_MAX_SKUS", "100") or "100")))
BARCODE_MAX_AMOUNT_PER_SKU = 100
# Дополнительный безопасный лимит, чтобы PDF не получился слишком большим для Telegram.
BARCODE_MAX_TOTAL_LABELS = min(5000, max(1, int(os.getenv("BARCODE_MAX_TOTAL_LABELS", "1000") or "1000")))
MAX_CONCURRENT_USER_HANDLERS = max(
    5,
    min(
        500,
        int(os.getenv("MAX_CONCURRENT_USER_HANDLERS", "40") or "40"),
    ),
)

def _parse_telegram_ids(*keys: str) -> set[int]:
    """Read Telegram IDs from BotHost variables despite spaces/quotes/newlines."""
    import re

    ids: set[int] = set()
    for key in keys:
        raw = str(os.getenv(key, "") or "")
        for value in re.findall(r"(?<!\d)\d{5,20}(?!\d)", raw):
            try:
                ids.add(int(value))
            except (TypeError, ValueError):
                continue
    return ids


OWNER_IDS = _parse_telegram_ids(
    "OWNER_IDS",
    "OWNER_TELEGRAM_ID",
    "OWNER_ID",
)
SECURITY_IDS = _parse_telegram_ids("SECURITY_IDS")
BILLING_IDS = _parse_telegram_ids("BILLING_IDS")
OPERATIONS_IDS = _parse_telegram_ids(
    "OPERATIONS_IDS",
    "MANAGER_IDS",
    "ADMIN_IDS",
)
SUPPORT_IDS = _parse_telegram_ids("SUPPORT_IDS")
ADMIN_IDS = (
    OWNER_IDS
    | SECURITY_IDS
    | BILLING_IDS
    | OPERATIONS_IDS
    | SUPPORT_IDS
)
MANAGER_IDS = ADMIN_IDS - OWNER_IDS
logging.info(
    "ADMIN_ROLES_LOADED owners=%s security=%s billing=%s operations=%s support=%s",
    sorted(OWNER_IDS),
    sorted(SECURITY_IDS),
    sorted(BILLING_IDS),
    sorted(OPERATIONS_IDS),
    sorted(SUPPORT_IDS),
)

if not TELEGRAM_BOT_TOKEN:
    raise RuntimeError(
        "TELEGRAM_BOT_TOKEN is empty. Set it in BotHost environment variables."
    )

# База и шифрование Uzum API-токена
db = Database(DB_PATH)
SQLITE_BUSY_TIMEOUT_MS = max(
    1000, min(60000, int(os.getenv("SQLITE_BUSY_TIMEOUT_MS", "10000") or "10000"))
)
SQLITE_WAL = (
    os.getenv("SQLITE_WAL", "1").strip().lower()
    not in {"0", "false", "no", "off"}
)
if SQLITE_WAL:
    try:
        with db.connect() as _conn:
            _conn.execute("PRAGMA journal_mode=WAL")
            _conn.execute("PRAGMA synchronous=NORMAL")
    except Exception:
        logging.exception("SQLite WAL could not be enabled; continuing with default mode")
cipher = TokenCipher(SELLER_ENCRYPTION_KEYS)
manager_cipher = TokenCipher(MANAGER_ENCRYPTION_KEYS)
profile_cipher = TokenCipher(PROFILE_ENCRYPTION_KEYS)
_applied_release_migrations = apply_release_migrations(db.connect)
access_control = AccessControl(db.connect)
if _applied_release_migrations:
    logging.info(
        "DATABASE_MIGRATIONS_APPLIED versions=%s",
        _applied_release_migrations,
    )


def track_product_event(
    telegram_id: int,
    event_name: str,
    *,
    shop_id: int | None = None,
    properties: dict[str, Any] | None = None,
    first_value: bool = False,
) -> None:
    """Analytics must never block the client action it describes."""

    try:
        event_properties = dict(properties or {})
        event_properties.setdefault(
            "access_level",
            subscription_access_level(int(telegram_id)),
        )
        record_event(
            db.connect,
            telegram_id=int(telegram_id),
            shop_id=shop_id,
            event_name=event_name,
            properties=event_properties,
            first_value=first_value,
        )
    except Exception:
        logging.exception(
            "Product analytics write failed event=%s user=%s shop=%s",
            event_name,
            telegram_id,
            shop_id,
        )


bot = Bot(
    TELEGRAM_BOT_TOKEN,
    default=DefaultBotProperties(parse_mode=ParseMode.HTML),
)
dp = Dispatcher()

# --- Подписки / бесплатный демо-доступ ---
def _utc_now() -> datetime:
    return datetime.now(timezone.utc)


def _dt_to_db(dt: datetime | None) -> str | None:
    if dt is None:
        return None
    return dt.astimezone(timezone.utc).isoformat(timespec="seconds")


def _dt_from_db(value: Any) -> datetime | None:
    if not value:
        return None
    try:
        text = str(value).replace("Z", "+00:00")
        dt = datetime.fromisoformat(text)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    except Exception:
        return None


def _fmt_dt(value: Any) -> str:
    dt = value if isinstance(value, datetime) else _dt_from_db(value)
    if not dt:
        return "—"
    return dt.astimezone(timezone(timedelta(hours=5))).strftime("%d.%m.%Y %H:%M")


def is_admin(telegram_id: int | None) -> bool:
    return bool(
        telegram_id is not None
        and access_control.has(int(telegram_id), "users.view")
    )


def is_owner(telegram_id: int | None) -> bool:
    return access_control.is_owner(telegram_id)


def has_admin_permission(
    telegram_id: int | None,
    permission: str,
) -> bool:
    return access_control.has(telegram_id, permission)


def all_admin_ids() -> set[int]:
    return access_control.all_staff_ids()


def all_owner_ids() -> set[int]:
    return {
        telegram_id
        for telegram_id in all_admin_ids()
        if access_control.is_owner(telegram_id)
    }


@schema_once
def init_subscription_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS subscriptions (
                telegram_id INTEGER PRIMARY KEY,
                trial_started_at TEXT,
                trial_until TEXT,
                subscription_until TEXT,
                blocked INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS trial_redemptions (
                telegram_id INTEGER PRIMARY KEY,
                started_at TEXT NOT NULL,
                trial_until TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS trial_redemption_tokens (
                token_fingerprint TEXT PRIMARY KEY,
                telegram_id INTEGER NOT NULL,
                redeemed_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS trial_redemption_shops (
                shop_id INTEGER PRIMARY KEY,
                telegram_id INTEGER NOT NULL,
                token_fingerprint TEXT NOT NULL,
                redeemed_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS trial_notice_state (
                telegram_id INTEGER PRIMARY KEY,
                connected_notice_sent_at TEXT,
                day_before_notice_sent_at TEXT,
                expired_notice_sent_at TEXT,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_trial_redemption_shops_user
            ON trial_redemption_shops (telegram_id)
            """
        )
        conn.commit()


def backfill_demo_redemptions_from_existing_connections() -> dict[str, int]:
    """Register identifiers already used by historical r22 subscriptions.

    The r23 anti-abuse tables are new.  Without this migration, an API key or
    Shop ID from an older demo would only become known after that seller next
    opened the bot.  Backfilling hashed token fingerprints and saved Shop IDs
    closes that window while preserving all existing subscription dates.
    """
    counters = {"users": 0, "tokens": 0, "shops": 0, "decrypt_failed": 0}
    now = _utc_now()
    now_text = _dt_to_db(now) or ""
    with db.connect() as conn:
        try:
            rows = conn.execute(
                """
                SELECT
                    s.telegram_id,
                    s.trial_started_at,
                    s.trial_until,
                    s.subscription_until,
                    s.created_at,
                    u.uzum_token_encrypted,
                    u.default_shop_id
                FROM subscriptions AS s
                LEFT JOIN users AS u
                  ON u.telegram_id = s.telegram_id
                WHERE s.trial_started_at IS NOT NULL
                   OR s.trial_until IS NOT NULL
                   OR s.subscription_until IS NOT NULL
                """
            ).fetchall()
        except sqlite3.OperationalError:
            # Some isolated test/first-boot databases create ``users`` later.
            return counters

        shop_ids_by_user: dict[int, set[int]] = {}
        try:
            saved_shops = conn.execute(
                "SELECT telegram_id, shop_id FROM shops"
            ).fetchall()
        except sqlite3.OperationalError:
            saved_shops = []
        for saved_shop in saved_shops:
            try:
                shop_ids_by_user.setdefault(
                    int(saved_shop["telegram_id"]),
                    set(),
                ).add(int(saved_shop["shop_id"]))
            except (KeyError, TypeError, ValueError):
                continue

        for raw_row in rows:
            row = dict(raw_row)
            telegram_id = int(row["telegram_id"])
            started_at = (
                row.get("trial_started_at")
                or row.get("created_at")
                or now_text
            )
            trial_until = (
                row.get("trial_until")
                or row.get("subscription_until")
                or started_at
            )
            before = conn.total_changes
            conn.execute(
                """
                INSERT OR IGNORE INTO trial_redemptions
                    (telegram_id, started_at, trial_until)
                VALUES (?, ?, ?)
                """,
                (telegram_id, str(started_at), str(trial_until)),
            )
            counters["users"] += int(conn.total_changes > before)
            historical_trial_until = _dt_from_db(row.get("trial_until"))
            expired_notice_at = (
                now_text
                if historical_trial_until is not None
                and historical_trial_until <= now
                else None
            )
            conn.execute(
                """
                INSERT INTO trial_notice_state (
                    telegram_id,
                    connected_notice_sent_at,
                    expired_notice_sent_at,
                    updated_at
                )
                VALUES (?, ?, ?, ?)
                ON CONFLICT(telegram_id) DO UPDATE SET
                    connected_notice_sent_at = COALESCE(
                        trial_notice_state.connected_notice_sent_at,
                        excluded.connected_notice_sent_at
                    ),
                    expired_notice_sent_at = COALESCE(
                        trial_notice_state.expired_notice_sent_at,
                        excluded.expired_notice_sent_at
                    ),
                    updated_at = excluded.updated_at
                """,
                (telegram_id, now_text, expired_notice_at, now_text),
            )

            encrypted_token = row.get("uzum_token_encrypted")
            if not encrypted_token:
                continue
            try:
                token = cipher.decrypt(str(encrypted_token))
                token_fingerprint = _demo_token_fingerprint(token)
            except Exception:
                counters["decrypt_failed"] += 1
                continue

            before = conn.total_changes
            conn.execute(
                """
                INSERT OR IGNORE INTO trial_redemption_tokens
                    (token_fingerprint, telegram_id, redeemed_at)
                VALUES (?, ?, ?)
                """,
                (token_fingerprint, telegram_id, str(started_at)),
            )
            counters["tokens"] += int(conn.total_changes > before)

            shop_ids = shop_ids_by_user.get(telegram_id, set())
            default_shop_id = row.get("default_shop_id")
            try:
                if default_shop_id is not None:
                    shop_ids.add(int(default_shop_id))
            except (TypeError, ValueError):
                pass
            for shop_id in shop_ids:
                before = conn.total_changes
                conn.execute(
                    """
                    INSERT OR IGNORE INTO trial_redemption_shops
                        (shop_id, telegram_id, token_fingerprint, redeemed_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (shop_id, telegram_id, token_fingerprint, str(started_at)),
                )
                counters["shops"] += int(conn.total_changes > before)
        conn.commit()
    return counters


def get_subscription_row(telegram_id: int) -> dict[str, Any] | None:
    with db.connect() as conn:
        row = conn.execute("SELECT * FROM subscriptions WHERE telegram_id = ?", (int(telegram_id),)).fetchone()
    return dict(row) if row else None


def ensure_subscription(telegram_id: int) -> dict[str, Any]:
    row = get_subscription_row(telegram_id)
    if row:
        return row
    now = _utc_now()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO subscriptions
            (telegram_id, trial_started_at, trial_until, subscription_until, blocked, created_at, updated_at)
            VALUES (?, NULL, NULL, NULL, 0, ?, ?)
            """,
            (int(telegram_id), _dt_to_db(now), _dt_to_db(now)),
        )
        conn.commit()
    return get_subscription_row(telegram_id) or {}


def _demo_token_fingerprint(token: str, *, shared_scope: str | None = None) -> str:
    source = (
        f"shared:{str(shared_scope).strip()}"
        if shared_scope is not None
        else f"seller:{str(token or '').strip()}"
    )
    return hashlib.sha256(source.encode("utf-8")).hexdigest()


def _demo_shop_ids(shops: Iterable[Any]) -> list[int]:
    result: set[int] = set()
    for shop in shops:
        value: Any = shop
        if isinstance(shop, dict):
            value = next(
                (
                    shop.get(key)
                    for key in ("id", "shopId", "shop_id", "storeId")
                    if shop.get(key) is not None
                ),
                None,
            )
        try:
            if value is not None:
                result.add(int(value))
        except (TypeError, ValueError):
            continue
    return sorted(result)


def activate_demo_after_connection(
    telegram_id: int,
    token: str,
    shops: Iterable[Any],
    *,
    shared_token_scope: str | None = None,
) -> dict[str, Any]:
    """Activate the one-time demo only after a verified shop connection.

    Existing subscription dates are never restarted or shortened.  For new
    users, Telegram ID, API key fingerprint and every connected Shop ID are
    registered transactionally so the same demo cannot be issued twice.
    """
    telegram_id = int(telegram_id)
    ensure_subscription(telegram_id)
    now = _utc_now()
    now_text = _dt_to_db(now) or ""
    trial_until = now + timedelta(days=TRIAL_DAYS)
    trial_until_text = _dt_to_db(trial_until) or ""
    token_fingerprint = _demo_token_fingerprint(
        token,
        shared_scope=shared_token_scope,
    )
    shop_ids = _demo_shop_ids(shops)

    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        raw_row = conn.execute(
            "SELECT * FROM subscriptions WHERE telegram_id = ?",
            (telegram_id,),
        ).fetchone()
        row = dict(raw_row) if raw_row else {}
        paid_until = _dt_from_db(row.get("subscription_until"))
        existing_started = _dt_from_db(row.get("trial_started_at"))
        existing_until = _dt_from_db(row.get("trial_until"))

        def register_identifiers(started_at: str, until: str) -> None:
            conn.execute(
                """
                INSERT OR IGNORE INTO trial_redemptions
                    (telegram_id, started_at, trial_until)
                VALUES (?, ?, ?)
                """,
                (telegram_id, started_at, until),
            )
            conn.execute(
                """
                INSERT OR IGNORE INTO trial_redemption_tokens
                    (token_fingerprint, telegram_id, redeemed_at)
                VALUES (?, ?, ?)
                """,
                (token_fingerprint, telegram_id, now_text),
            )
            for shop_id in shop_ids:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO trial_redemption_shops
                        (shop_id, telegram_id, token_fingerprint, redeemed_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (shop_id, telegram_id, token_fingerprint, now_text),
                )

        # Preserve every historical/manual date exactly as it is.  Reconnecting
        # a shop only registers any newly seen identifiers; it never restarts
        # the countdown.
        if existing_started or existing_until:
            register_identifiers(
                _dt_to_db(existing_started) or now_text,
                _dt_to_db(existing_until) or now_text,
            )
            conn.commit()
            if paid_until and paid_until > now:
                status = "paid"
            elif existing_until and existing_until > now:
                status = "active"
            else:
                status = "expired"
            return {
                "status": status,
                "trial_until": existing_until,
                "started": False,
                "reason": "existing_dates",
            }

        # A paid user does not need a later free period.  Register the connected
        # identifiers and mark the unused demo as consumed without affecting
        # the paid subscription date.
        if paid_until and paid_until > now:
            conn.execute(
                """
                UPDATE subscriptions
                SET trial_started_at = ?, trial_until = ?, updated_at = ?
                WHERE telegram_id = ?
                """,
                (now_text, now_text, now_text, telegram_id),
            )
            register_identifiers(now_text, now_text)
            conn.commit()
            return {
                "status": "paid",
                "trial_until": None,
                "started": False,
                "reason": "paid",
            }

        reused: list[str] = []
        if conn.execute(
            "SELECT 1 FROM trial_redemptions WHERE telegram_id = ?",
            (telegram_id,),
        ).fetchone():
            reused.append("telegram")
        if conn.execute(
            "SELECT 1 FROM trial_redemption_tokens WHERE token_fingerprint = ?",
            (token_fingerprint,),
        ).fetchone():
            reused.append("token")
        if shop_ids:
            placeholders = ",".join("?" for _ in shop_ids)
            if conn.execute(
                f"SELECT 1 FROM trial_redemption_shops WHERE shop_id IN ({placeholders}) LIMIT 1",
                tuple(shop_ids),
            ).fetchone():
                reused.append("shop")

        if reused:
            # Store an already-finished interval so this account cannot retry
            # with another token and does not look like a not-yet-started demo.
            conn.execute(
                """
                UPDATE subscriptions
                SET trial_started_at = ?, trial_until = ?, updated_at = ?
                WHERE telegram_id = ?
                """,
                (now_text, now_text, now_text, telegram_id),
            )
            register_identifiers(now_text, now_text)
            conn.commit()
            return {
                "status": "already_used",
                "trial_until": now,
                "started": False,
                "reason": ",".join(reused),
            }

        conn.execute(
            """
            UPDATE subscriptions
            SET trial_started_at = ?, trial_until = ?, blocked = 0, updated_at = ?
            WHERE telegram_id = ?
            """,
            (now_text, trial_until_text, now_text, telegram_id),
        )
        register_identifiers(now_text, trial_until_text)
        conn.execute(
            """
            INSERT INTO trial_notice_state (telegram_id, updated_at)
            VALUES (?, ?)
            ON CONFLICT(telegram_id) DO UPDATE SET
                connected_notice_sent_at = NULL,
                day_before_notice_sent_at = NULL,
                expired_notice_sent_at = NULL,
                updated_at = excluded.updated_at
            """,
            (telegram_id, now_text),
        )
        conn.commit()

    return {
        "status": "active",
        "trial_until": trial_until,
        "started": True,
        "reason": "new",
    }


def subscription_active_until(row: dict[str, Any] | None) -> datetime | None:
    if not row:
        return None
    dates = [_dt_from_db(row.get("trial_until")), _dt_from_db(row.get("subscription_until"))]
    dates = [d for d in dates if d is not None]
    return max(dates) if dates else None


def has_active_subscription(telegram_id: int) -> bool:
    return subscription_access_level(telegram_id) in {"admin", "paid", "trial"}


# Trial is intentionally useful but limited: it demonstrates the two core
# outcomes of Seller Pro without providing the full paid product.
TRIAL_ALLOWED_FEATURES = frozenset(
    {
        "sales_notifications",
        "sales_today",
        "morning_report",
    }
)


def subscription_access_level(telegram_id: int) -> str:
    """Return one stable access level for UI, handlers and background jobs."""
    telegram_id = int(telegram_id)
    if is_admin(telegram_id):
        return "admin"

    row = ensure_subscription(telegram_id)
    if int(row.get("blocked") or 0) == 1:
        return "blocked"

    now = _utc_now()
    paid_until = _dt_from_db(row.get("subscription_until"))
    if paid_until and paid_until > now:
        return "paid"

    trial_until = _dt_from_db(row.get("trial_until"))
    if trial_until and trial_until > now:
        return "trial"

    if (
        not _dt_from_db(row.get("trial_started_at"))
        and not trial_until
        and not paid_until
    ):
        return "pending"

    return "expired"


def has_paid_subscription(telegram_id: int) -> bool:
    return subscription_access_level(telegram_id) in {"admin", "paid"}


def feature_access_allowed(telegram_id: int, feature: str) -> bool:
    level = subscription_access_level(telegram_id)
    if level in {"admin", "paid"}:
        return True
    return level == "trial" and str(feature) in TRIAL_ALLOWED_FEATURES


def demo_remaining_text(telegram_id: int, lang: str | None = None) -> str:
    row = ensure_subscription(telegram_id)
    until = _dt_from_db(row.get("trial_until"))
    seconds = max(0, int((until - _utc_now()).total_seconds())) if until else 0
    lang = normalize_lang(lang or get_user_language(telegram_id))
    if seconds <= 0:
        return "tugagan" if lang == "uz" else "закончился"
    days, remainder = divmod(seconds, 24 * 60 * 60)
    hours = int(remainder // (60 * 60))
    if days == 0 and hours == 0:
        hours = 1
    if lang == "uz":
        parts = ([f"{days} kun"] if days else []) + ([f"{hours} soat"] if hours else [])
    else:
        parts = ([f"{days} дн."] if days else []) + ([f"{hours} ч."] if hours else [])
    return " ".join(parts)


def demo_status_banner(telegram_id: int, lang: str | None = None) -> str:
    lang = normalize_lang(lang or get_user_language(telegram_id))
    remaining = demo_remaining_text(telegram_id, lang)
    if lang == "uz":
        return (
            "🎁 <b>Cheklangan bepul demo-kirish</b>\n"
            f"Qoldi: <b>{remaining}</b>\n"
            "3 ta asosiy imkoniyat ochiq. Qolganlari to‘liq obunada."
        )
    return (
        "🎁 <b>Бесплатный демо-доступ с ограничениями</b>\n"
        f"Осталось: <b>{remaining}</b>\n"
        "Открыты 3 базовые функции. Остальные доступны по подписке."
    )


_TRIAL_NOTICE_COLUMNS = {
    "connected": "connected_notice_sent_at",
    "day_before": "day_before_notice_sent_at",
    "expired": "expired_notice_sent_at",
}


def trial_notice_was_sent(telegram_id: int, notice: str) -> bool:
    column = _TRIAL_NOTICE_COLUMNS.get(str(notice))
    if column is None:
        raise ValueError(f"Unknown demo notice: {notice}")
    init_subscription_tables()
    with db.connect() as conn:
        row = conn.execute(
            f"SELECT {column} FROM trial_notice_state WHERE telegram_id = ?",
            (int(telegram_id),),
        ).fetchone()
    return bool(row and row[column])


def mark_trial_notice_sent(telegram_id: int, notice: str) -> None:
    column = _TRIAL_NOTICE_COLUMNS.get(str(notice))
    if column is None:
        raise ValueError(f"Unknown demo notice: {notice}")
    now_text = _dt_to_db(_utc_now()) or ""
    init_subscription_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO trial_notice_state (telegram_id, updated_at)
            VALUES (?, ?)
            """,
            (int(telegram_id), now_text),
        )
        conn.execute(
            f"""
            UPDATE trial_notice_state
            SET {column} = COALESCE({column}, ?), updated_at = ?
            WHERE telegram_id = ?
            """,
            (now_text, now_text, int(telegram_id)),
        )
        conn.commit()


async def require_active_subscription(message: Message, telegram_id: int | None = None) -> bool:
    if telegram_id is None:
        telegram_id = upsert_from_message(message)
    ensure_subscription(int(telegram_id))
    if has_active_subscription(int(telegram_id)):
        return True
    await answer_message(message, 
        tr_user(int(telegram_id), "access_limited"),
        reply_markup=menu_for_message(message),
    )
    return False


async def require_premium_subscription(
    message: Message,
    telegram_id: int | None = None,
) -> bool:
    """Allow only a paid subscription or admin access.

    Trial users receive the plan selector, while expired/blocked users retain
    the existing access-ended screen.  The helper is also used for entry points
    such as the web cabinet that must never be opened by a saved old button.
    """
    if telegram_id is None:
        telegram_id = upsert_from_message(message)
    telegram_id = int(telegram_id)
    level = subscription_access_level(telegram_id)
    if level in {"admin", "paid"}:
        return True
    if level == "trial":
        await send_trial_premium_locked(message, telegram_id)
        return False
    await answer_message(message, 
        tr_user(telegram_id, "access_limited"),
        reply_markup=menu_for_message(message),
    )
    return False


def admin_only(telegram_id: int) -> bool:
    return is_admin(int(telegram_id))


def owner_only(telegram_id: int) -> bool:
    return is_owner(int(telegram_id))


def admin_contact_link() -> str | None:
    if ADMIN_CONTACT_URL:
        return ADMIN_CONTACT_URL
    if ADMIN_USERNAME:
        return f"https://t.me/{ADMIN_USERNAME}"
    return None


def admin_contact_markup() -> InlineKeyboardMarkup | None:
    url = admin_contact_link()
    if not url:
        return None
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text="✍️ Написать администратору", url=url)]]
    )


def video_instruction_markup(lang: str = "ru") -> InlineKeyboardMarkup | None:
    if not VIDEO_INSTRUCTION_URL:
        return None
    button_text = "▶️ Videoni ko‘rish" if normalize_lang(lang) == "uz" else "▶️ Смотреть видео"
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text=button_text, url=VIDEO_INSTRUCTION_URL)]]
    )


def help_links_markup(lang: str = "ru") -> InlineKeyboardMarkup | None:
    rows = []
    if VIDEO_INSTRUCTION_URL:
        rows.append([InlineKeyboardButton(
            text=("🎥 API ulash videosi" if normalize_lang(lang) == "uz" else "🎥 Видео подключения API"),
            url=VIDEO_INSTRUCTION_URL,
        )])
    admin_url = admin_contact_link()
    if admin_url:
        rows.append([InlineKeyboardButton(
            text=("✍️ Administratorga yozish" if normalize_lang(lang) == "uz" else "✍️ Написать администратору"),
            url=admin_url,
        )])
    if not rows:
        return None
    return InlineKeyboardMarkup(inline_keyboard=rows)


def admin_contact_text() -> str:
    if ADMIN_USERNAME:
        return f"@{escape(ADMIN_USERNAME)}"
    if ADMIN_CONTACT_URL:
        return escape(ADMIN_CONTACT_URL)
    return "администратору"


def extend_subscription_days(telegram_id: int, days: int) -> datetime:
    ensure_subscription(telegram_id)
    row = get_subscription_row(telegram_id) or {}
    now = _utc_now()
    candidates = [now, _dt_from_db(row.get("subscription_until")), _dt_from_db(row.get("trial_until"))]
    base = max([d for d in candidates if d is not None])
    new_until = base + timedelta(days=max(1, int(days)))
    with db.connect() as conn:
        conn.execute(
            "UPDATE subscriptions SET subscription_until = ?, blocked = 0, updated_at = ? WHERE telegram_id = ?",
            (_dt_to_db(new_until), _dt_to_db(now), int(telegram_id)),
        )
        conn.commit()
    return new_until


def set_trial_days(telegram_id: int, days: int) -> datetime:
    ensure_subscription(telegram_id)
    row = get_subscription_row(telegram_id) or {}
    now = _utc_now()
    current_until = _dt_from_db(row.get("trial_until"))
    base = max(now, current_until) if current_until is not None else now
    new_until = base + timedelta(days=max(1, int(days)))
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE subscriptions
            SET trial_started_at = COALESCE(trial_started_at, ?),
                trial_until = ?, blocked = 0, updated_at = ?
            WHERE telegram_id = ?
            """,
            (_dt_to_db(now), _dt_to_db(new_until), _dt_to_db(now), int(telegram_id)),
        )
        conn.commit()
    return new_until


def set_blocked(telegram_id: int, blocked: bool) -> None:
    ensure_subscription(telegram_id)
    now = _utc_now()
    with db.connect() as conn:
        conn.execute(
            "UPDATE subscriptions SET blocked = ?, updated_at = ? WHERE telegram_id = ?",
            (1 if blocked else 0, _dt_to_db(now), int(telegram_id)),
        )
        conn.commit()


@schema_once
def init_business_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS payment_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                amount INTEGER NOT NULL DEFAULT 0,
                days INTEGER NOT NULL DEFAULT 0,
                admin_id INTEGER,
                comment TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


@schema_once
def init_subscription_automation_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS subscription_reminder_queue (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                active_until TEXT NOT NULL,
                subscription_kind TEXT NOT NULL,
                milestone TEXT NOT NULL,
                days_remaining INTEGER NOT NULL DEFAULT 0,
                status TEXT NOT NULL DEFAULT 'pending',
                draft_text TEXT NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                reviewed_by INTEGER,
                reviewed_at TEXT,
                sent_at TEXT,
                last_error TEXT,
                UNIQUE (telegram_id, active_until, milestone)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_subscription_reminder_queue_status
            ON subscription_reminder_queue (status, active_until)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS subscription_automation_state (
                state_key TEXT PRIMARY KEY,
                state_value TEXT,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


@schema_once
def init_payment_request_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS payment_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                plan_months INTEGER NOT NULL,
                plan_days INTEGER NOT NULL,
                amount INTEGER NOT NULL,
                status TEXT NOT NULL DEFAULT 'awaiting_receipt',
                receipt_file_id TEXT,
                receipt_file_unique_id TEXT,
                receipt_type TEXT,
                reviewed_by INTEGER,
                reviewed_at TEXT,
                payment_history_id INTEGER,
                rejection_reason TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_payment_requests_status
            ON payment_requests (status, created_at)
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_payment_requests_user
            ON payment_requests (telegram_id, created_at)
            """
        )
        conn.commit()


def record_payment(telegram_id: int, amount: int, days: int, admin_id: int | None = None, comment: str = "") -> int:
    init_business_tables()
    with db.connect() as conn:
        cur = conn.execute(
            """
            INSERT INTO payment_history (telegram_id, amount, days, admin_id, comment, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (int(telegram_id), int(amount), int(days), int(admin_id) if admin_id else None, comment.strip(), _dt_to_db(_utc_now())),
        )
        conn.commit()
        return int(cur.lastrowid)


def list_payments(telegram_id: int | None = None, limit: int = 20) -> list[dict[str, Any]]:
    init_business_tables()
    with db.connect() as conn:
        if telegram_id is None:
            rows = conn.execute(
                """
                SELECT id, telegram_id, amount, days, admin_id, comment, created_at
                FROM payment_history
                ORDER BY id DESC
                LIMIT ?
                """,
                (int(limit),),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT id, telegram_id, amount, days, admin_id, comment, created_at
                FROM payment_history
                WHERE telegram_id = ?
                ORDER BY id DESC
                LIMIT ?
                """,
                (int(telegram_id), int(limit)),
            ).fetchall()
    return [dict(row) for row in rows]


def payment_line(row: dict[str, Any]) -> str:
    comment = (row.get("comment") or "").strip()
    comment_part = f" | {escape(comment)}" if comment else ""
    amount_text = f"{int(row.get('amount') or 0):,}".replace(",", " ")
    return (
        f"#{row.get('id')} | <code>{int(row.get('telegram_id') or 0)}</code> | "
        f"{amount_text} сум | {int(row.get('days') or 0)} дней | {_fmt_dt(row.get('created_at'))}{comment_part}"
    )


def _payment_amount_text(amount: int) -> str:
    return f"{int(amount):,}".replace(",", " ")


def payment_plan(months: int) -> dict[str, Any] | None:
    plan = PAYMENT_PLANS.get(int(months))
    return dict(plan) if plan else None


def create_payment_request(telegram_id: int, months: int) -> tuple[dict[str, Any], bool]:
    init_payment_request_tables()
    plan = payment_plan(months)
    if not plan:
        raise ValueError("Unknown payment plan")
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        pending = conn.execute(
            """
            SELECT * FROM payment_requests
            WHERE telegram_id = ? AND status = 'pending_review'
            ORDER BY id DESC LIMIT 1
            """,
            (int(telegram_id),),
        ).fetchone()
        if pending:
            return dict(pending), False
        conn.execute(
            """
            UPDATE payment_requests
            SET status = 'superseded', updated_at = ?
            WHERE telegram_id = ? AND status = 'awaiting_receipt'
            """,
            (now_text, int(telegram_id)),
        )
        cursor = conn.execute(
            """
            INSERT INTO payment_requests
            (telegram_id, plan_months, plan_days, amount, status, created_at, updated_at)
            VALUES (?, ?, ?, ?, 'awaiting_receipt', ?, ?)
            """,
            (
                int(telegram_id),
                int(plan["months"]),
                int(plan["days"]),
                int(plan["amount"]),
                now_text,
                now_text,
            ),
        )
        request_id = int(cursor.lastrowid)
        conn.commit()
        row = conn.execute("SELECT * FROM payment_requests WHERE id = ?", (request_id,)).fetchone()
    return dict(row), True


def get_payment_request(request_id: int) -> dict[str, Any] | None:
    init_payment_request_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT p.*, u.username, u.first_name
            FROM payment_requests p
            LEFT JOIN users u ON u.telegram_id = p.telegram_id
            WHERE p.id = ?
            """,
            (int(request_id),),
        ).fetchone()
    return dict(row) if row else None


def latest_awaiting_payment_request(telegram_id: int) -> dict[str, Any] | None:
    init_payment_request_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT * FROM payment_requests
            WHERE telegram_id = ? AND status = 'awaiting_receipt'
            ORDER BY id DESC LIMIT 1
            """,
            (int(telegram_id),),
        ).fetchone()
    return dict(row) if row else None


def latest_payment_request_by_status(telegram_id: int, status: str) -> dict[str, Any] | None:
    init_payment_request_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT * FROM payment_requests
            WHERE telegram_id = ? AND status = ?
            ORDER BY id DESC LIMIT 1
            """,
            (int(telegram_id), str(status)),
        ).fetchone()
    return dict(row) if row else None


def list_payment_requests(status: str = "pending_review", limit: int = 50) -> list[dict[str, Any]]:
    init_payment_request_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT p.*, u.username, u.first_name
            FROM payment_requests p
            LEFT JOIN users u ON u.telegram_id = p.telegram_id
            WHERE p.status = ?
            ORDER BY p.id DESC
            LIMIT ?
            """,
            (str(status), max(1, int(limit))),
        ).fetchall()
    return [dict(row) for row in rows]


def attach_payment_receipt(
    request_id: int,
    telegram_id: int,
    *,
    file_id: str,
    file_unique_id: str,
    receipt_type: str,
) -> tuple[dict[str, Any] | None, str | None]:
    init_payment_request_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        duplicate = conn.execute(
            """
            SELECT id FROM payment_requests
            WHERE receipt_file_unique_id = ?
              AND id <> ?
              AND status IN ('pending_review', 'approved')
            LIMIT 1
            """,
            (str(file_unique_id), int(request_id)),
        ).fetchone()
        if duplicate:
            return None, "duplicate"
        cursor = conn.execute(
            """
            UPDATE payment_requests
            SET receipt_file_id = ?, receipt_file_unique_id = ?, receipt_type = ?,
                status = 'pending_review', updated_at = ?
            WHERE id = ? AND telegram_id = ? AND status = 'awaiting_receipt'
            """,
            (
                str(file_id),
                str(file_unique_id),
                str(receipt_type),
                now_text,
                int(request_id),
                int(telegram_id),
            ),
        )
        conn.commit()
    if not cursor.rowcount:
        return None, "not_available"
    return get_payment_request(request_id), None


def cancel_payment_request(request_id: int, telegram_id: int) -> bool:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE payment_requests
            SET status = 'cancelled', updated_at = ?
            WHERE id = ? AND telegram_id = ? AND status = 'awaiting_receipt'
            """,
            (now_text, int(request_id), int(telegram_id)),
        )
        conn.commit()
    return bool(cursor.rowcount)


def approve_payment_request(request_id: int, admin_id: int) -> dict[str, Any] | None:
    request = get_payment_request(request_id)
    if not request or request.get("status") != "pending_review":
        return None
    telegram_id = int(request["telegram_id"])
    ensure_subscription(telegram_id)
    now = _utc_now()
    now_text = _dt_to_db(now) or ""

    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        current = conn.execute(
            "SELECT * FROM payment_requests WHERE id = ?",
            (int(request_id),),
        ).fetchone()
        if not current or current["status"] != "pending_review":
            conn.rollback()
            return None

        subscription = conn.execute(
            "SELECT * FROM subscriptions WHERE telegram_id = ?",
            (telegram_id,),
        ).fetchone()
        subscription_row = dict(subscription) if subscription else {}
        candidates = [
            now,
            _dt_from_db(subscription_row.get("subscription_until")),
            _dt_from_db(subscription_row.get("trial_until")),
        ]
        base = max(value for value in candidates if value is not None)
        new_until = base + timedelta(days=int(current["plan_days"]))
        new_until_text = _dt_to_db(new_until) or ""

        conn.execute(
            """
            UPDATE subscriptions
            SET subscription_until = ?, blocked = 0, updated_at = ?
            WHERE telegram_id = ?
            """,
            (new_until_text, now_text, telegram_id),
        )
        payment_cursor = conn.execute(
            """
            INSERT INTO payment_history (telegram_id, amount, days, admin_id, comment, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                telegram_id,
                int(current["amount"]),
                int(current["plan_days"]),
                int(admin_id),
                f"чек #{int(request_id)}, {int(current['plan_months'])} мес.",
                now_text,
            ),
        )
        payment_id = int(payment_cursor.lastrowid)
        conn.execute(
            """
            UPDATE payment_requests
            SET status = 'approved', reviewed_by = ?, reviewed_at = ?,
                payment_history_id = ?, updated_at = ?
            WHERE id = ? AND status = 'pending_review'
            """,
            (int(admin_id), now_text, payment_id, now_text, int(request_id)),
        )
        conn.execute(
            """
            UPDATE subscription_reminder_queue
            SET status = 'superseded', updated_at = ?
            WHERE telegram_id = ? AND status = 'pending'
            """,
            (now_text, telegram_id),
        )
        conn.commit()

    result = dict(current)
    result["new_until"] = new_until_text
    result["payment_history_id"] = payment_id
    return result


def reject_payment_request(request_id: int, admin_id: int, reason: str) -> dict[str, Any] | None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE payment_requests
            SET status = 'rejected', reviewed_by = ?, reviewed_at = ?,
                rejection_reason = ?, updated_at = ?
            WHERE id = ? AND status = 'pending_review'
            """,
            (int(admin_id), now_text, str(reason)[:500], now_text, int(request_id)),
        )
        conn.commit()
    return get_payment_request(request_id) if cursor.rowcount else None


def payment_request_user_label(row: dict[str, Any]) -> str:
    username = str(row.get("username") or "").strip()
    first_name = str(row.get("first_name") or "").strip()
    return f"@{username}" if username else (first_name or "без имени")


def payment_request_caption(row: dict[str, Any]) -> str:
    telegram_id = int(row.get("telegram_id") or 0)
    return (
        "🧾 <b>Новый чек на проверку</b>\n\n"
        f"Заявка: <b>#{int(row.get('id') or 0)}</b>\n"
        f"Клиент: <a href=\"tg://user?id={telegram_id}\">{escape(payment_request_user_label(row))}</a>\n"
        f"Telegram ID: <code>{telegram_id}</code>\n"
        f"Тариф: <b>{int(row.get('plan_months') or 0)} мес.</b>\n"
        f"Сумма: <b>{_payment_amount_text(int(row.get('amount') or 0))} сум</b>\n"
        f"Отправлен: <b>{_fmt_dt(row.get('updated_at'))}</b>\n\n"
        "Проверьте сумму и получателя на чеке. Доступ изменится только после подтверждения."
    )


# --- Юнит-экономика / себестоимость SKU ---
@schema_once
def init_unit_economy_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS unit_costs (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                sku_key TEXT NOT NULL,
                title TEXT,
                cost REAL NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, sku_key)
            )
            """
        )
        # The legacy ``unit_costs`` table is intentionally preserved so an
        # upgrade never destroys seller data.  New profit calculations read
        # exclusively from this Uzum-sourced cache.
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS uzum_sku_financials (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                sku_key TEXT NOT NULL,
                aliases_json TEXT NOT NULL DEFAULT '[]',
                sku_id TEXT,
                barcode TEXT,
                seller_item_code TEXT,
                sku_title TEXT,
                product_title TEXT,
                purchase_price REAL,
                ikpu TEXT,
                paid_storage_price_item REAL,
                paid_storage_amount REAL,
                paid_storage INTEGER NOT NULL DEFAULT 0,
                fetched_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, sku_key)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_uzum_sku_financials_cost
            ON uzum_sku_financials (telegram_id, shop_id, purchase_price)
            """
        )
        conn.commit()


def _unit_sku_key(value: Any) -> str:
    return str(value or "").strip().lower()


def save_unit_cost(telegram_id: int, shop_id: int, sku: str, cost: float, title: str = "") -> None:
    init_unit_economy_tables()
    sku_key = _unit_sku_key(sku)
    if not sku_key:
        return
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO unit_costs (telegram_id, shop_id, sku_key, title, cost, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id, sku_key) DO UPDATE SET
                title = excluded.title,
                cost = excluded.cost,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), int(shop_id), sku_key, str(title or "").strip(), float(cost), _dt_to_db(_utc_now()) or ""),
        )
        conn.commit()


def delete_unit_cost(telegram_id: int, shop_id: int, sku: str) -> bool:
    init_unit_economy_tables()
    sku_key = _unit_sku_key(sku)
    with db.connect() as conn:
        cur = conn.execute(
            "DELETE FROM unit_costs WHERE telegram_id = ? AND shop_id = ? AND sku_key = ?",
            (int(telegram_id), int(shop_id), sku_key),
        )
        conn.commit()
        return bool(cur.rowcount)


def get_unit_cost_map(telegram_id: int, shop_id: int) -> dict[str, dict[str, Any]]:
    """Return only costs fetched from Uzum; legacy manual rows are ignored."""
    init_unit_economy_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT sku_key, aliases_json, sku_id, barcode, seller_item_code,
                   sku_title, product_title, purchase_price, ikpu,
                   paid_storage_price_item, paid_storage_amount, paid_storage,
                   fetched_at
            FROM uzum_sku_financials
            WHERE telegram_id = ? AND shop_id = ? AND purchase_price > 0
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    result: dict[str, dict[str, Any]] = {}
    for raw_row in rows:
        row = dict(raw_row)
        entry = {
            **row,
            "cost": float(row.get("purchase_price") or 0),
            "title": str(row.get("product_title") or ""),
            "source": "uzum",
            "updated_at": row.get("fetched_at"),
        }
        aliases: list[str] = []
        try:
            decoded = json.loads(str(row.get("aliases_json") or "[]"))
            if isinstance(decoded, list):
                aliases.extend(str(value) for value in decoded)
        except (TypeError, ValueError, json.JSONDecodeError):
            pass
        aliases.extend(
            str(row.get(field) or "")
            for field in ("sku_key", "sku_id", "barcode", "seller_item_code", "sku_title")
        )
        for alias in aliases:
            key = _unit_sku_key(alias)
            if key and key not in {"-", "—"}:
                result[key] = entry
    return result


def list_uzum_sku_financials(
    telegram_id: int,
    shop_id: int,
) -> list[dict[str, Any]]:
    init_unit_economy_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT * FROM uzum_sku_financials
            WHERE telegram_id = ? AND shop_id = ?
            ORDER BY product_title COLLATE NOCASE, sku_title COLLATE NOCASE
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    return [dict(row) for row in rows]


def list_unit_costs(telegram_id: int, shop_id: int, limit: int = 50) -> list[dict[str, Any]]:
    init_unit_economy_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT sku_key, title, cost, updated_at
            FROM unit_costs
            WHERE telegram_id = ? AND shop_id = ?
            ORDER BY updated_at DESC
            LIMIT ?
            """,
            (int(telegram_id), int(shop_id), int(limit)),
        ).fetchall()
    return [dict(r) for r in rows]


def _parse_cost_command_args(text: str) -> tuple[str, float] | None:
    import re
    raw = parse_args(text or "").strip()
    # Формат: /cost SKU 60000 или /cost SKU 60 000
    m = re.match(r"^(.+?)\s+([0-9][0-9\s.,]*)$", raw)
    if not m:
        return None
    sku = m.group(1).strip()
    money_raw = m.group(2)
    digits = re.sub(r"[^0-9]", "", money_raw)
    if not sku or not digits:
        return None
    return sku, float(digits)

def list_subscription_users(limit: int = 30) -> list[dict[str, Any]]:
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT u.telegram_id, u.username, u.first_name, u.default_shop_id,
                   s.trial_until, s.subscription_until, s.blocked
            FROM users u
            LEFT JOIN subscriptions s ON s.telegram_id = u.telegram_id
            ORDER BY u.updated_at DESC
            LIMIT ?
            """,
            (int(limit),),
        ).fetchall()
    return [dict(r) for r in rows]


def subscription_compact_line(row: dict[str, Any]) -> str:
    telegram_id = int(row.get("telegram_id"))
    username = row.get("username") or ""
    name = row.get("first_name") or ""
    label = f"@{username}" if username else (name or "без имени")
    if row.get("blocked"):
        status_label = "⛔ block"
    else:
        untils = [_dt_from_db(row.get("subscription_until")), _dt_from_db(row.get("trial_until"))]
        untils = [d for d in untils if d]
        until = max(untils) if untils else None
        status_label = "✅" if until and until > _utc_now() else "❌"
    until_value = row.get("subscription_until") or row.get("trial_until")
    return f"{status_label} <code>{telegram_id}</code> — {escape(str(label))} | до: {_fmt_dt(until_value)}"


def _subscription_until_for_row(row: dict[str, Any]) -> datetime | None:
    return subscription_active_until(row)


def get_admin_stats() -> dict[str, int]:
    now = _utc_now()
    init_connection_mode_tables()
    with db.connect() as conn:
        total_users = conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        connected = conn.execute("SELECT COUNT(*) FROM users WHERE uzum_token_encrypted IS NOT NULL").fetchone()[0]
        manager_connected = conn.execute(
            """
            SELECT COUNT(DISTINCT telegram_id)
            FROM shop_connection_modes
            WHERE mode = 'manager'
            """
        ).fetchone()[0]
        rows = conn.execute("SELECT telegram_id, trial_until, subscription_until, blocked FROM subscriptions").fetchall()
        payments_today = conn.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM payment_history WHERE created_at >= ?",
            (_dt_to_db(now.replace(hour=0, minute=0, second=0, microsecond=0)),),
        ).fetchone()[0]
        payments_30 = conn.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM payment_history WHERE created_at >= ?",
            (_dt_to_db(now - timedelta(days=30)),),
        ).fetchone()[0]
        pending_receipts = conn.execute(
            "SELECT COUNT(*) FROM payment_requests WHERE status = 'pending_review'"
        ).fetchone()[0]
    active = paid = trial = pending = expired = blocked = 0
    for r in rows:
        row = dict(r)
        if int(row.get("blocked") or 0) == 1:
            blocked += 1
            continue
        until = subscription_active_until(row)
        if until and until > now:
            active += 1
            paid_until = _dt_from_db(row.get("subscription_until"))
            if paid_until and paid_until == until:
                paid += 1
            else:
                trial += 1
        elif not row.get("trial_started_at") and not row.get("trial_until") and not row.get("subscription_until"):
            pending += 1
        else:
            expired += 1
    return {
        "total_users": int(total_users or 0),
        "connected": int(connected or 0),
        "api_only_connected": max(
            0,
            int(connected or 0) - int(manager_connected or 0),
        ),
        "manager_connected": int(manager_connected or 0),
        "active": active,
        "paid": paid,
        "trial": trial,
        "pending": pending,
        "expired": expired,
        "blocked": blocked,
        "payments_today": int(payments_today or 0),
        "payments_30": int(payments_30 or 0),
        "pending_receipts": int(pending_receipts or 0),
    }


def list_expiring_users(days: int = 3, limit: int = 50) -> list[dict[str, Any]]:
    now = _utc_now()
    until_limit = now + timedelta(days=max(1, int(days)))
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT u.telegram_id, u.username, u.first_name, u.default_shop_id,
                   s.trial_until, s.subscription_until, s.blocked
            FROM subscriptions s
            LEFT JOIN users u ON u.telegram_id = s.telegram_id
            WHERE s.blocked = 0
            ORDER BY COALESCE(s.subscription_until, s.trial_until) ASC
            LIMIT ?
            """,
            (int(limit),),
        ).fetchall()
    result: list[dict[str, Any]] = []
    for r in rows:
        row = dict(r)
        if is_admin(int(row.get("telegram_id") or 0)):
            continue
        until = subscription_active_until(row)
        if until and now < until <= until_limit:
            result.append(row)
    return result


def _subscription_kind_and_until(row: dict[str, Any]) -> tuple[str, datetime | None]:
    trial_until = _dt_from_db(row.get("trial_until"))
    paid_until = _dt_from_db(row.get("subscription_until"))
    dates = [value for value in (trial_until, paid_until) if value is not None]
    if not dates:
        return "trial", None
    active_until = max(dates)
    kind = "paid" if paid_until and paid_until == active_until else "trial"
    return kind, active_until


def refresh_subscription_reminder_queue(now: datetime | None = None) -> dict[str, int]:
    """Create reviewable drafts without sending or changing subscriptions."""
    init_subscription_automation_tables()
    now = now or _utc_now()
    now_text = _dt_to_db(now) or ""
    created = 0

    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT s.telegram_id, s.trial_until, s.subscription_until, s.blocked
            FROM subscriptions s
            ORDER BY s.telegram_id
            """
        ).fetchall()

    for raw_row in rows:
        row = dict(raw_row)
        telegram_id = int(row.get("telegram_id") or 0)
        kind, active_until = _subscription_kind_and_until(row)

        if not telegram_id or is_admin(telegram_id) or int(row.get("blocked") or 0) == 1 or not active_until:
            with db.connect() as conn:
                conn.execute(
                    """
                    UPDATE subscription_reminder_queue
                    SET status = 'superseded', updated_at = ?
                    WHERE telegram_id = ? AND status = 'pending'
                    """,
                    (now_text, telegram_id),
                )
                conn.commit()
            continue

        active_until_text = _dt_to_db(active_until) or ""
        milestone = select_milestone(
            active_until,
            now,
            SUBSCRIPTION_REMINDER_DAYS,
            SUBSCRIPTION_EXPIRED_QUEUE_DAYS,
        )

        with db.connect() as conn:
            # Оплата или ручное продление меняют дату. Старые черновики больше не актуальны.
            conn.execute(
                """
                UPDATE subscription_reminder_queue
                SET status = 'superseded', updated_at = ?
                WHERE telegram_id = ? AND status = 'pending' AND active_until <> ?
                """,
                (now_text, telegram_id, active_until_text),
            )

            if milestone is None:
                if active_until <= now:
                    conn.execute(
                        """
                        UPDATE subscription_reminder_queue
                        SET status = 'superseded', updated_at = ?
                        WHERE telegram_id = ? AND status = 'pending'
                        """,
                        (now_text, telegram_id),
                    )
                conn.commit()
                continue

            lang = get_user_language(telegram_id)
            plans_text = SUBSCRIPTION_PLANS_TEXT_UZ if lang == "uz" else SUBSCRIPTION_PLANS_TEXT
            draft_text = build_reminder_draft(
                lang=lang,
                active_until_text=_fmt_dt(active_until),
                subscription_kind=kind,
                milestone=milestone,
                plans_text=escape(plans_text),
            )
            cursor = conn.execute(
                """
                INSERT OR IGNORE INTO subscription_reminder_queue
                (telegram_id, active_until, subscription_kind, milestone, days_remaining,
                 status, draft_text, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, 'pending', ?, ?, ?)
                """,
                (
                    telegram_id,
                    active_until_text,
                    kind,
                    milestone.key,
                    milestone.days_remaining,
                    draft_text,
                    now_text,
                    now_text,
                ),
            )
            created += max(0, int(cursor.rowcount or 0))
            conn.execute(
                """
                UPDATE subscription_reminder_queue
                SET draft_text = ?, days_remaining = ?, updated_at = ?, last_error = NULL
                WHERE telegram_id = ? AND active_until = ? AND milestone = ? AND status = 'pending'
                """,
                (
                    draft_text,
                    milestone.days_remaining,
                    now_text,
                    telegram_id,
                    active_until_text,
                    milestone.key,
                ),
            )
            # На экране действий оставляем только самый свежий этап для одной даты.
            conn.execute(
                """
                UPDATE subscription_reminder_queue
                SET status = 'superseded', updated_at = ?
                WHERE telegram_id = ? AND active_until = ? AND status = 'pending' AND milestone <> ?
                """,
                (now_text, telegram_id, active_until_text, milestone.key),
            )
            conn.commit()

    pending_rows = list_pending_subscription_reminders(500)
    summary = {"created": created, "pending": len(pending_rows), "d7": 0, "d3": 0, "d1": 0, "expired": 0}
    for row in pending_rows:
        key = str(row.get("milestone") or "")
        summary[key] = int(summary.get(key, 0)) + 1
    return summary


def list_pending_subscription_reminders(limit: int = 100) -> list[dict[str, Any]]:
    init_subscription_automation_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT q.*, u.username, u.first_name, u.default_shop_id
            FROM subscription_reminder_queue q
            LEFT JOIN users u ON u.telegram_id = q.telegram_id
            WHERE q.status = 'pending'
            ORDER BY
                CASE q.milestone
                    WHEN 'expired' THEN 0
                    WHEN 'd1' THEN 1
                    WHEN 'd3' THEN 2
                    WHEN 'd7' THEN 3
                    ELSE 4
                END,
                q.active_until ASC,
                q.id ASC
            LIMIT ?
            """,
            (max(1, int(limit)),),
        ).fetchall()
    return [dict(row) for row in rows]


def get_subscription_reminder(queue_id: int, pending_only: bool = False) -> dict[str, Any] | None:
    init_subscription_automation_tables()
    where_pending = "AND q.status = 'pending'" if pending_only else ""
    with db.connect() as conn:
        row = conn.execute(
            f"""
            SELECT q.*, u.username, u.first_name, u.default_shop_id
            FROM subscription_reminder_queue q
            LEFT JOIN users u ON u.telegram_id = q.telegram_id
            WHERE q.id = ? {where_pending}
            """,
            (int(queue_id),),
        ).fetchone()
    return dict(row) if row else None


def claim_subscription_reminder(queue_id: int, admin_id: int) -> bool:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE subscription_reminder_queue
            SET status = 'sending', reviewed_by = ?, reviewed_at = ?, updated_at = ?, last_error = NULL
            WHERE id = ? AND status = 'pending'
            """,
            (int(admin_id), now_text, now_text, int(queue_id)),
        )
        conn.commit()
    return bool(cursor.rowcount)


def finish_subscription_reminder(queue_id: int, *, sent: bool, error: str = "") -> None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        if sent:
            conn.execute(
                """
                UPDATE subscription_reminder_queue
                SET status = 'sent', sent_at = ?, updated_at = ?, last_error = NULL
                WHERE id = ? AND status = 'sending'
                """,
                (now_text, now_text, int(queue_id)),
            )
        else:
            conn.execute(
                """
                UPDATE subscription_reminder_queue
                SET status = 'pending', updated_at = ?, last_error = ?
                WHERE id = ? AND status = 'sending'
                """,
                (now_text, str(error or "Ошибка отправки")[:1000], int(queue_id)),
            )
        conn.commit()


def dismiss_subscription_reminder(queue_id: int, admin_id: int) -> bool:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE subscription_reminder_queue
            SET status = 'dismissed', reviewed_by = ?, reviewed_at = ?, updated_at = ?
            WHERE id = ? AND status = 'pending'
            """,
            (int(admin_id), now_text, now_text, int(queue_id)),
        )
        conn.commit()
    return bool(cursor.rowcount)


def _subscription_automation_state_get(key: str) -> str | None:
    init_subscription_automation_tables()
    with db.connect() as conn:
        row = conn.execute(
            "SELECT state_value FROM subscription_automation_state WHERE state_key = ?",
            (str(key),),
        ).fetchone()
    return str(row["state_value"]) if row and row["state_value"] is not None else None


def _subscription_automation_state_set(key: str, value: str) -> None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO subscription_automation_state (state_key, state_value, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(state_key) DO UPDATE SET
                state_value = excluded.state_value,
                updated_at = excluded.updated_at
            """,
            (str(key), str(value), now_text),
        )
        conn.commit()


def _renewal_user_label(row: dict[str, Any]) -> str:
    username = str(row.get("username") or "").strip()
    first_name = str(row.get("first_name") or "").strip()
    return f"@{username}" if username else (first_name or "без имени")


def subscription_action_line(row: dict[str, Any]) -> str:
    milestone = str(row.get("milestone") or "")
    emoji = {"expired": "🚨", "d1": "🔴", "d3": "🟠", "d7": "🟡"}.get(milestone, "▫️")
    kind = "оплата" if row.get("subscription_kind") == "paid" else "trial"
    return (
        f"{emoji} <b>#{int(row.get('id') or 0)}</b> | <code>{int(row.get('telegram_id') or 0)}</code> — "
        f"{escape(_renewal_user_label(row))}\n"
        f"{kind}, до <b>{_fmt_dt(row.get('active_until'))}</b> · открыть: <code>/reminder {int(row.get('id') or 0)}</code>"
    )


def build_subscription_action_digest(rows: list[dict[str, Any]], created: int = 0) -> str:
    counts = {"expired": 0, "d1": 0, "d3": 0, "d7": 0}
    for row in rows:
        key = str(row.get("milestone") or "")
        if key in counts:
            counts[key] += 1
    total = len(rows)
    if not total:
        return (
            "🔐 <b>Контроль подписок</b>\n\n"
            "✅ Сейчас нет подписок, требующих внимания."
        )
    new_line = f"\n🆕 Новых сегодня: <b>{created}</b>" if created else ""
    return (
        "🔐 <b>Контроль подписок</b>\n\n"
        f"Всего требуют внимания: <b>{total}</b>\n"
        f"🚨 Просрочены: <b>{counts['expired']}</b>  ·  🔴 до 1 дня: <b>{counts['d1']}</b>\n"
        f"🟠 до 3 дней: <b>{counts['d3']}</b>  ·  🟡 до 7 дней: <b>{counts['d7']}</b>"
        f"{new_line}\n\n"
        "Выберите клиента кнопкой ниже. Ничего не отправится без вашего подтверждения."
    )


def list_blocked_users(limit: int = 50) -> list[dict[str, Any]]:
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT u.telegram_id, u.username, u.first_name, u.default_shop_id,
                   s.trial_until, s.subscription_until, s.blocked
            FROM subscriptions s
            LEFT JOIN users u ON u.telegram_id = s.telegram_id
            WHERE s.blocked = 1
            ORDER BY s.updated_at DESC
            LIMIT ?
            """,
            (int(limit),),
        ).fetchall()
    return [dict(r) for r in rows]


@schema_once
def init_staff_connect_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS staff_shop_connections (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                error TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id)
            )
            """
        )
        conn.commit()


def save_staff_shop_status(telegram_id: int, shop_id: int, status: str, error: str = "") -> None:
    init_staff_connect_tables()
    now = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO staff_shop_connections (telegram_id, shop_id, status, error, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id) DO UPDATE SET
                status = excluded.status,
                error = excluded.error,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), int(shop_id), str(status), str(error)[:1000], now, now),
        )
        conn.commit()


def list_staff_shop_connections(limit: int = 30) -> list[dict[str, Any]]:
    init_staff_connect_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT telegram_id, shop_id, status, error, created_at, updated_at
            FROM staff_shop_connections
            ORDER BY updated_at DESC
            LIMIT ?
            """,
            (int(limit),),
        ).fetchall()
    return [dict(r) for r in rows]


# --- Способ подключения каждого магазина ---
CONNECTION_MODE_API = "api"
CONNECTION_MODE_MANAGER = "manager"
CONNECTION_MODES = {CONNECTION_MODE_API, CONNECTION_MODE_MANAGER}


@schema_once
def init_connection_mode_tables() -> None:
    """Create durable connection-mode and manager-approval tables.

    Old installations did not record a mode. Existing shops are therefore
    backfilled as API connections: manager-only features must never be opened
    merely because the global service session can see a Shop ID.
    """
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS shop_connection_modes (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                mode TEXT NOT NULL DEFAULT 'api',
                verified_at TEXT,
                verified_by INTEGER,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_shop_connection_modes_mode
            ON shop_connection_modes (mode, shop_id, telegram_id)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS manager_connection_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                shop_title TEXT,
                status TEXT NOT NULL DEFAULT 'pending',
                requested_at TEXT NOT NULL,
                reviewed_at TEXT,
                reviewed_by INTEGER,
                last_error TEXT,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_manager_connection_requests_status
            ON manager_connection_requests (status, updated_at DESC, id DESC)
            """
        )
        # The production Database creates shops before main.py is imported.
        # The QA stub intentionally does not, so the migration is best-effort.
        try:
            now_text = _dt_to_db(_utc_now()) or ""
            conn.execute(
                """
                INSERT OR IGNORE INTO shop_connection_modes (
                    telegram_id, shop_id, mode, created_at, updated_at
                )
                SELECT telegram_id, shop_id, 'api', ?, ?
                FROM shops
                """,
                (now_text, now_text),
            )
        except sqlite3.OperationalError:
            pass
        conn.commit()


def ensure_api_connection_modes(
    telegram_id: int,
    shops: Iterable[Any],
) -> None:
    """Register newly connected API shops without downgrading manager access."""
    init_connection_mode_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    rows = [
        (
            int(telegram_id),
            int(shop_id),
            CONNECTION_MODE_API,
            now_text,
            now_text,
        )
        for shop_id in _demo_shop_ids(shops)
    ]
    if not rows:
        return
    with db.connect() as conn:
        conn.executemany(
            """
            INSERT OR IGNORE INTO shop_connection_modes (
                telegram_id, shop_id, mode, created_at, updated_at
            )
            VALUES (?, ?, ?, ?, ?)
            """,
            rows,
        )
        conn.commit()


def set_shop_connection_mode(
    telegram_id: int,
    shop_id: int,
    mode: str,
    *,
    verified_by: int | None = None,
) -> None:
    normalized = str(mode or "").strip().lower()
    if normalized not in CONNECTION_MODES:
        raise ValueError(f"Unsupported connection mode: {mode}")
    init_connection_mode_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    verified_at = now_text if normalized == CONNECTION_MODE_MANAGER else None
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO shop_connection_modes (
                telegram_id, shop_id, mode, verified_at, verified_by,
                created_at, updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT (telegram_id, shop_id) DO UPDATE SET
                mode = excluded.mode,
                verified_at = excluded.verified_at,
                verified_by = excluded.verified_by,
                updated_at = excluded.updated_at
            """,
            (
                int(telegram_id),
                int(shop_id),
                normalized,
                verified_at,
                int(verified_by) if verified_by is not None else None,
                now_text,
                now_text,
            ),
        )
        conn.commit()


def get_shop_connection_mode(telegram_id: int, shop_id: int | None) -> str | None:
    if shop_id is None:
        return None
    init_connection_mode_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT mode
            FROM shop_connection_modes
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
    if row:
        value = row["mode"] if isinstance(row, sqlite3.Row) else row[0]
        return (
            CONNECTION_MODE_MANAGER
            if str(value or "").lower() == CONNECTION_MODE_MANAGER
            else CONNECTION_MODE_API
        )
    # Compatibility: an old saved shop without a mode row is API-only.
    try:
        if any(
            int(item["shop_id"]) == int(shop_id)
            for item in (db.list_shops(int(telegram_id)) or [])
        ):
            return CONNECTION_MODE_API
    except Exception as suppressed_error:
        logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    return None


def default_connection_mode(telegram_id: int) -> str | None:
    try:
        shop_id = db.get_default_shop_id(int(telegram_id))
    except Exception:
        shop_id = None
    return get_shop_connection_mode(int(telegram_id), shop_id)


def manager_features_enabled_for_shop(telegram_id: int, shop_id: int | None) -> bool:
    return (
        get_shop_connection_mode(int(telegram_id), shop_id)
        == CONNECTION_MODE_MANAGER
    )


def manager_shop_ids_for_user(telegram_id: int) -> list[int]:
    init_connection_mode_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT shop_id
            FROM shop_connection_modes
            WHERE telegram_id = ? AND mode = 'manager'
            ORDER BY shop_id
            """,
            (int(telegram_id),),
        ).fetchall()
    return [int(row["shop_id"] if isinstance(row, sqlite3.Row) else row[0]) for row in rows]


def save_manager_connection_request(
    telegram_id: int,
    shop_id: int,
    shop_title: str = "",
) -> dict[str, Any]:
    init_connection_mode_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        existing = conn.execute(
            """
            SELECT *
            FROM manager_connection_requests
            WHERE telegram_id = ? AND shop_id = ? AND status = 'pending'
            ORDER BY id DESC
            LIMIT 1
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
        if existing:
            conn.execute(
                """
                UPDATE manager_connection_requests
                SET shop_title = ?, last_error = NULL, updated_at = ?
                WHERE id = ?
                """,
                (
                    str(shop_title or "")[:250] or None,
                    now_text,
                    int(existing["id"]),
                ),
            )
            request_id = int(existing["id"])
        else:
            cursor = conn.execute(
                """
                INSERT INTO manager_connection_requests (
                    telegram_id, shop_id, shop_title, status,
                    requested_at, updated_at
                )
                VALUES (?, ?, ?, 'pending', ?, ?)
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    str(shop_title or "")[:250] or None,
                    now_text,
                    now_text,
                ),
            )
            request_id = int(cursor.lastrowid)
        conn.commit()
        row = conn.execute(
            "SELECT * FROM manager_connection_requests WHERE id = ?",
            (request_id,),
        ).fetchone()
    return dict(row) if row else {}


def get_manager_connection_request(request_id: int) -> dict[str, Any] | None:
    init_connection_mode_tables()
    with db.connect() as conn:
        row = conn.execute(
            "SELECT * FROM manager_connection_requests WHERE id = ?",
            (int(request_id),),
        ).fetchone()
    return dict(row) if row else None


def list_manager_connection_requests(
    status: str = "pending",
    limit: int = 50,
) -> list[dict[str, Any]]:
    init_connection_mode_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT *
            FROM manager_connection_requests
            WHERE status = ?
            ORDER BY updated_at ASC, id ASC
            LIMIT ?
            """,
            (str(status), max(1, min(200, int(limit)))),
        ).fetchall()
    return [dict(row) for row in rows]


def update_manager_connection_request(
    request_id: int,
    status: str,
    *,
    reviewed_by: int | None = None,
    error: str = "",
) -> bool:
    normalized = str(status or "").strip().lower()
    if normalized not in {"approved", "rejected", "failed", "pending"}:
        raise ValueError(f"Unsupported manager request status: {status}")
    init_connection_mode_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE manager_connection_requests
            SET status = ?, reviewed_at = ?, reviewed_by = ?,
                last_error = ?, updated_at = ?
            WHERE id = ? AND status = 'pending'
            """,
            (
                normalized,
                now_text if normalized != "pending" else None,
                int(reviewed_by) if reviewed_by is not None else None,
                str(error or "")[:1000] or None,
                now_text,
                int(request_id),
            ),
        )
        conn.commit()
    return bool(cursor.rowcount)


def record_manager_connection_request_error(
    request_id: int,
    error: str,
) -> None:
    init_connection_mode_tables()
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE manager_connection_requests
            SET last_error = ?, updated_at = ?
            WHERE id = ? AND status = 'pending'
            """,
            (
                str(error or "")[:1000] or None,
                _dt_to_db(_utc_now()) or "",
                int(request_id),
            ),
        )
        conn.commit()


# --- Функции кабинета через отдельную менеджерскую сессию Uzum Seller ---
FBO_SLOT_ACTIVE_STATUSES = {
    "searching",
    "checking",
    "awaiting_confirmation",
    "booking",
    "verification_required",
    "paused",
}
FBO_SLOT_TERMINAL_STATUSES = {"booked", "cancelled", "expired", "failed"}
FBO_SLOT_UPDATE_FIELDS = {
    "status",
    "original_slot_json",
    "selected_slot_json",
    "attempts",
    "write_attempts",
    "consecutive_errors",
    "next_check_at",
    "found_notified_at",
    "booked_at",
    "cancelled_at",
    "last_error",
    "updated_at",
}


@schema_once
def init_fbo_booking_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS fbo_cabinet_session (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                access_token_encrypted TEXT NOT NULL,
                refresh_token_encrypted TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                last_refresh_at TEXT,
                last_error TEXT,
                auth_notice_at TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS fbo_slot_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                invoice_id INTEGER NOT NULL,
                invoice_number TEXT NOT NULL,
                stock_id INTEGER NOT NULL,
                pool_source TEXT NOT NULL,
                date_from TEXT NOT NULL,
                date_to TEXT NOT NULL,
                time_from TEXT NOT NULL,
                time_to TEXT NOT NULL,
                mode TEXT NOT NULL,
                status TEXT NOT NULL,
                original_slot_json TEXT,
                selected_slot_json TEXT,
                attempts INTEGER NOT NULL DEFAULT 0,
                write_attempts INTEGER NOT NULL DEFAULT 0,
                consecutive_errors INTEGER NOT NULL DEFAULT 0,
                next_check_at TEXT,
                found_notified_at TEXT,
                booked_at TEXT,
                cancelled_at TEXT,
                last_error TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        request_columns = {
            str(row["name"])
            for row in conn.execute(
                "PRAGMA table_info(fbo_slot_requests)"
            ).fetchall()
        }
        if "original_slot_json" not in request_columns:
            conn.execute(
                "ALTER TABLE fbo_slot_requests "
                "ADD COLUMN original_slot_json TEXT"
            )
        if "write_attempts" not in request_columns:
            conn.execute(
                "ALTER TABLE fbo_slot_requests "
                "ADD COLUMN write_attempts INTEGER NOT NULL DEFAULT 0"
            )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_fbo_slot_requests_due
            ON fbo_slot_requests (status, next_check_at, id)
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_fbo_slot_requests_user
            ON fbo_slot_requests (telegram_id, updated_at DESC)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS fbo_slot_audit (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                request_id INTEGER,
                telegram_id INTEGER,
                action TEXT NOT NULL,
                outcome TEXT NOT NULL,
                details_json TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_fbo_slot_audit_request
            ON fbo_slot_audit (request_id, created_at)
            """
        )
        # A process can stop after the mutation begins but before its response
        # is stored. Never repeat that write after restart; require a read-only
        # verification of the invoice first.
        conn.execute(
            """
            UPDATE fbo_slot_requests
            SET status = 'verification_required',
                next_check_at = NULL,
                last_error = COALESCE(last_error, 'restart_during_write'),
                updated_at = ?
            WHERE status = 'booking'
            """,
            (_dt_to_db(_utc_now()) or "",),
        )
        conn.commit()


def _save_fbo_cabinet_tokens(access_token: str, refresh_token: str) -> None:
    access_token = str(access_token or "").strip()
    refresh_token = str(refresh_token or "").strip()
    if not access_token or not refresh_token:
        raise ValueError("Both manager session tokens are required")
    now_text = _dt_to_db(_utc_now()) or ""
    init_fbo_booking_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO fbo_cabinet_session (
                id, access_token_encrypted, refresh_token_encrypted,
                updated_at, last_refresh_at, last_error
            )
            VALUES (1, ?, ?, ?, ?, NULL)
            ON CONFLICT(id) DO UPDATE SET
                access_token_encrypted = excluded.access_token_encrypted,
                refresh_token_encrypted = excluded.refresh_token_encrypted,
                updated_at = excluded.updated_at,
                last_refresh_at = excluded.last_refresh_at,
                last_error = NULL
            """,
            (
                manager_cipher.encrypt(access_token),
                manager_cipher.encrypt(refresh_token),
                now_text,
                now_text,
            ),
        )
        conn.commit()


def _import_fbo_cabinet_session_from_env(*, force: bool = False) -> bool:
    if not FBO_CABINET_ACCESS_TOKEN or not FBO_CABINET_REFRESH_TOKEN:
        return False
    init_fbo_booking_tables()
    with db.connect() as conn:
        exists = conn.execute(
            "SELECT 1 FROM fbo_cabinet_session WHERE id = 1"
        ).fetchone()
    if exists and not force:
        return False
    _save_fbo_cabinet_tokens(
        FBO_CABINET_ACCESS_TOKEN,
        FBO_CABINET_REFRESH_TOKEN,
    )
    return True


def _load_fbo_cabinet_tokens() -> tuple[str, str] | None:
    init_fbo_booking_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT access_token_encrypted, refresh_token_encrypted
            FROM fbo_cabinet_session
            WHERE id = 1
            """
        ).fetchone()
    if not row:
        return None
    try:
        access_token = manager_cipher.decrypt(row["access_token_encrypted"])
        refresh_token = manager_cipher.decrypt(row["refresh_token_encrypted"])
    except Exception:
        logging.exception("FBO cabinet session could not be decrypted")
        return None
    if not access_token or not refresh_token:
        return None
    return str(access_token), str(refresh_token)


def _set_fbo_cabinet_error(error: str, *, clear_notice: bool = False) -> None:
    init_fbo_booking_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE fbo_cabinet_session
            SET last_error = ?, updated_at = ?,
                auth_notice_at = CASE WHEN ? THEN NULL ELSE auth_notice_at END
            WHERE id = 1
            """,
            (str(error or "")[:500], now_text, 1 if clear_notice else 0),
        )
        conn.commit()


def fbo_cabinet_session_info() -> dict[str, Any]:
    init_fbo_booking_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT updated_at, last_refresh_at, last_error, auth_notice_at
            FROM fbo_cabinet_session
            WHERE id = 1
            """
        ).fetchone()
    result = dict(row) if row else {}
    result["configured"] = bool(row)
    return result


def _sanitize_fbo_audit_details(details: dict[str, Any] | None) -> str:
    allowed = {
        "shop_id",
        "invoice_id",
        "mode",
        "status",
        "time_from",
        "time_to",
        "previous_time_from",
        "reason",
        "attempt",
    }
    safe = {
        str(key): value
        for key, value in (details or {}).items()
        if str(key) in allowed
    }
    return json.dumps(safe, ensure_ascii=False, separators=(",", ":"))[:2000]


def audit_fbo_slot_action(
    request_id: int | None,
    telegram_id: int | None,
    action: str,
    outcome: str,
    details: dict[str, Any] | None = None,
) -> None:
    init_fbo_booking_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO fbo_slot_audit (
                request_id, telegram_id, action, outcome, details_json, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                int(request_id) if request_id is not None else None,
                int(telegram_id) if telegram_id is not None else None,
                str(action)[:80],
                str(outcome)[:80],
                _sanitize_fbo_audit_details(details),
                _dt_to_db(_utc_now()) or "",
            ),
        )
        conn.commit()


def get_fbo_slot_request(
    request_id: int,
    *,
    telegram_id: int | None = None,
) -> dict[str, Any] | None:
    init_fbo_booking_tables()
    query = "SELECT * FROM fbo_slot_requests WHERE id = ?"
    params: tuple[Any, ...] = (int(request_id),)
    if telegram_id is not None:
        query += " AND telegram_id = ?"
        params += (int(telegram_id),)
    with db.connect() as conn:
        row = conn.execute(query, params).fetchone()
    return dict(row) if row else None


def list_fbo_slot_requests(
    telegram_id: int | None = None,
    *,
    active_only: bool = False,
    limit: int = 20,
) -> list[dict[str, Any]]:
    init_fbo_booking_tables()
    clauses: list[str] = []
    params: list[Any] = []
    if telegram_id is not None:
        clauses.append("telegram_id = ?")
        params.append(int(telegram_id))
    if active_only:
        placeholders = ",".join("?" for _ in FBO_SLOT_ACTIVE_STATUSES)
        clauses.append(f"status IN ({placeholders})")
        params.extend(sorted(FBO_SLOT_ACTIVE_STATUSES))
    where = " WHERE " + " AND ".join(clauses) if clauses else ""
    params.append(max(1, min(200, int(limit))))
    with db.connect() as conn:
        rows = conn.execute(
            f"""
            SELECT *
            FROM fbo_slot_requests
            {where}
            ORDER BY updated_at DESC, id DESC
            LIMIT ?
            """,
            tuple(params),
        ).fetchall()
    return [dict(row) for row in rows]


def create_fbo_slot_request(
    *,
    telegram_id: int,
    shop_id: int,
    invoice_id: int,
    invoice_number: str,
    stock_id: int,
    pool_source: str,
    date_from: str,
    date_to: str,
    time_from: str,
    time_to: str,
    mode: str,
    original_slot: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], bool]:
    init_fbo_booking_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    original_slot_json: str | None = None
    if original_slot is not None:
        if (
            not isinstance(original_slot, dict)
            or original_slot.get("timeFrom") in (None, "")
        ):
            raise ValueError("A valid original FBO slot is required")
        original_slot_json = json.dumps(
            {
                "timeFrom": original_slot.get("timeFrom"),
                "timeTo": original_slot.get("timeTo"),
            },
            ensure_ascii=False,
            separators=(",", ":"),
        )
    if str(mode) == "earlier" and original_slot_json is None:
        raise ValueError("Earlier-slot interception requires an original slot")
    active_placeholders = ",".join("?" for _ in FBO_SLOT_ACTIVE_STATUSES)
    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        existing = conn.execute(
            f"""
            SELECT *
            FROM fbo_slot_requests
            WHERE telegram_id = ? AND shop_id = ? AND invoice_id = ?
              AND status IN ({active_placeholders})
            ORDER BY id DESC
            LIMIT 1
            """,
            (
                int(telegram_id),
                int(shop_id),
                int(invoice_id),
                *sorted(FBO_SLOT_ACTIVE_STATUSES),
            ),
        ).fetchone()
        if existing:
            conn.commit()
            return dict(existing), False
        cursor = conn.execute(
            """
            INSERT INTO fbo_slot_requests (
                telegram_id, shop_id, invoice_id, invoice_number,
                stock_id, pool_source, date_from, date_to,
                time_from, time_to, mode, status,
                original_slot_json, attempts, write_attempts,
                consecutive_errors, next_check_at,
                created_at, updated_at
            )
            VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'searching',
                ?, 0, 0, 0, ?, ?, ?
            )
            """,
            (
                int(telegram_id),
                int(shop_id),
                int(invoice_id),
                str(invoice_number)[:160],
                int(stock_id),
                str(pool_source)[:120],
                str(date_from),
                str(date_to),
                str(time_from),
                str(time_to),
                str(mode),
                original_slot_json,
                now_text,
                now_text,
                now_text,
            ),
        )
        request_id = int(cursor.lastrowid)
        row = conn.execute(
            "SELECT * FROM fbo_slot_requests WHERE id = ?",
            (request_id,),
        ).fetchone()
        conn.commit()
    result = dict(row)
    audit_fbo_slot_action(
        request_id,
        telegram_id,
        "search_created",
        "ok",
        {
            "shop_id": shop_id,
            "invoice_id": invoice_id,
            "mode": mode,
        },
    )
    return result, True


def update_fbo_slot_request(
    request_id: int,
    *,
    expected_statuses: set[str] | None = None,
    **fields: Any,
) -> bool:
    invalid = set(fields) - FBO_SLOT_UPDATE_FIELDS
    if invalid:
        raise ValueError(f"Unsupported FBO request fields: {sorted(invalid)}")
    if not fields:
        return False
    fields["updated_at"] = _dt_to_db(_utc_now()) or ""
    assignments = ", ".join(f"{key} = ?" for key in fields)
    params: list[Any] = list(fields.values())
    where = "id = ?"
    params.append(int(request_id))
    if expected_statuses:
        placeholders = ",".join("?" for _ in expected_statuses)
        where += f" AND status IN ({placeholders})"
        params.extend(sorted(expected_statuses))
    with db.connect() as conn:
        changed = conn.execute(
            f"UPDATE fbo_slot_requests SET {assignments} WHERE {where}",
            tuple(params),
        ).rowcount
        conn.commit()
    return bool(changed)


def claim_fbo_slot_write(request_id: int) -> bool:
    """Allow one in-flight mutation until Uzum gives a definitive conflict."""

    with db.connect() as conn:
        changed = conn.execute(
            """
            UPDATE fbo_slot_requests
            SET write_attempts = write_attempts + 1, updated_at = ?
            WHERE id = ? AND status = 'booking' AND write_attempts = 0
            """,
            (
                _dt_to_db(_utc_now()) or "",
                int(request_id),
            ),
        ).rowcount
        conn.commit()
    return bool(changed)


def claim_due_fbo_slot_requests(limit: int) -> list[dict[str, Any]]:
    init_fbo_booking_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    claimed: list[dict[str, Any]] = []
    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        rows = conn.execute(
            """
            SELECT id
            FROM fbo_slot_requests
            WHERE status = 'searching'
              AND (next_check_at IS NULL OR next_check_at <= ?)
            ORDER BY
                CASE WHEN mode = 'earlier' THEN 0 ELSE 1 END,
                COALESCE(next_check_at, created_at),
                id
            LIMIT ?
            """,
            (now_text, max(1, min(100, int(limit)))),
        ).fetchall()
        for row in rows:
            request_id = int(row["id"])
            changed = conn.execute(
                """
                UPDATE fbo_slot_requests
                SET status = 'checking', updated_at = ?
                WHERE id = ? AND status = 'searching'
                """,
                (now_text, request_id),
            ).rowcount
            if changed:
                current = conn.execute(
                    "SELECT * FROM fbo_slot_requests WHERE id = ?",
                    (request_id,),
                ).fetchone()
                if current:
                    claimed.append(dict(current))
        conn.commit()
    return claimed


def cancel_fbo_slot_request(request_id: int, telegram_id: int) -> bool:
    changed = update_fbo_slot_request(
        request_id,
        expected_statuses=FBO_SLOT_ACTIVE_STATUSES - {"booking"},
        status="cancelled",
        cancelled_at=_dt_to_db(_utc_now()) or "",
        next_check_at=None,
    )
    if changed:
        audit_fbo_slot_action(
            request_id,
            telegram_id,
            "search_cancelled",
            "ok",
        )
    return changed


# --- Персональные настройки и доказуемая бизнес-ценность ---
PRODUCT_SETTING_FIELDS = {
    "notify_orders",
    "notify_sales",
    "sales_notification_mode",
    "notify_low_stock",
    "notify_out_of_stock",
    "notify_cancellations",
    "notify_reviews",
    "notify_stock_change",
    "notify_losses",
    "notify_defects",
    "notify_fbo_acceptance",
    "notify_supply_reminders",
    "notify_return_pickup",
    "daily_enabled",
    "daily_hour",
    "weekly_enabled",
    "weekly_weekday",
    "weekly_hour",
    "monthly_enabled",
    "monthly_day",
    "monthly_hour",
    "low_stock_threshold",
    "lead_time_days",
    "safety_days",
    "target_cover_days",
}

FINANCE_SETTING_FIELDS = {
    "tax_percent",
    "advertising_monthly",
    "other_monthly",
}


@schema_once
def init_product_value_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS product_settings (
                telegram_id INTEGER PRIMARY KEY,
                notify_orders INTEGER NOT NULL DEFAULT 0,
                notify_sales INTEGER NOT NULL DEFAULT 1,
                sales_notification_mode TEXT NOT NULL DEFAULT 'hourly',
                sales_mode_explicit INTEGER NOT NULL DEFAULT 0,
                notify_low_stock INTEGER NOT NULL DEFAULT 1,
                notify_out_of_stock INTEGER NOT NULL DEFAULT 1,
                notify_cancellations INTEGER NOT NULL DEFAULT 1,
                notify_reviews INTEGER NOT NULL DEFAULT 0,
                notify_stock_change INTEGER NOT NULL DEFAULT 0,
                notify_losses INTEGER NOT NULL DEFAULT 1,
                notify_defects INTEGER NOT NULL DEFAULT 1,
                notify_fbo_acceptance INTEGER NOT NULL DEFAULT 1,
                notify_supply_reminders INTEGER NOT NULL DEFAULT 1,
                notify_return_pickup INTEGER NOT NULL DEFAULT 1,
                daily_enabled INTEGER NOT NULL DEFAULT 0,
                daily_hour INTEGER NOT NULL DEFAULT 9,
                weekly_enabled INTEGER NOT NULL DEFAULT 0,
                weekly_weekday INTEGER NOT NULL DEFAULT 0,
                weekly_hour INTEGER NOT NULL DEFAULT 9,
                monthly_enabled INTEGER NOT NULL DEFAULT 0,
                monthly_day INTEGER NOT NULL DEFAULT 1,
                monthly_hour INTEGER NOT NULL DEFAULT 9,
                low_stock_threshold INTEGER NOT NULL DEFAULT 5,
                lead_time_days INTEGER NOT NULL DEFAULT 3,
                safety_days INTEGER NOT NULL DEFAULT 5,
                target_cover_days INTEGER NOT NULL DEFAULT 30,
                updated_at TEXT NOT NULL
            )
            """
        )
        existing_product_columns = {
            str(row[1]) for row in conn.execute("PRAGMA table_info(product_settings)").fetchall()
        }
        for column in (
            "notify_losses",
            "notify_defects",
            "notify_fbo_acceptance",
            "notify_supply_reminders",
            "notify_return_pickup",
        ):
            if column not in existing_product_columns:
                conn.execute(
                    f"ALTER TABLE product_settings ADD COLUMN {column} INTEGER NOT NULL DEFAULT 1"
                )
        if "sales_notification_mode" not in existing_product_columns:
            conn.execute(
                "ALTER TABLE product_settings "
                "ADD COLUMN sales_notification_mode TEXT NOT NULL DEFAULT 'hourly'"
            )
        if "sales_mode_explicit" not in existing_product_columns:
            conn.execute(
                "ALTER TABLE product_settings "
                "ADD COLUMN sales_mode_explicit INTEGER NOT NULL DEFAULT 0"
            )
        migrated_hourly = conn.execute(
            """
            UPDATE product_settings
            SET sales_notification_mode = 'hourly', updated_at = ?
            WHERE notify_sales = 1
              AND sales_mode_explicit = 0
              AND LOWER(COALESCE(sales_notification_mode, '')) IN ('', 'instant')
            """,
            (_dt_to_db(_utc_now()) or "",),
        ).rowcount
        if migrated_hourly:
            logging.info(
                "Sales notification default migrated to hourly users=%s",
                migrated_hourly,
            )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS business_finance_settings (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                tax_percent REAL NOT NULL DEFAULT 0,
                advertising_monthly REAL NOT NULL DEFAULT 0,
                storage_monthly REAL NOT NULL DEFAULT 0,
                other_monthly REAL NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS business_actions (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                action_key TEXT NOT NULL,
                category TEXT NOT NULL,
                title TEXT,
                amount REAL NOT NULL DEFAULT 0,
                state TEXT NOT NULL DEFAULT 'active',
                snoozed_until TEXT,
                first_seen TEXT NOT NULL,
                last_seen TEXT NOT NULL,
                resolved_at TEXT,
                PRIMARY KEY (telegram_id, shop_id, action_key)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS business_value_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                action_key TEXT,
                event_type TEXT NOT NULL,
                amount REAL NOT NULL DEFAULT 0,
                description TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS scheduled_report_delivery (
                telegram_id INTEGER NOT NULL,
                report_kind TEXT NOT NULL,
                period_key TEXT NOT NULL,
                sent_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, report_kind, period_key)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS operational_watcher_baseline (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                watcher_kind TEXT NOT NULL,
                initialized_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, watcher_kind)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS product_loss_snapshot (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                sku_key TEXT NOT NULL,
                product_title TEXT,
                sku_title TEXT,
                sku_id TEXT,
                barcode TEXT,
                missing_qty INTEGER NOT NULL DEFAULT 0,
                defected_qty INTEGER NOT NULL DEFAULT 0,
                price REAL NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, sku_key)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS loss_defect_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                event_key TEXT NOT NULL,
                sku_key TEXT NOT NULL,
                product_title TEXT,
                sku_id TEXT,
                barcode TEXT,
                missing_delta INTEGER NOT NULL DEFAULT 0,
                defected_delta INTEGER NOT NULL DEFAULT 0,
                missing_qty INTEGER NOT NULL DEFAULT 0,
                defected_qty INTEGER NOT NULL DEFAULT 0,
                estimated_value REAL NOT NULL DEFAULT 0,
                detected_at TEXT NOT NULL,
                UNIQUE (telegram_id, shop_id, event_key)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_loss_defect_events_period
            ON loss_defect_events (telegram_id, shop_id, detected_at)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS fbo_acceptance_watch (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                invoice_key TEXT NOT NULL,
                invoice_id TEXT,
                invoice_number TEXT,
                status TEXT,
                planned_qty REAL NOT NULL DEFAULT 0,
                accepted_qty REAL NOT NULL DEFAULT 0,
                terminal INTEGER NOT NULL DEFAULT 0,
                first_seen TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                notified_at TEXT,
                pending_notified_at TEXT,
                next_totals_check_at TEXT,
                PRIMARY KEY (telegram_id, shop_id, invoice_key)
            )
            """
        )
        existing_fbo_acceptance_columns = {
            str(row[1])
            for row in conn.execute(
                "PRAGMA table_info(fbo_acceptance_watch)"
            ).fetchall()
        }
        if "pending_notified_at" not in existing_fbo_acceptance_columns:
            conn.execute(
                "ALTER TABLE fbo_acceptance_watch "
                "ADD COLUMN pending_notified_at TEXT"
            )
        if "next_totals_check_at" not in existing_fbo_acceptance_columns:
            conn.execute(
                "ALTER TABLE fbo_acceptance_watch "
                "ADD COLUMN next_totals_check_at TEXT"
            )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_fbo_acceptance_pending
            ON fbo_acceptance_watch (telegram_id, shop_id, terminal, notified_at)
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_fbo_acceptance_totals_recheck
            ON fbo_acceptance_watch (
                telegram_id, shop_id, terminal, notified_at,
                next_totals_check_at
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sales_digest_queue (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                event_key TEXT NOT NULL,
                identity_key TEXT NOT NULL,
                order_id TEXT,
                product_title TEXT,
                sku_title TEXT,
                quantity REAL NOT NULL DEFAULT 0,
                revenue REAL NOT NULL DEFAULT 0,
                commission REAL NOT NULL DEFAULT 0,
                logistics REAL NOT NULL DEFAULT 0,
                payout REAL NOT NULL DEFAULT 0,
                sold_at TEXT,
                detected_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, event_key)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_sales_digest_queue_pending
            ON sales_digest_queue (telegram_id, shop_id, detected_at)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sales_digest_state (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                last_sent_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sales_digest_user_state (
                telegram_id INTEGER PRIMARY KEY,
                last_sent_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS telegram_delivery_state (
                telegram_id INTEGER PRIMARY KEY,
                blocked INTEGER NOT NULL DEFAULT 0,
                last_error TEXT,
                blocked_at TEXT,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def telegram_delivery_allowed(telegram_id: int) -> bool:
    """Return False after Telegram confirms that the user blocked the bot."""
    init_product_value_tables()
    with db.connect() as conn:
        row = conn.execute(
            "SELECT blocked FROM telegram_delivery_state WHERE telegram_id = ?",
            (int(telegram_id),),
        ).fetchone()
    return not bool(row and int(row["blocked"] or 0))


def mark_telegram_delivery_blocked(
    telegram_id: int,
    error: BaseException | str,
) -> bool:
    """Pause all background work for a user who blocked the bot.

    Pending digests are removed so an unblock does not trigger a stale sales
    flood.  Durable outbox rows are retained as ``dead`` for auditability.
    Returns True only for the first transition to the blocked state.
    """
    init_product_value_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    error_text = str(error)[:1000]
    with db.connect() as conn:
        current = conn.execute(
            "SELECT blocked FROM telegram_delivery_state WHERE telegram_id = ?",
            (int(telegram_id),),
        ).fetchone()
        changed = not bool(current and int(current["blocked"] or 0))
        conn.execute(
            """
            INSERT INTO telegram_delivery_state
                (telegram_id, blocked, last_error, blocked_at, updated_at)
            VALUES (?, 1, ?, ?, ?)
            ON CONFLICT(telegram_id) DO UPDATE SET
                blocked = 1,
                last_error = excluded.last_error,
                blocked_at = COALESCE(telegram_delivery_state.blocked_at, excluded.blocked_at),
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), error_text, now_text, now_text),
        )
        conn.execute(
            "DELETE FROM sales_digest_queue WHERE telegram_id = ?",
            (int(telegram_id),),
        )
        # ``notification_outbox`` is initialized later in the module.  During
        # normal polling it always exists; the schema check keeps isolated unit
        # tests and partial imports safe.
        outbox_exists = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'notification_outbox'"
        ).fetchone()
        if outbox_exists:
            conn.execute(
                """
                UPDATE notification_outbox
                SET status = 'dead', next_attempt_at = NULL,
                    last_error = ?, updated_at = ?
                WHERE telegram_id = ? AND status = 'pending'
                """,
                (error_text, now_text, int(telegram_id)),
            )
        conn.commit()
    if changed:
        logging.warning(
            "Telegram delivery paused user=%s reason=bot_blocked; background API work disabled until the user writes again",
            telegram_id,
        )
    return changed


def mark_telegram_delivery_active(telegram_id: int) -> bool:
    """Resume delivery after an incoming message proves the bot is unblocked."""
    init_product_value_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            UPDATE telegram_delivery_state
            SET blocked = 0, last_error = NULL, blocked_at = NULL, updated_at = ?
            WHERE telegram_id = ? AND blocked = 1
            """,
            (now_text, int(telegram_id)),
        )
        conn.commit()
    resumed = bool(cursor.rowcount)
    if resumed:
        logging.info("Telegram delivery resumed user=%s after incoming message", telegram_id)
    return resumed


def ensure_product_settings(telegram_id: int) -> dict[str, Any]:
    init_product_value_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO product_settings (
                telegram_id, notify_orders, notify_sales,
                sales_notification_mode, sales_mode_explicit, notify_low_stock,
                notify_out_of_stock, notify_cancellations, notify_reviews,
                notify_stock_change, daily_enabled, daily_hour,
                low_stock_threshold, updated_at
            ) VALUES (?, ?, ?, ?, 0, ?, ?, 1, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(telegram_id),
                1 if NEW_ORDER_NOTIFICATIONS else 0,
                1 if SALE_NOTIFICATIONS else 0,
                "hourly",
                1 if LOW_STOCK_NOTIFICATIONS else 0,
                1 if OUT_OF_STOCK_NOTIFICATIONS else 0,
                0,
                1 if STOCK_CHANGE_NOTIFICATIONS else 0,
                1 if DAILY_REPORTS else 0,
                max(0, min(23, int(DAILY_REPORT_HOUR_UZT))),
                max(0, int(LOW_STOCK_THRESHOLD)),
                now_text,
            ),
        )
        row = conn.execute(
            "SELECT * FROM product_settings WHERE telegram_id = ?",
            (int(telegram_id),),
        ).fetchone()
        conn.commit()
    return dict(row) if row else {}


def update_product_setting(telegram_id: int, field: str, value: Any) -> dict[str, Any]:
    if field not in PRODUCT_SETTING_FIELDS:
        raise ValueError(f"Unsupported product setting: {field}")
    ensure_product_settings(telegram_id)
    explicit_clause = (
        ", sales_mode_explicit = 1"
        if field == "sales_notification_mode"
        else ""
    )
    with db.connect() as conn:
        conn.execute(
            f"UPDATE product_settings SET {field} = ?{explicit_clause}, updated_at = ? WHERE telegram_id = ?",
            (value, _dt_to_db(_utc_now()) or "", int(telegram_id)),
        )
        conn.commit()
    return ensure_product_settings(telegram_id)


def product_setting_enabled(telegram_id: int, field: str) -> bool:
    return bool(int(ensure_product_settings(telegram_id).get(field) or 0))


SALES_NOTIFICATION_MODES = {"instant", "hourly", "off"}


def _sales_notification_mode_from_settings(settings: dict[str, Any]) -> str:
    if not bool(int(settings.get("notify_sales") or 0)):
        return "off"
    mode = str(settings.get("sales_notification_mode") or "hourly").strip().lower()
    return mode if mode in {"instant", "hourly"} else "hourly"


def get_sales_notification_mode(telegram_id: int) -> str:
    return _sales_notification_mode_from_settings(ensure_product_settings(telegram_id))


def set_sales_notification_mode(telegram_id: int, mode: str) -> dict[str, Any]:
    normalized = str(mode or "").strip().lower()
    if normalized not in SALES_NOTIFICATION_MODES:
        raise ValueError(f"Unsupported sales notification mode: {mode}")
    ensure_product_settings(telegram_id)
    enabled = 0 if normalized == "off" else 1
    stored_mode = "hourly" if normalized == "off" else normalized
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE product_settings
            SET notify_sales = ?, sales_notification_mode = ?,
                sales_mode_explicit = 1, updated_at = ?
            WHERE telegram_id = ?
            """,
            (
                enabled,
                stored_mode,
                _dt_to_db(_utc_now()) or "",
                int(telegram_id),
            ),
        )
        conn.commit()
    return ensure_product_settings(telegram_id)


def ensure_finance_settings(telegram_id: int, shop_id: int) -> dict[str, Any]:
    init_product_value_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO business_finance_settings
                (telegram_id, shop_id, updated_at)
            VALUES (?, ?, ?)
            """,
            (int(telegram_id), int(shop_id), _dt_to_db(_utc_now()) or ""),
        )
        row = conn.execute(
            """
            SELECT * FROM business_finance_settings
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
        conn.commit()
    return dict(row) if row else {}


def update_finance_setting(
    telegram_id: int,
    shop_id: int,
    field: str,
    value: float,
) -> dict[str, Any]:
    if field not in FINANCE_SETTING_FIELDS:
        raise ValueError(f"Unsupported finance setting: {field}")
    ensure_finance_settings(telegram_id, shop_id)
    with db.connect() as conn:
        conn.execute(
            f"""
            UPDATE business_finance_settings
            SET {field} = ?, updated_at = ?
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (float(value), _dt_to_db(_utc_now()) or "", int(telegram_id), int(shop_id)),
        )
        conn.commit()
    return ensure_finance_settings(telegram_id, shop_id)


def _business_action_key(action: dict[str, Any]) -> str:
    raw = "|".join(
        str(action.get(key) or "").strip().lower()
        for key in ("category_ru", "sku", "title", "source")
    )
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:16]


def sync_business_actions(
    telegram_id: int,
    shop_id: int,
    actions: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    init_product_value_tables()
    now = _utc_now()
    now_text = _dt_to_db(now) or ""
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE business_actions
            SET state = 'active', snoozed_until = NULL
            WHERE telegram_id = ? AND shop_id = ?
              AND snoozed_until IS NOT NULL AND snoozed_until <= ?
            """,
            (int(telegram_id), int(shop_id), now_text),
        )
        for action in actions:
            key = str(action.get("action_key") or _business_action_key(action))
            action["action_key"] = key
            conn.execute(
                """
                INSERT INTO business_actions (
                    telegram_id, shop_id, action_key, category, title, amount,
                    state, first_seen, last_seen
                ) VALUES (?, ?, ?, ?, ?, ?, 'active', ?, ?)
                ON CONFLICT (telegram_id, shop_id, action_key) DO UPDATE SET
                    category = excluded.category,
                    title = excluded.title,
                    amount = excluded.amount,
                    last_seen = excluded.last_seen
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    key,
                    str(action.get("category_ru") or ""),
                    str(action.get("title") or ""),
                    max(0.0, float(action.get("amount") or 0)),
                    now_text,
                    now_text,
                ),
            )
        rows = conn.execute(
            """
            SELECT action_key, state, snoozed_until
            FROM business_actions
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
        conn.commit()
    states = {str(row["action_key"]): dict(row) for row in rows}
    visible: list[dict[str, Any]] = []
    for action in actions:
        state = states.get(str(action.get("action_key") or ""), {})
        if str(state.get("state") or "active") != "active":
            continue
        visible.append(action)
    return visible


def update_business_action_state(
    telegram_id: int,
    shop_id: int,
    action_key: str,
    state: str,
) -> bool:
    if state not in {"resolved", "snoozed"}:
        return False
    init_product_value_tables()
    now = _utc_now()
    until = now + timedelta(days=7 if state == "resolved" else 3)
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT category, title, amount, state, snoozed_until
            FROM business_actions
            WHERE telegram_id = ? AND shop_id = ? AND action_key = ?
            """,
            (int(telegram_id), int(shop_id), str(action_key)),
        ).fetchone()
        if not row:
            return False
        previous_until = _dt_from_db(row["snoozed_until"])
        already_suppressed = (
            str(row["state"] or "") == state
            and previous_until is not None
            and previous_until > now
        )
        conn.execute(
            """
            UPDATE business_actions
            SET state = ?, snoozed_until = ?, resolved_at = ?, last_seen = last_seen
            WHERE telegram_id = ? AND shop_id = ? AND action_key = ?
            """,
            (
                state,
                _dt_to_db(until),
                _dt_to_db(now) if state == "resolved" else None,
                int(telegram_id),
                int(shop_id),
                str(action_key),
            ),
        )
        if state == "resolved" and not already_suppressed:
            conn.execute(
                """
                INSERT INTO business_value_events (
                    telegram_id, shop_id, action_key, event_type, amount,
                    description, created_at
                ) VALUES (?, ?, ?, 'resolved_action', ?, ?, ?)
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    str(action_key),
                    max(0.0, float(row["amount"] or 0)),
                    f"{row['category']}: {row['title']}",
                    _dt_to_db(now) or "",
                ),
            )
        conn.commit()
    return True


def resolved_business_value(telegram_id: int, shop_id: int) -> float:
    now = datetime.now(UZT)
    month_start = now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT COALESCE(SUM(amount), 0) AS total
            FROM business_value_events
            WHERE telegram_id = ? AND shop_id = ?
              AND event_type = 'resolved_action' AND created_at >= ?
            """,
            (
                int(telegram_id),
                int(shop_id),
                _dt_to_db(month_start.astimezone(timezone.utc)) or "",
            ),
        ).fetchone()
    return float(row["total"] or 0) if row else 0.0


def scheduled_report_was_sent(telegram_id: int, kind: str, period_key: str) -> bool:
    init_product_value_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT 1 FROM scheduled_report_delivery
            WHERE telegram_id = ? AND report_kind = ? AND period_key = ?
            """,
            (int(telegram_id), str(kind), str(period_key)),
        ).fetchone()
    return row is not None


def mark_scheduled_report_sent(telegram_id: int, kind: str, period_key: str) -> None:
    init_product_value_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO scheduled_report_delivery
                (telegram_id, report_kind, period_key, sent_at)
            VALUES (?, ?, ?, ?)
            """,
            (int(telegram_id), str(kind), str(period_key), _dt_to_db(_utc_now()) or ""),
        )
        conn.commit()


def operational_watcher_initialized(telegram_id: int, shop_id: int, kind: str) -> bool:
    init_product_value_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT 1 FROM operational_watcher_baseline
            WHERE telegram_id = ? AND shop_id = ? AND watcher_kind = ?
            """,
            (int(telegram_id), int(shop_id), str(kind)),
        ).fetchone()
    return row is not None


def mark_operational_watcher_initialized(telegram_id: int, shop_id: int, kind: str) -> None:
    init_product_value_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR IGNORE INTO operational_watcher_baseline
                (telegram_id, shop_id, watcher_kind, initialized_at)
            VALUES (?, ?, ?, ?)
            """,
            (int(telegram_id), int(shop_id), str(kind), _dt_to_db(_utc_now()) or ""),
        )
        conn.commit()


def load_product_loss_snapshot(
    telegram_id: int,
    shop_id: int,
) -> dict[str, dict[str, Any]]:
    init_product_value_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT sku_key, product_title, sku_title, sku_id, barcode,
                   missing_qty, defected_qty, price
            FROM product_loss_snapshot
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    return {str(row["sku_key"]): dict(row) for row in rows}


def save_product_loss_snapshot(
    telegram_id: int,
    shop_id: int,
    snapshot: dict[str, dict[str, Any]],
    *,
    reset_absent: bool,
) -> None:
    init_product_value_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        if reset_absent:
            conn.execute(
                """
                UPDATE product_loss_snapshot
                SET missing_qty = 0, defected_qty = 0, updated_at = ?
                WHERE telegram_id = ? AND shop_id = ?
                """,
                (now_text, int(telegram_id), int(shop_id)),
            )
        for key, item in snapshot.items():
            conn.execute(
                """
                INSERT INTO product_loss_snapshot (
                    telegram_id, shop_id, sku_key, product_title, sku_title,
                    sku_id, barcode, missing_qty, defected_qty, price, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (telegram_id, shop_id, sku_key) DO UPDATE SET
                    product_title = excluded.product_title,
                    sku_title = excluded.sku_title,
                    sku_id = excluded.sku_id,
                    barcode = excluded.barcode,
                    missing_qty = excluded.missing_qty,
                    defected_qty = excluded.defected_qty,
                    price = excluded.price,
                    updated_at = excluded.updated_at
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    str(key),
                    str(item.get("product_title") or ""),
                    str(item.get("sku_title") or ""),
                    str(item.get("sku_id") or ""),
                    str(item.get("barcode") or ""),
                    max(0, int(item.get("missing_qty") or 0)),
                    max(0, int(item.get("defected_qty") or 0)),
                    max(0.0, float(item.get("price") or 0)),
                    now_text,
                ),
            )
        conn.commit()


def record_loss_defect_events(
    telegram_id: int,
    shop_id: int,
    changes: list[dict[str, Any]],
) -> None:
    """Persist watcher deltas so period PDF reports can show new defects/losses."""
    if not changes:
        return
    init_product_value_tables()
    detected_at = _dt_to_db(_utc_now()) or ""
    versioned: list[tuple[str, dict[str, Any]]] = []
    for item in changes:
        sku_key = str(item.get("sku_key") or "unknown")
        event_key = loss_event_revision_key(
            db.connect,
            telegram_id=telegram_id,
            shop_id=shop_id,
            sku_key=sku_key,
            missing_qty=max(0, int(item.get("missing_qty") or 0)),
            defected_qty=max(0, int(item.get("defected_qty") or 0)),
        )
        if event_key is not None:
            versioned.append((event_key, item))
    if not versioned:
        return
    with db.connect() as conn:
        for event_key, item in versioned:
            sku_key = str(item.get("sku_key") or "unknown")
            conn.execute(
                """
                INSERT OR IGNORE INTO loss_defect_events (
                    telegram_id, shop_id, event_key, sku_key, product_title,
                    sku_id, barcode, missing_delta, defected_delta,
                    missing_qty, defected_qty, estimated_value, detected_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    event_key,
                    sku_key,
                    str(item.get("product_title") or ""),
                    str(item.get("sku_id") or ""),
                    str(item.get("barcode") or ""),
                    max(0, int(item.get("missing_delta") or 0)),
                    max(0, int(item.get("defected_delta") or 0)),
                    max(0, int(item.get("missing_qty") or 0)),
                    max(0, int(item.get("defected_qty") or 0)),
                    max(0.0, float(item.get("estimated_value") or 0)),
                    detected_at,
                ),
            )
        conn.commit()


def list_loss_defect_events(
    telegram_id: int,
    shop_id: int,
    date_from_ms: int,
    date_to_ms: int,
) -> list[dict[str, Any]]:
    """Return recorded deltas detected inside the selected Uzbekistan period."""
    init_product_value_tables()
    date_from = datetime.fromtimestamp(date_from_ms / 1000, timezone.utc)
    date_to = datetime.fromtimestamp(date_to_ms / 1000, timezone.utc)
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT product_title, sku_id, barcode, missing_delta,
                   defected_delta, missing_qty, defected_qty,
                   estimated_value, detected_at
            FROM loss_defect_events
            WHERE telegram_id = ? AND shop_id = ?
              AND detected_at >= ? AND detected_at <= ?
            ORDER BY detected_at DESC, id DESC
            """,
            (
                int(telegram_id),
                int(shop_id),
                _dt_to_db(date_from) or "",
                _dt_to_db(date_to) or "",
            ),
        ).fetchall()
    return [dict(row) for row in rows]


def get_fbo_acceptance_watch_state(
    telegram_id: int,
    shop_id: int,
    invoice_key: str,
) -> dict[str, Any] | None:
    init_product_value_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT * FROM fbo_acceptance_watch
            WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
            """,
            (int(telegram_id), int(shop_id), str(invoice_key)),
        ).fetchone()
    return dict(row) if row else None


def save_fbo_acceptance_watch_state(
    telegram_id: int,
    shop_id: int,
    invoice_key: str,
    *,
    invoice_id: Any,
    invoice_number: str,
    status: str,
    planned_qty: float,
    accepted_qty: float,
    terminal: bool,
    baseline_notified: bool = False,
) -> None:
    init_product_value_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    notified_at = now_text if baseline_notified else None
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO fbo_acceptance_watch (
                telegram_id, shop_id, invoice_key, invoice_id, invoice_number,
                status, planned_qty, accepted_qty, terminal, first_seen,
                updated_at, notified_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT (telegram_id, shop_id, invoice_key) DO UPDATE SET
                invoice_id = excluded.invoice_id,
                invoice_number = excluded.invoice_number,
                status = excluded.status,
                planned_qty = excluded.planned_qty,
                accepted_qty = excluded.accepted_qty,
                terminal = excluded.terminal,
                updated_at = excluded.updated_at,
                notified_at = COALESCE(fbo_acceptance_watch.notified_at, excluded.notified_at)
            """,
            (
                int(telegram_id),
                int(shop_id),
                str(invoice_key),
                str(invoice_id or ""),
                str(invoice_number or ""),
                str(status or ""),
                max(0.0, float(planned_qty or 0)),
                max(0.0, float(accepted_qty or 0)),
                1 if terminal else 0,
                now_text,
                now_text,
                notified_at,
            ),
        )
        conn.commit()


def mark_fbo_acceptance_notified(
    telegram_id: int,
    shop_id: int,
    invoice_key: str,
) -> None:
    init_product_value_tables()
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE fbo_acceptance_watch
            SET notified_at = ?, next_totals_check_at = NULL, updated_at = ?
            WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
            """,
            (
                _dt_to_db(_utc_now()) or "",
                _dt_to_db(_utc_now()) or "",
                int(telegram_id),
                int(shop_id),
                str(invoice_key),
            ),
        )
        conn.commit()


def fbo_acceptance_totals_recheck_due(
    state: dict[str, Any] | None,
    *,
    now: datetime | None = None,
) -> bool:
    if not state or not state.get("pending_notified_at"):
        return True
    next_check = _dt_from_db(state.get("next_totals_check_at"))
    return next_check is None or next_check <= (now or _utc_now())


def schedule_fbo_acceptance_totals_recheck(
    telegram_id: int,
    shop_id: int,
    invoice_key: str,
    *,
    notice_delivered: bool,
    now: datetime | None = None,
) -> str:
    init_product_value_tables()
    checked_at = now or _utc_now()
    checked_at_text = _dt_to_db(checked_at) or ""
    next_check_text = _dt_to_db(
        checked_at
        + timedelta(seconds=FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS)
    ) or ""
    with db.connect() as conn:
        if notice_delivered:
            conn.execute(
                """
                UPDATE fbo_acceptance_watch
                SET pending_notified_at = COALESCE(pending_notified_at, ?),
                    next_totals_check_at = ?,
                    updated_at = ?
                WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
                  AND notified_at IS NULL
                """,
                (
                    checked_at_text,
                    next_check_text,
                    checked_at_text,
                    int(telegram_id),
                    int(shop_id),
                    str(invoice_key),
                ),
            )
        else:
            conn.execute(
                """
                UPDATE fbo_acceptance_watch
                SET next_totals_check_at = ?, updated_at = ?
                WHERE telegram_id = ? AND shop_id = ? AND invoice_key = ?
                  AND notified_at IS NULL
                  AND pending_notified_at IS NOT NULL
                """,
                (
                    next_check_text,
                    checked_at_text,
                    int(telegram_id),
                    int(shop_id),
                    str(invoice_key),
                ),
            )
        conn.commit()
    return next_check_text


def list_due_fbo_acceptance_totals(
    telegram_id: int,
    shop_id: int,
    *,
    now: datetime | None = None,
    limit: int = 100,
) -> list[dict[str, Any]]:
    init_product_value_tables()
    now_text = _dt_to_db(now or _utc_now()) or ""
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT *
            FROM fbo_acceptance_watch
            WHERE telegram_id = ? AND shop_id = ?
              AND terminal = 1
              AND notified_at IS NULL
              AND pending_notified_at IS NOT NULL
              AND (
                    next_totals_check_at IS NULL
                    OR next_totals_check_at <= ?
                  )
            ORDER BY COALESCE(next_totals_check_at, first_seen), first_seen
            LIMIT ?
            """,
            (
                int(telegram_id),
                int(shop_id),
                now_text,
                max(1, min(500, int(limit))),
            ),
        ).fetchall()
    return [dict(row) for row in rows]


CLAIM_PROFILE_FIELDS = (
    "full_name",
    "company",
    "tax_id",
    "bank_account",
    "mfo",
)


@schema_once
def init_claim_profile_tables() -> None:
    """Create encrypted seller-details storage without exposing fields in SQLite."""
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS claim_profiles (
                telegram_id INTEGER PRIMARY KEY,
                data_encrypted TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def get_claim_profile(telegram_id: int) -> dict[str, str]:
    init_claim_profile_tables()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT data_encrypted
            FROM claim_profiles
            WHERE telegram_id = ?
            """,
            (int(telegram_id),),
        ).fetchone()
    if not row:
        return {}
    try:
        encrypted = row["data_encrypted"] if hasattr(row, "keys") else row[0]
        decoded = json.loads(profile_cipher.decrypt(str(encrypted)))
    except Exception:
        logging.warning(
            "Claim profile could not be decrypted user=%s; profile must be entered again",
            telegram_id,
        )
        return {}
    if not isinstance(decoded, dict):
        return {}
    return {
        field: str(decoded.get(field) or "").strip()
        for field in CLAIM_PROFILE_FIELDS
    }


def claim_profile_complete(profile: dict[str, Any] | None) -> bool:
    values = dict(profile or {})
    return all(str(values.get(field) or "").strip() for field in CLAIM_PROFILE_FIELDS)


def save_claim_profile(telegram_id: int, profile: dict[str, Any]) -> None:
    normalized = {
        field: str(profile.get(field) or "").strip()
        for field in CLAIM_PROFILE_FIELDS
    }
    if not claim_profile_complete(normalized):
        raise ValueError("claim profile is incomplete")
    encrypted = profile_cipher.encrypt(
        json.dumps(normalized, ensure_ascii=False)
    )
    now_text = _dt_to_db(_utc_now()) or ""
    init_claim_profile_tables()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO claim_profiles (telegram_id, data_encrypted, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT (telegram_id) DO UPDATE SET
                data_encrypted = excluded.data_encrypted,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), encrypted, now_text),
        )
        conn.commit()


init_subscription_tables()
_demo_backfill_stats = backfill_demo_redemptions_from_existing_connections()
logging.info(
    "DEMO_R23_BACKFILL users=%s tokens=%s shops=%s decrypt_failed=%s",
    _demo_backfill_stats["users"],
    _demo_backfill_stats["tokens"],
    _demo_backfill_stats["shops"],
    _demo_backfill_stats["decrypt_failed"],
)
init_business_tables()
init_subscription_automation_tables()
init_payment_request_tables()
init_unit_economy_tables()
init_staff_connect_tables()
init_connection_mode_tables()
init_product_value_tables()
init_claim_profile_tables()
init_fbo_booking_tables()
_fbo_session_imported = _import_fbo_cabinet_session_from_env(
    force=FBO_CABINET_SESSION_RESET,
)
if _fbo_session_imported:
    logging.info("FBO_CABINET_SESSION_IMPORTED: encrypted manager session stored")
if FBO_CABINET_ACCESS_TOKEN or FBO_CABINET_REFRESH_TOKEN:
    # The encrypted database copy is the runtime source after bootstrap.
    # BotHost must still remove these variables from its saved configuration;
    # clearing the process environment prevents accidental child-process use.
    os.environ.pop("FBO_CABINET_ACCESS_TOKEN", None)
    os.environ.pop("FBO_CABINET_REFRESH_TOKEN", None)
    FBO_CABINET_ACCESS_TOKEN = ""
    FBO_CABINET_REFRESH_TOKEN = ""
    logging.warning(
        "FBO_CABINET_BOOTSTRAP_CLEARED_FROM_PROCESS: remove plaintext "
        "bootstrap token variables from BotHost after verifying the session"
    )

# --- Языки интерфейса ---
# Основной код отчётов остаётся совместимым с русскими командами, но клиент может выбрать язык меню и основных экранов.
SUPPORTED_LANGUAGES = {"ru", "uz"}


@schema_once
def init_language_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS user_language (
                telegram_id INTEGER PRIMARY KEY,
                lang TEXT NOT NULL DEFAULT 'ru',
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def normalize_lang(value: Any) -> str:
    lang = str(value or "ru").strip().lower()
    if lang.startswith("uz"):
        return "uz"
    return "ru"


def get_user_language(telegram_id: int | None) -> str:
    if telegram_id is None:
        return "ru"
    try:
        with db.connect() as conn:
            row = conn.execute(
                "SELECT lang FROM user_language WHERE telegram_id = ?",
                (int(telegram_id),),
            ).fetchone()
        if row:
            return normalize_lang(row[0] if not isinstance(row, dict) else row.get("lang"))
    except Exception:
        logging.exception("Failed to read user language")
    return "ru"


def set_user_language(telegram_id: int, lang: str) -> None:
    lang = normalize_lang(lang)
    now = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO user_language (telegram_id, lang, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(telegram_id) DO UPDATE SET lang = excluded.lang, updated_at = excluded.updated_at
            """,
            (int(telegram_id), lang, now),
        )
        conn.commit()


# Создаём таблицу языков после определения функции, чтобы не было NameError при запуске.

def language_title(lang: str) -> str:
    return "O‘zbekcha" if normalize_lang(lang) == "uz" else "Русский"


I18N: dict[str, dict[str, str]] = {
    "ru": {
        "choose_action": "Выберите действие",
        "choose_section": "Выберите раздел 👇",
        "main_menu": "Главное меню 👇",
        "cancelled": "Действие отменено.",
        "language_title": "🌐 <b>Язык интерфейса</b>",
        "language_body": "Выберите язык, на котором бот будет показывать меню и основные подсказки.",
        "language_set": "✅ Язык изменён: <b>Русский</b>",
        "language_button_ru": "🇷🇺 Русский",
        "language_button_uz": "🇺🇿 O‘zbekcha",
        "admin_only": "⛔ Админ-панель доступна только владельцу бота.",
        "access_limited": "⛔ <b>Доступ ограничен</b>\n\nБесплатный демо-доступ или подписка закончились.\nВаше подключение Uzum и настройки сохранены — после оплаты всё снова заработает.\n\nВыберите тариф кнопкой ниже. Статус и историю можно открыть через <b>☰ Ещё → 💎 Подписка</b>.",
        "connect_first": "Сначала откройте <b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b> и выберите способ подключения.",
        "connection_deleted": "✅ Подключение Uzum удалено. Подключить его заново можно через <b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
        "token_instruction_title": "🔑 <b>Где взять Uzum Seller API-ключ</b>",
        "support_title": "🆘 <b>Поддержка</b>",
        "security_title": "🔐 <b>Безопасность API-ключа</b>",
    },
    "uz": {
        "choose_action": "Amalni tanlang",
        "choose_section": "Bo‘limni tanlang 👇",
        "main_menu": "Asosiy menyu 👇",
        "cancelled": "Amal bekor qilindi.",
        "language_title": "🌐 <b>Interfeys tili</b>",
        "language_body": "Bot menyu va asosiy ko‘rsatmalarni qaysi tilda ko‘rsatishini tanlang.",
        "language_set": "✅ Til o‘zgartirildi: <b>O‘zbekcha</b>",
        "language_button_ru": "🇷🇺 Русский",
        "language_button_uz": "🇺🇿 O‘zbekcha",
        "admin_only": "⛔ Admin panel faqat bot egasi uchun.",
        "access_limited": "⛔ <b>Kirish cheklangan</b>\n\nBepul demo-kirish yoki obuna muddati tugagan.\nUzum ulanishi va sozlamalaringiz saqlangan — to‘lovdan keyin hammasi yana ishlaydi.\n\nQuyidagi tugma orqali tarifni tanlang. Holat va tarix: <b>☰ Yana → 💎 Obuna</b>.",
        "connect_first": "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> bo‘limini ochib, ulanish usulini tanlang.",
        "connection_deleted": "✅ Uzum ulanishi o‘chirildi. Qayta ulash: <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b>.",
        "token_instruction_title": "🔑 <b>Uzum Seller API-kalitini qayerdan olish mumkin</b>",
        "support_title": "🆘 <b>Yordam</b>",
        "security_title": "🔐 <b>API-kalit xavfsizligi</b>",
    },
}


def tr(lang: str, key: str) -> str:
    lang = normalize_lang(lang)
    return I18N.get(lang, I18N["ru"]).get(key, I18N["ru"].get(key, key))


def tr_user(telegram_id: int | None, key: str) -> str:
    return tr(get_user_language(telegram_id), key)


# --- Автоперевод сообщений с данными на узбекский ---
def _translate_runtime_text_to_uz_base(text: str) -> str:
    """Лёгкий пост-процессор: переводит основные русские ответы и отчёты на узбекский.

    Меню уже переключается отдельными клавиатурами. Этот слой нужен для старых
    функций, где текст отчётов был собран на русском внутри бизнес-логики.
    Числа, ID, SKU, статусы и суммы не меняются.
    """
    if not isinstance(text, str) or not text:
        return text

    replacements = [
        # waiting / service
        ("⌛ Считаю баланс за 30 дней...", "⌛ 30 kunlik balans hisoblanmoqda..."),
        ("⌛ Считаю баланс по всем магазинам за 30 дней...", "⌛ Barcha do‘konlar bo‘yicha 30 kunlik balans hisoblanmoqda..."),
        ("⌛ Считаю продажи за сегодня...", "⌛ Bugungi sotuvlar hisoblanmoqda..."),
        ("⌛ Считаю продажи за вчера...", "⌛ Kechagi sotuvlar hisoblanmoqda..."),
        ("⌛ Считаю продажи за 7 дней...", "⌛ 7 kunlik sotuvlar hisoblanmoqda..."),
        ("⏳ Считаю продажи за сегодня, 7 и 30 дней...", "⏳ Bugun, 7 kun va 30 kunlik sotuvlar hisoblanmoqda..."),
        ("⏳ Считаю заказы по статусам...", "⏳ Buyurtmalar statuslar bo‘yicha hisoblanmoqda..."),
        ("⌛ Считаю топ товаров", "⌛ Top tovarlar hisoblanmoqda"),
        ("⌛ Считаю, на сколько дней хватит остатков...", "⌛ Qoldiq necha kunga yetishi hisoblanmoqda..."),
        ("⏳ Готовлю Excel-отчёт...", "⏳ Excel hisobot tayyorlanmoqda..."),
        ("⏳ Собираю утренний отчёт...", "⏳ Ertalabki hisobot tayyorlanmoqda..."),

        # titles
        ("💰 <b>Баланс Uzum FBO за 30 дней</b>", "💰 <b>Uzum FBO balansi 30 kun uchun</b>"),
        ("💰 <b>Продажи Uzum FBO/FBS за сегодня</b>", "💰 <b>Bugungi Uzum FBO/FBS sotuvlari</b>"),
        ("💰 <b>Продажи Uzum FBO/FBS за вчера</b>", "💰 <b>Kechagi Uzum FBO/FBS sotuvlari</b>"),
        ("💰 <b>Продажи Uzum FBO/FBS за 7 дней</b>", "💰 <b>7 kunlik Uzum FBO/FBS sotuvlari</b>"),
        ("💰 <b>Продажи Uzum FBO/FBS за 30 дней</b>", "💰 <b>30 kunlik Uzum FBO/FBS sotuvlari</b>"),
        ("🌐 <b>Баланс по всем магазинам за 30 дней</b>", "🌐 <b>Barcha do‘konlar bo‘yicha 30 kunlik balans</b>"),
        ("📊 <b>Сводка продаж</b>", "📊 <b>Sotuvlar xulosasi</b>"),
        ("📊 <b>Сводка заказов</b>", "📊 <b>Buyurtmalar xulosasi</b>"),
        ("📦 <b>Остатки</b>", "📦 <b>Qoldiq</b>"),
        ("⚠️ <b>Умное 'Заканчивается'</b>", "⚠️ <b>Qoldiq prognozi</b>"),
        ("🏆 <b>Топ товаров", "🏆 <b>Top tovarlar"),
        ("🐢 <b>Товары без продаж", "🐢 <b>Sotilmayotgan tovarlar"),
        ("🏪 <b>Ваши магазины</b>", "🏪 <b>Do‘konlaringiz</b>"),
        ("📄 <b>FBO-накладные поставки</b>", "📄 <b>FBO yuk xatlari</b>"),
        ("📦 <b>Состав FBO-накладной</b>", "📦 <b>FBO yuk xati tarkibi</b>"),
        ("🌙 <b>Утренний отчёт Uzum</b>", "🌙 <b>Uzum ertalabki hisoboti</b>"),
        ("🛒 <b>Новая продажа Uzum FBO</b>", "🛒 <b>Yangi Uzum FBO sotuvi</b>"),
        ("⚠️ <b>Заканчиваются товары</b>", "⚠️ <b>Tovarlar tugayapti</b>"),
        ("❌ <b>Товары закончились</b>", "❌ <b>Tovarlar tugagan</b>"),
        ("💎 <b>Моя подписка</b>", "💎 <b>Mening obunam</b>"),
        ("👑 <b>Админ-панель</b>", "👑 <b>Admin panel</b>"),

        # labels, finance
        ("Магазинов найдено:", "Topilgan do‘konlar:"),
        ("Магазинов:", "Do‘konlar soni:"),
        ("Магазин:", "Do‘kon:"),
        ("Текущий магазин:", "Joriy do‘kon:"),
        ("Активный магазин:", "Faol do‘kon:"),
        ("Позиции продаж:", "Sotuv pozitsiyalari:"),
        ("Кол-во товаров:", "Tovarlar soni:"),
        ("Возвраты:", "Qaytarishlar:"),
        ("Выручка:", "Tushum:"),
        ("Комиссия Uzum:", "Uzum komissiyasi:"),
        ("Комиссия:", "Komissiya:"),
        ("Логистика:", "Logistika:"),
        ("К выплате всего:", "Jami to‘lovga:"),
        ("К выплате:", "To‘lovga:"),
        ("Уже выведено:", "Allaqachon chiqarilgan:"),
        ("Остаток к выплате:", "To‘lovga qoldi:"),
        ("Статусы:", "Statuslar:"),
        ("Цена продажи:", "Sotuv narxi:"),
        ("ID заказа:", "Buyurtma ID:"),
        ("ID продажи:", "Sotuv ID:"),
        ("Статус:", "Status:"),
        ("Дата:", "Sana:"),
        ("Товар:", "Tovar:"),
        ("Кол-во:", "Soni:"),
        ("Кол-во товаров", "Tovarlar soni"),
        ("Позиции продаж", "Sotuv pozitsiyalari"),
        ("Возвраты", "Qaytarishlar"),
        ("Выручка", "Tushum"),
        ("Логистика", "Logistika"),
        ("Комиссия", "Komissiya"),
        ("К выплате", "To‘lovga"),
        ("Уже выведено", "Allaqachon chiqarilgan"),
        ("Остаток к выплате", "To‘lovga qoldi"),
        ("Позиций продаж", "Sotuv pozitsiyalari"),

        # products / stock
        ("Всего товаров:", "Jami tovarlar:"),
        ("Всего:", "Jami:"),
        ("Остаток:", "Qoldiq:"),
        ("Итого:", "Jami:"),
        ("Разница:", "Farq:"),
        ("Проверить остатки:", "Qoldiqni tekshirish:"),
        ("Уменьшился остаток по SKU", "SKU bo‘yicha qoldiq kamaydi"),
        ("Это может быть продажа, резерв, списание или изменение склада.", "Bu sotuv, rezerv, hisobdan chiqarish yoki ombor o‘zgarishi bo‘lishi mumkin."),
        ("Товары, которые заканчиваются", "Tugayotgan tovarlar"),
        ("Остаток меньше или равен", "Qoldiq kam yoki teng"),
        ("Товар закончился", "Tovar tugagan"),
        ("Потерянные товары", "Yo‘qolgan tovarlar"),
        ("Потеряно:", "Yo‘qolgan:"),
        ("Примерная сумма:", "Taxminiy summa:"),
        ("Продано:", "Sotilgan:"),
        ("Продаж не найдено.", "Sotuvlar topilmadi."),
        ("Не нашёл товаров с остатком и нулевыми продажами.", "Qoldig‘i bor, lekin sotuvi yo‘q tovarlar topilmadi."),
        ("Расчёт примерный", "Hisob-kitob taxminiy"),
        ("хватит примерно на", "taxminan yetadi"),
        ("дней", "kun"),
        ("дня", "kun"),
        ("день", "kun"),
        ("шт.", "dona"),
        ("шт", "dona"),
        ("сум", "so‘m"),

        # invoices / excel
        ("Накладная:", "Yuk xati:"),
        ("Накладная №", "Yuk xati №"),
        ("Создана:", "Yaratilgan:"),
        ("Окно поставки:", "Yetkazib berish oynasi:"),
        ("К поставке:", "Yetkazishga:"),
        ("Принято:", "Qabul qilingan:"),
        ("Сумма:", "Summa:"),
        ("Состав:", "Tarkibi:"),
        ("По накладной:", "Yuk xati bo‘yicha:"),
        ("Расхождение:", "Farq:"),
        ("Закупочная цена:", "Xarid narxi:"),
        ("Excel-отчёт готов", "Excel hisobot tayyor"),
        ("Отчёт готов", "Hisobot tayyor"),

        # explanations / errors
                ("Finance API пока не вернул строки продаж за сегодня. Если в кабинете продажа уже есть, она может появиться здесь позже.",
         "Finance API bugungi sotuvlarni hali qaytarmadi. Agar kabinetda sotuv ko‘rinsa, bu yerda biroz keyin paydo bo‘lishi mumkin."),
        ("за выбранный период", "tanlangan davr uchun"),
        ("за сегодня", "bugun uchun"),
        ("за вчера", "kecha uchun"),
        ("за 7 дней", "7 kun uchun"),
        ("за 30 дней", "30 kun uchun"),
        ("за последние 30 дней", "oxirgi 30 kun uchun"),
        ("Ничего не найдено", "Hech narsa topilmadi"),
        ("Данных нет", "Ma’lumot yo‘q"),
        ("ошибка", "xatolik"),
        ("Ошибка", "Xatolik"),
        ("Попробуйте позже", "Keyinroq urinib ko‘ring"),
    ]
    for old, new in replacements:
        text = text.replace(old, new)
    return text


async def answer_message(
    message: Message,
    text: Any = None,
    *args: Any,
    **kwargs: Any,
) -> Any:
    try:
        chat = getattr(message, "chat", None)
        chat_id = getattr(chat, "id", None)
        telegram_id = (
            int(chat_id)
            if chat_id is not None and int(chat_id) > 0
            else message.from_user.id
            if message.from_user
            else None
        )
        if isinstance(text, str) and get_user_language(telegram_id) == "uz":
            text = translate_runtime_text_to_uz(text)
    except Exception as suppressed_error:
        logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    return await message.answer(text, *args, **kwargs)


async def send_bot_message(
    chat_id: Any,
    text: Any,
    *args: Any,
    **kwargs: Any,
) -> Any:
    try:
        if isinstance(text, str) and get_user_language(int(chat_id)) == "uz":
            text = translate_runtime_text_to_uz(text)
    except Exception as suppressed_error:
        logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    try:
        return await bot.send_message(
            chat_id,
            text,
            *args,
            **kwargs,
        )
    except TelegramForbiddenError as error:
        try:
            mark_telegram_delivery_blocked(int(chat_id), error)
        except Exception:
            logging.exception("Telegram delivery state update failed user=%s", chat_id)
        raise


async def send_bot_document(
    chat_id: Any,
    document: Any,
    *args: Any,
    **kwargs: Any,
) -> Any:
    try:
        return await bot.send_document(
            chat_id,
            document,
            *args,
            **kwargs,
        )
    except TelegramForbiddenError as error:
        try:
            mark_telegram_delivery_blocked(int(chat_id), error)
        except Exception:
            logging.exception("Telegram delivery state update failed user=%s", chat_id)
        raise

# --- Чистка узбекского текста ---
# Первый переводчик выше специально не трогает бизнес-логику, а делает замену текста на лету.
# Здесь финальный слой: убирает смешанные русско-узбекские фразы вроде "Продажи за 30 kun".
_LEGACY_TRANSLATE_RUNTIME_TEXT_TO_UZ = _translate_runtime_text_to_uz_base


def _translate_runtime_text_to_uz_legacy(text: str) -> str:
    if not isinstance(text, str) or not text:
        return text
    text = _LEGACY_TRANSLATE_RUNTIME_TEXT_TO_UZ(text)

    fixes = [
        # Заголовки продаж — без смеси русского и узбекского
        ("💰 <b>Продажи сегодня</b>", "💰 <b>Bugungi savdo</b>"),
        ("💰 <b>Продажи bugun uchun</b>", "💰 <b>Bugungi savdo</b>"),
        ("💰 <b>Продажи за 7 kun</b>", "💰 <b>7 kunlik savdo</b>"),
        ("💰 <b>Продажи 7 kun uchun</b>", "💰 <b>7 kunlik savdo</b>"),
        ("💰 <b>Продажи за 30 kun</b>", "💰 <b>30 kunlik savdo</b>"),
        ("💰 <b>Продажи 30 kun uchun</b>", "💰 <b>30 kunlik savdo</b>"),
        ("💰 <b>Продажи tanlangan davr uchun</b>", "💰 <b>Tanlangan davr savdosi</b>"),
        ("💰 <b>Продажи kecha uchun</b>", "💰 <b>Kechagi savdo</b>"),
        ("💰 <b>Продажи за выбранный период</b>", "💰 <b>Tanlangan davr savdosi</b>"),

        # Частые поля в финансовых отчётах
        ("Проданных строк/позиций:", "Sotuv pozitsiyalari:"),
        ("Sotilgan строк/позitsiyalar:", "Sotuv pozitsiyalari:"),
        ("Sotilgan qator/pozitsiyalar:", "Sotuv pozitsiyalari:"),
        ("Позиций/строк:", "Sotuv pozitsiyalari:"),
        ("строк:", "qatorlar:"),
        ("Строк:", "Qatorlar:"),
        ("Штук:", "Soni:"),
        ("штук:", "soni:"),
        ("Средняя строка:", "O‘rtacha savdo:"),
        ("O‘rtacha строка:", "O‘rtacha savdo:"),
        ("Отменённых строк:", "Bekor qilinganlar:"),
        ("Отмененных строк:", "Bekor qilinganlar:"),
        ("Bekor qilingan qatorlar:", "Bekor qilinganlar:"),
        ("Топ товаров по so‘mme:", "Summa bo‘yicha top tovarlar:"),
        ("Топ товаров по so‘mме:", "Summa bo‘yicha top tovarlar:"),
        ("Топ товаров по сумме:", "Summa bo‘yicha top tovarlar:"),
        ("Юнит-экономика", "Unit iqtisodiyot"),
        ("Себестоимость", "Tannarx"),
        ("Прибыль", "Foyda"),
        ("Маржа", "Marja"),
        ("Top товаров по so‘mme:", "Summa bo‘yicha top tovarlar:"),
        ("Top товаров по сумме:", "Summa bo‘yicha top tovarlar:"),
        ("Top tovarlar по so‘mme:", "Summa bo‘yicha top tovarlar:"),
        ("Top tovarlar по сумме:", "Summa bo‘yicha top tovarlar:"),
        ("по so‘mme", "summa bo‘yicha"),
        ("по so‘mме", "summa bo‘yicha"),
        ("по сумме", "summa bo‘yicha"),
        ("Без названия", "Nomsiz"),

        # Периоды и служебные фразы
        ("за 30 kun", "30 kun uchun"),
        ("за 7 kun", "7 kun uchun"),
        ("за 1 kun", "1 kun uchun"),
        ("Сегодня", "Bugun"),
        ("Вчера", "Kecha"),
        ("7 дней", "7 kun"),
        ("30 дней", "30 kun"),
        ("Ответ Finance API пришёл, но строки продаж не найдены.", "Finance API javob berdi, lekin savdo qatorlari topilmadi."),
        ("Фрагмент ответа:", "Javobdan parcha:"),
        ("Подробно:", "Batafsil:"),
        ("Показаны первые", "Birinchi"),
        ("позиций из", "pozitsiya ko‘rsatildi, jami"),

        # Остатки, накладные, общие поля
        ("Товары без продаж", "Sotilmayotgan tovarlar"),
        ("Не продаётся", "Sotilmayapti"),
        ("Прогноз остатков", "Qoldiq prognozi"),
        ("Все магазины", "Barcha do‘konlar"),
        ("Накладные FBO", "FBO yuk xatlari"),
        ("Состав накладной", "Yuk xati tarkibi"),
        ("Потерянные", "Yo‘qolganlar"),
        ("Заканчивается", "Tugayapti"),
        ("Заканчиваются", "Tugayapti"),
        ("Остатки", "Qoldiq"),
        ("Остаток", "Qoldiq"),
        ("Продано", "Sotilgan"),
        ("Возврат", "Qaytarilgan"),
        ("Возвраты", "Qaytarilganlar"),
        ("Комиссия Uzum", "Uzum komissiyasi"),
        ("Комиссия", "Komissiya"),
        ("Логистика", "Logistika"),
        ("Выручка", "Tushum"),
        ("К выплате всего", "Jami to‘lovga"),
        ("К выплате", "To‘lovga"),
        ("Уже выведено", "Chiqarilgan"),
        ("Остаток к выплате", "To‘lovga qoldi"),
        ("Статусы", "Statuslar"),
        ("Статус", "Status"),
        ("Магазин", "Do‘kon"),
        ("Товар", "Tovar"),
        ("Дата", "Sana"),
        ("Цена продажи", "Sotuv narxi"),
        ("ID заказа", "Buyurtma ID"),
        ("ID продажи", "Sotuv ID"),
        ("Кол-во", "Soni"),
        ("Итого", "Jami"),
        ("Сумма", "Summa"),
        ("Разница", "Farq"),
        ("Расхождение", "Farq"),
        ("Принято", "Qabul qilingan"),
        ("К поставке", "Yetkazishga"),
        ("Накладная", "Yuk xati"),
        ("Отзывы", "Sharhlar"),
        ("Последние отзывы", "Oxirgi sharhlar"),
        ("Новый отзыв", "Yangi sharh"),
        ("Отзыв", "Sharh"),
        ("Оценка", "Baho"),
        ("Клиент", "Mijoz"),
        ("Ответ продавца", "Sotuvchi javobi"),
    ]
    for old, new in fixes:
        text = text.replace(old, new)

    # Безопасная замена валюты/единиц: только как отдельные слова в суммах.
    import re
    text = re.sub(r"(?<=\d)\s*сум\b", " so‘m", text)
    text = re.sub(r"(?<=\d)\s*шт\.?\b", " dona", text)
    return text


# --- Дополнительная чистка узбекского перевода: магазины и уведомления ---
_CLEAN3_TRANSLATE_RUNTIME_TEXT_TO_UZ = _translate_runtime_text_to_uz_legacy


def _translate_runtime_text_to_uz_clean3(text: str) -> str:
    if not isinstance(text, str) or not text:
        return text
    text = _CLEAN3_TRANSLATE_RUNTIME_TEXT_TO_UZ(text)

    fixes = [
        # Магазины
        ("🏪 <b>Ваши do‘konlari:</b>", "🏪 <b>Do‘konlaringiz:</b>"),
        ("🏪 <b>Ваши do‘konlar:</b>", "🏪 <b>Do‘konlaringiz:</b>"),
        ("🏪 <b>Ваши магазины:</b>", "🏪 <b>Do‘konlaringiz:</b>"),
        ("Текущий основной Do‘kon:", "Joriy asosiy do‘kon:"),
        ("Текущий основной магазин:", "Joriy asosiy do‘kon:"),
        ("Joriy основной do‘kon:", "Joriy asosiy do‘kon:"),
        ("Чтобы выбрать:", "Tanlash uchun:"),
        ("не выбран", "tanlanmagan"),

        # Уведомления: заголовки и статусы
        ("💸 <b>Уведомления о новых продажах</b>", "💸 <b>Yangi savdolar xabarnomalari</b>"),
        ("💸 <b>Yangi продажа xabarnomalari</b>", "💸 <b>Yangi savdolar xabarnomalari</b>"),
        ("🔔 <b>Уведомления</b>", "🔔 <b>Xabarnomalar</b>"),
        ("🔔 <b>Уведомления:</b>", "🔔 <b>Xabarnomalar:</b>"),
        ("Уведомления о новых продажах", "Yangi savdolar xabarnomalari"),
        ("Holat: ✅ включены", "Holat: ✅ yoqilgan"),
        ("Holat: ❌ выключены", "Holat: ❌ o‘chirilgan"),
        ("Status: ✅ включены", "Holat: ✅ yoqilgan"),
        ("Status: ❌ выключены", "Holat: ❌ o‘chirilgan"),
        ("Статус: ✅ включены", "Holat: ✅ yoqilgan"),
        ("Статус: ❌ выключены", "Holat: ❌ o‘chirilgan"),
        ("Проверка каждые:", "Tekshiruv har:"),
        ("Tekshiruv har: <b>", "Tekshiruv har <b>"),
        ("сек.", "soniya"),
        ("Состояние: продажи уже запомнены", "Holat: savdolar allaqachon eslab qolingan"),
        ("Состояние: инициализация при следующей проверке", "Holat: keyingi tekshiruvda ishga tushadi"),
        ("Holat: продажи уже запомнены", "Holat: savdolar allaqachon eslab qolingan"),
        ("Holat: инициализация при следующей проверке", "Holat: keyingi tekshiruvda ishga tushadi"),
        ("Бот смотрит Finance API bugun uchun.", "Bot bugungi savdolarni Finance API orqali tekshiradi."),
        ("Бот смотрит Finance API за сегодня.", "Bot bugungi savdolarni Finance API orqali tekshiradi."),
        ("Если Finance API отдаёт продажу с задержкой, уведомление тоже придёт с задержкой.", "Agar Finance API savdoni kechikib bersa, xabarnoma ham kechikib keladi."),
        ("Bot bugungi savdolarni Finance API orqali tekshiradi. Agar Finance API savdoni kechikib bersa, xabarnoma ham kechikib keladi.", "Bot bugungi savdolarni Finance API orqali tekshiradi. Agar savdo kechikib ko‘rinsa, xabarnoma ham biroz kechikib kelishi mumkin."),
        ("Do‘kon:", "Do‘kon:"),
    ]
    for old, new in fixes:
        text = text.replace(old, new)
    return text

def language_markup() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="🇷🇺 Русский", callback_data="set_lang:ru"),
                InlineKeyboardButton(text="🇺🇿 O‘zbekcha", callback_data="set_lang:uz"),
            ]
        ]
    )


MAIN_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔌 Подключить магазин")],
        [KeyboardButton(text="🎥 Как подключить")],
        [KeyboardButton(text="🌐 Язык"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Сначала подключите магазин",
)

MAIN_MENU_RU_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔌 Подключить магазин")],
        [KeyboardButton(text="🎥 Как подключить")],
        [KeyboardButton(text="🌐 Язык"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка"), KeyboardButton(text="👑 Админ")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Сначала подключите магазин",
)

MAIN_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔌 Do‘konni ulash")],
        [KeyboardButton(text="🎥 Qanday ulash kerak")],
        [KeyboardButton(text="🌐 Til"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Avval do‘konni ulang",
)

MAIN_MENU_UZ_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔌 Do‘konni ulash")],
        [KeyboardButton(text="🎥 Qanday ulash kerak")],
        [KeyboardButton(text="🌐 Til"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna"), KeyboardButton(text="👑 Admin")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Avval do‘konni ulang",
)

# Главное меню после подключения: четыре устойчивые категории.
# Отзывы, таймслоты, финансы и настройки находятся внутри «Ещё» и не
# конкурируют с ежедневными разделами продаж, склада и отчётов.
MAIN_MENU_RU_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи"), KeyboardButton(text="📦 Склад")],
        [KeyboardButton(text="📊 Отчёты"), KeyboardButton(text="☰ Ещё")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите раздел",
)

MAIN_MENU_RU_CONNECTED_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи"), KeyboardButton(text="📦 Склад")],
        [KeyboardButton(text="📊 Отчёты"), KeyboardButton(text="☰ Ещё")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите раздел",
)

MAIN_MENU_UZ_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Savdo"), KeyboardButton(text="📦 Ombor")],
        [KeyboardButton(text="📊 Hisobotlar"), KeyboardButton(text="☰ Yana")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bo‘limni tanlang",
)

MAIN_MENU_UZ_CONNECTED_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Savdo"), KeyboardButton(text="📦 Ombor")],
        [KeyboardButton(text="📊 Hisobotlar"), KeyboardButton(text="☰ Yana")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bo‘limni tanlang",
)

# API-only connection has the same stable root. Missing cabinet capabilities
# are shown as explicit locked entries only after the user opens «Ещё».
MAIN_MENU_RU_CONNECTED_API = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи"), KeyboardButton(text="📦 Склад")],
        [KeyboardButton(text="📊 Отчёты"), KeyboardButton(text="☰ Ещё")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите раздел",
)

MAIN_MENU_RU_CONNECTED_API_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи"), KeyboardButton(text="📦 Склад")],
        [KeyboardButton(text="📊 Отчёты"), KeyboardButton(text="☰ Ещё")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите раздел",
)

MAIN_MENU_UZ_CONNECTED_API = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Savdo"), KeyboardButton(text="📦 Ombor")],
        [KeyboardButton(text="📊 Hisobotlar"), KeyboardButton(text="☰ Yana")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bo‘limni tanlang",
)

MAIN_MENU_UZ_CONNECTED_API_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Savdo"), KeyboardButton(text="📦 Ombor")],
        [KeyboardButton(text="📊 Hisobotlar"), KeyboardButton(text="☰ Yana")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bo‘limni tanlang",
)

# Бесплатное демо показывает три доступные функции и отдельно объясняет,
# какие возможности откроются после оплаты.
TRIAL_MAIN_MENU_RU_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи сегодня")],
        [KeyboardButton(text="🌙 Отчёт за вчера")],
        [KeyboardButton(text="🔒 Остальные возможности")],
        [KeyboardButton(text="⚙️ Настройки")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Бесплатный демо-доступ",
)

TRIAL_MAIN_MENU_UZ_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Bugungi savdo")],
        [KeyboardButton(text="🌙 Kechagi hisobot")],
        [KeyboardButton(text="🔒 Boshqa imkoniyatlar")],
        [KeyboardButton(text="⚙️ Sozlamalar")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bepul demo-kirish",
)

TRIAL_SALES_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Продажи сегодня")],
        [KeyboardButton(text="💸 Уведомления о продажах")],
        [KeyboardButton(text="🌙 Отчёт за вчера")],
        [KeyboardButton(text="🔒 Остальные возможности"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Доступные функции демо",
)

TRIAL_SALES_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💰 Bugungi savdo")],
        [KeyboardButton(text="💸 Savdo xabarlari")],
        [KeyboardButton(text="🌙 Kechagi hisobot")],
        [KeyboardButton(text="🔒 Boshqa imkoniyatlar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Demo uchun ochiq imkoniyatlar",
)

TRIAL_SETTINGS_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💸 Уведомления о продажах")],
        [KeyboardButton(text="🏪 Магазины"), KeyboardButton(text="🔐 Подключение Uzum")],
        [KeyboardButton(text="🌐 Язык"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="🔒 Остальные возможности"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Настройки демо-доступа",
)

TRIAL_SETTINGS_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💸 Savdo xabarlari")],
        [KeyboardButton(text="🏪 Do‘konlar"), KeyboardButton(text="🔐 Uzum ulanishi")],
        [KeyboardButton(text="🌐 Til"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="🔒 Boshqa imkoniyatlar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Demo-kirish sozlamalari",
)

TODAY_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📊 Обновить продажи"), KeyboardButton(text="🛒 Заказы FBS")],
        [KeyboardButton(text="🚨 Важно сейчас"), KeyboardButton(text="📆 Вчера")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Оперативная картина на сегодня",
)

TODAY_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📊 Savdoni yangilash"), KeyboardButton(text="🛒 FBS buyurtmalar")],
        [KeyboardButton(text="🚨 Hozir muhim"), KeyboardButton(text="📆 Kecha")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Bugungi tezkor holat",
)

LIMITED_MAIN_MENU_RU_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💳 Выбрать тариф")],
        [KeyboardButton(text="💎 Моя подписка")],
        [KeyboardButton(text="🔐 Подключение Uzum"), KeyboardButton(text="🌐 Язык")],
        [KeyboardButton(text="ℹ️ Помощь")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите тариф для полного доступа",
)

LIMITED_MAIN_MENU_UZ_CONNECTED = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="💳 Tarifni tanlash")],
        [KeyboardButton(text="💎 Mening obunam")],
        [KeyboardButton(text="🔐 Uzum ulanishi"), KeyboardButton(text="🌐 Til")],
        [KeyboardButton(text="ℹ️ Yordam")],
    ],
    resize_keyboard=True,
    input_field_placeholder="To‘liq kirish uchun tarifni tanlang",
)

SALES_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📊 Сегодня"), KeyboardButton(text="📆 Вчера")],
        [KeyboardButton(text="🗓 Продажи 7 дней"), KeyboardButton(text="📅 Продажи 30 дней")],
        [KeyboardButton(text="🛒 Заказы FBS"), KeyboardButton(text="💰 Прибыль 30 дней")],
        [KeyboardButton(text="✨ Ещё по продажам")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Продажи и FBS-заказы",
)

SALES_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📊 Bugun"), KeyboardButton(text="📆 Kecha")],
        [KeyboardButton(text="🗓 7 kunlik savdo"), KeyboardButton(text="📅 30 kunlik savdo")],
        [KeyboardButton(text="🛒 FBS buyurtmalar"), KeyboardButton(text="💰 30 kunlik foyda")],
        [KeyboardButton(text="✨ Yana savdo tahlili")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Savdo va FBS buyurtmalar",
)

SALES_MORE_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🏆 Топ товаров"), KeyboardButton(text="🐢 Не продаётся")],
        [KeyboardButton(text="🌐 Все магазины")],
        [KeyboardButton(text="🧾 Юнит-экономика"), KeyboardButton(text="🧮 Расходы и налоги")],
        [KeyboardButton(text="🔄 Себестоимость Uzum")],
        [KeyboardButton(text="⬅️ Продажи"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительная аналитика",
)

SALES_MORE_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🏆 Top tovarlar"), KeyboardButton(text="🐢 Sotilmayapti")],
        [KeyboardButton(text="🌐 Barcha do‘konlar")],
        [KeyboardButton(text="🧾 Unit iqtisodiyot"), KeyboardButton(text="🧮 Xarajat va soliq")],
        [KeyboardButton(text="🔄 Uzum tannarxi")],
        [KeyboardButton(text="⬅️ Savdo"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Qo‘shimcha tahlil",
)

STOCK_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📦 Все остатки"), KeyboardButton(text="🚚 Что заказать")],
        [KeyboardButton(text="🧭 Потерянные"), KeyboardButton(text="🧪 Брак")],
        [KeyboardButton(text="📑 Претензии")],
        [KeyboardButton(text="🏷 Этикетки"), KeyboardButton(text="🧾 ИКПУ / МХИК")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите нужный отчёт",
)

STOCK_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📦 Barcha qoldiq"), KeyboardButton(text="🚚 Nima buyurtma qilish")],
        [KeyboardButton(text="🧭 Yo‘qolganlar"), KeyboardButton(text="🧪 Brak")],
        [KeyboardButton(text="📑 Pretenziyalar")],
        [KeyboardButton(text="🏷 Etiketkalar"), KeyboardButton(text="🧾 IKPU / MXIK")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Kerakli hisobotni tanlang",
)

NOTIFY_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⚙️ Настроить уведомления")],
        [KeyboardButton(text="⬅️ Настройки"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Уведомления",
)

NOTIFY_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⚙️ Xabarnomalarni sozlash")],
        [KeyboardButton(text="⬅️ Sozlamalar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Xabarnomalar",
)

REPORT_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📅 Отчёт за день")],
        [KeyboardButton(text="📄 PDF-отчёт"), KeyboardButton(text="📊 Excel за 30 дней")],
        [KeyboardButton(text="🌙 Сводка за вчера"), KeyboardButton(text="📅 Автоотчёты")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Отчёты",
)

REPORT_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📅 Kunlik hisobot")],
        [KeyboardButton(text="📄 PDF hisobot"), KeyboardButton(text="📊 30 kunlik Excel")],
        [KeyboardButton(text="🌙 Kechagi xulosa"), KeyboardButton(text="📅 Avtohisobotlar")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Hisobotlar",
)

MORE_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⭐ Отзывы"), KeyboardButton(text="🚨 Важно сейчас")],
        [KeyboardButton(text="🚚 Поставки"), KeyboardButton(text="🧮 Финансы")],
        [KeyboardButton(text="⚙️ Настройки"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительные разделы",
)

MORE_MENU_RU_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⭐ Отзывы"), KeyboardButton(text="🚨 Важно сейчас")],
        [KeyboardButton(text="🚚 Поставки"), KeyboardButton(text="🧮 Финансы")],
        [KeyboardButton(text="⚙️ Настройки"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка"), KeyboardButton(text="👑 Админ")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительные разделы",
)

MORE_MENU_RU_API = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔒 Отзывы"), KeyboardButton(text="🚨 Важно сейчас")],
        [KeyboardButton(text="🚚 Поставки"), KeyboardButton(text="🧮 Финансы")],
        [KeyboardButton(text="⚙️ Настройки"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительные разделы",
)

MORE_MENU_RU_API_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔒 Отзывы"), KeyboardButton(text="🚨 Важно сейчас")],
        [KeyboardButton(text="🚚 Поставки"), KeyboardButton(text="🧮 Финансы")],
        [KeyboardButton(text="⚙️ Настройки"), KeyboardButton(text="ℹ️ Помощь")],
        [KeyboardButton(text="💎 Подписка"), KeyboardButton(text="👑 Админ")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Дополнительные разделы",
)

MORE_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⭐ Sharhlar"), KeyboardButton(text="🚨 Hozir muhim")],
        [KeyboardButton(text="🚚 Yetkazib berish"), KeyboardButton(text="🧮 Moliya")],
        [KeyboardButton(text="⚙️ Sozlamalar"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Qo‘shimcha bo‘limlar",
)

MORE_MENU_UZ_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="⭐ Sharhlar"), KeyboardButton(text="🚨 Hozir muhim")],
        [KeyboardButton(text="🚚 Yetkazib berish"), KeyboardButton(text="🧮 Moliya")],
        [KeyboardButton(text="⚙️ Sozlamalar"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna"), KeyboardButton(text="👑 Admin")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Qo‘shimcha bo‘limlar",
)

MORE_MENU_UZ_API = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔒 Sharhlar"), KeyboardButton(text="🚨 Hozir muhim")],
        [KeyboardButton(text="🚚 Yetkazib berish"), KeyboardButton(text="🧮 Moliya")],
        [KeyboardButton(text="⚙️ Sozlamalar"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Qo‘shimcha bo‘limlar",
)

MORE_MENU_UZ_API_ADMIN = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔒 Sharhlar"), KeyboardButton(text="🚨 Hozir muhim")],
        [KeyboardButton(text="🚚 Yetkazib berish"), KeyboardButton(text="🧮 Moliya")],
        [KeyboardButton(text="⚙️ Sozlamalar"), KeyboardButton(text="ℹ️ Yordam")],
        [KeyboardButton(text="💎 Obuna"), KeyboardButton(text="👑 Admin")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Qo‘shimcha bo‘limlar",
)

SUPPLIES_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🗓 Таймслоты")],
        [KeyboardButton(text="📄 Накладные FBO"), KeyboardButton(text="🚚 Контроль приёмки")],
        [KeyboardButton(text="⚙️ Параметры поставки")],
        [KeyboardButton(text="⬅️ Ещё"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Поставки и приёмка",
)

SUPPLIES_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🗓 Taymslotlar")],
        [KeyboardButton(text="📄 FBO yuk xatlari"), KeyboardButton(text="🚚 Qabul nazorati")],
        [KeyboardButton(text="⚙️ Yetkazish sozlamasi")],
        [KeyboardButton(text="⬅️ Yana"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Yetkazib berish va qabul",
)

SETTINGS_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔔 Уведомления")],
        [KeyboardButton(text="🏪 Магазины"), KeyboardButton(text="🌐 Язык")],
        [KeyboardButton(text="💰 Налог и расходы"), KeyboardButton(text="🚚 Настройки поставки")],
        [KeyboardButton(text="🧾 Данные для претензий")],
        [KeyboardButton(text="🔐 API и подключение"), KeyboardButton(text="🌐 Веб-кабинет")],
        [KeyboardButton(text="ℹ️ Помощь"), KeyboardButton(text="💎 Подписка")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Настройки",
)

SETTINGS_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔔 Xabarnomalar")],
        [KeyboardButton(text="🏪 Do‘konlar"), KeyboardButton(text="🌐 Til")],
        [KeyboardButton(text="💰 Soliq va xarajatlar"), KeyboardButton(text="🚚 Yetkazish sozlamalari")],
        [KeyboardButton(text="🧾 Pretenziya ma’lumotlari")],
        [KeyboardButton(text="🔐 API va ulanish"), KeyboardButton(text="🌐 Veb-kabinet")],
        [KeyboardButton(text="ℹ️ Yordam"), KeyboardButton(text="💎 Obuna")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Sozlamalar",
)

FINANCE_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🏛 Налоговая ставка"), KeyboardButton(text="🧾 Расходы Uzum")],
        [KeyboardButton(text="🔄 Себестоимость Uzum"), KeyboardButton(text="💰 Прибыль")],
        [KeyboardButton(text="📣 Внешние расходы"), KeyboardButton(text="🧾 Юнит-экономика")],
        [KeyboardButton(text="⬅️ Настройки"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Финансы",
)

FINANCE_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🏛 Soliq stavkasi"), KeyboardButton(text="🧾 Uzum xarajatlari")],
        [KeyboardButton(text="🔄 Uzum tannarxi"), KeyboardButton(text="💰 Foyda")],
        [KeyboardButton(text="📣 Tashqi xarajatlar"), KeyboardButton(text="🧾 Unit iqtisodiyot")],
        [KeyboardButton(text="⬅️ Sozlamalar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Moliya",
)

CONNECTION_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="✅ Проверить подключение")],
        [KeyboardButton(text="🌟 Полное подключение")],
        [KeyboardButton(text="🔑 Инструкция API-ключа")],
        [KeyboardButton(text="🔌 Обновить API-ключ"), KeyboardButton(text="🔐 Безопасность")],
        [KeyboardButton(text="⬅️ Настройки"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Подключение Uzum",
)

CONNECTION_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="✅ Ulanishni tekshirish")],
        [KeyboardButton(text="🌟 To‘liq ulanish")],
        [KeyboardButton(text="🔑 API-kalit yo‘riqnomasi")],
        [KeyboardButton(text="🔌 API-kalitni yangilash"), KeyboardButton(text="🔐 Xavfsizlik")],
        [KeyboardButton(text="⬅️ Sozlamalar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Uzum ulanishi",
)

CONNECTION_MENU_RU_MANAGER = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="✅ Проверить подключение")],
        [KeyboardButton(text="🔓 Отключить полный доступ")],
        [KeyboardButton(text="🔑 Инструкция API-ключа")],
        [KeyboardButton(text="🔌 Обновить API-ключ"), KeyboardButton(text="🔐 Безопасность")],
        [KeyboardButton(text="⬅️ Настройки"), KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Полное подключение Uzum",
)

CONNECTION_MENU_UZ_MANAGER = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="✅ Ulanishni tekshirish")],
        [KeyboardButton(text="🔓 To‘liq kirishni o‘chirish")],
        [KeyboardButton(text="🔑 API-kalit yo‘riqnomasi")],
        [KeyboardButton(text="🔌 API-kalitni yangilash"), KeyboardButton(text="🔐 Xavfsizlik")],
        [KeyboardButton(text="⬅️ Sozlamalar"), KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Uzum to‘liq ulanishi",
)

CONNECT_INPUT_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Отмена")]],
    resize_keyboard=True,
    input_field_placeholder="Вставьте API-ключ сюда",
)

CONNECT_INPUT_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
    resize_keyboard=True,
    input_field_placeholder="API-kalitni shu yerga kiriting",
)

CANCEL_INPUT_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Отмена")]],
    resize_keyboard=True,
    input_field_placeholder="Введите данные или отмените действие",
)

CANCEL_INPUT_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
    resize_keyboard=True,
    input_field_placeholder="Ma’lumot kiriting yoki bekor qiling",
)

CLAIM_PROFILE_INPUT_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Отмена")]],
    resize_keyboard=True,
    input_field_placeholder="Введите значение",
)

CLAIM_PROFILE_INPUT_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[[KeyboardButton(text="❌ Bekor qilish")]],
    resize_keyboard=True,
    input_field_placeholder="Qiymatni kiriting",
)

ATTENTION_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔍 Проверить всё")],
        [KeyboardButton(text="⚠️ Остатки"), KeyboardButton(text="🧭 Потери и брак")],
        [KeyboardButton(text="❌ Отмены и возвраты"), KeyboardButton(text="📉 Проверить прибыль")],
        [KeyboardButton(text="🏠 Главное")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Выберите понятную проверку",
)

ATTENTION_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🔍 Hammasini tekshirish")],
        [KeyboardButton(text="⚠️ Qoldiqlar"), KeyboardButton(text="🧭 Yo‘qotish va brak")],
        [KeyboardButton(text="❌ Bekor va qaytarish"), KeyboardButton(text="📉 Foydani tekshirish")],
        [KeyboardButton(text="🏠 Asosiy")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Tushunarli tekshiruvni tanlang",
)

ADMIN_PANEL_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="👥 Пользователи"), KeyboardButton(text="🔌 Подключения Uzum")],
        [KeyboardButton(text="💳 Оплаты")],
        [KeyboardButton(text="⏳ Скоро заканчиваются"), KeyboardButton(text="⛔ Заблокированные")],
        [KeyboardButton(text="✅ Проверить подключение"), KeyboardButton(text="🎥 Видеоинструкция")],
        [KeyboardButton(text="📦 Бэкап базы")],
        [KeyboardButton(text="📢 Рассылка"), KeyboardButton(text="⬅️ Главное меню")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Админ-панель",
)

ADMIN_PANEL_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="👥 Foydalanuvchilar"), KeyboardButton(text="🔌 Uzum ulanishlari")],
        [KeyboardButton(text="💳 To‘lovlar")],
        [KeyboardButton(text="⏳ Tugayotganlar"), KeyboardButton(text="⛔ Bloklanganlar")],
        [KeyboardButton(text="✅ Ulanishni tekshirish"), KeyboardButton(text="🎥 API ulash videosi")],
        [KeyboardButton(text="📦 Baza zaxirasi")],
        [KeyboardButton(text="📢 Xabar yuborish"), KeyboardButton(text="⬅️ Asosiy menyu")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Admin panel",
)

ADMIN_PANEL_MANAGER_MENU_RU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="👥 Пользователи"), KeyboardButton(text="🔌 Подключения Uzum")],
        [KeyboardButton(text="💳 Оплаты")],
        [KeyboardButton(text="⏳ Скоро заканчиваются"), KeyboardButton(text="⛔ Заблокированные")],
        [KeyboardButton(text="✅ Проверить подключение"), KeyboardButton(text="🎥 Видеоинструкция")],
        [KeyboardButton(text="📢 Рассылка"), KeyboardButton(text="⬅️ Главное меню")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Админ-панель",
)

ADMIN_PANEL_MANAGER_MENU_UZ = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="👥 Foydalanuvchilar"), KeyboardButton(text="🔌 Uzum ulanishlari")],
        [KeyboardButton(text="💳 To‘lovlar")],
        [KeyboardButton(text="⏳ Tugayotganlar"), KeyboardButton(text="⛔ Bloklanganlar")],
        [KeyboardButton(text="✅ Ulanishni tekshirish"), KeyboardButton(text="🎥 API ulash videosi")],
        [KeyboardButton(text="📢 Xabar yuborish"), KeyboardButton(text="⬅️ Asosiy menyu")],
    ],
    resize_keyboard=True,
    input_field_placeholder="Admin panel",
)

# Для совместимости: если где-то осталась статичная разметка, будет русский вариант.
MAIN_MENU = MAIN_MENU_RU
ADMIN_PANEL_MENU = ADMIN_PANEL_MENU_RU
ANALYTICS_MENU = MAIN_MENU_RU
PRODUCTS_MENU = MAIN_MENU_RU
ORDERS_MENU = MAIN_MENU_RU
NOTIFICATIONS_MENU = MAIN_MENU_RU


def _user_has_uzum_connection(telegram_id: int | None) -> bool:
    if not telegram_id:
        return False
    try:
        if hasattr(db, "has_uzum_connection"):
            return bool(db.has_uzum_connection(int(telegram_id)))
        user = db.get_user(int(telegram_id))
        return bool(user and user["uzum_token_encrypted"])
    except Exception:
        return False


def main_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    lang = get_user_language(telegram_id)
    admin = is_admin(telegram_id)
    connected = _user_has_uzum_connection(telegram_id)
    manager_mode = (
        default_connection_mode(int(telegram_id)) == CONNECTION_MODE_MANAGER
        if telegram_id is not None and connected
        else False
    )
    access_level = (
        subscription_access_level(int(telegram_id))
        if telegram_id is not None
        else "pending"
    )

    if lang == "uz":
        if connected:
            if access_level == "trial":
                return TRIAL_MAIN_MENU_UZ_CONNECTED
            if access_level in {"pending", "expired", "blocked"}:
                return LIMITED_MAIN_MENU_UZ_CONNECTED
            if manager_mode:
                return MAIN_MENU_UZ_CONNECTED_ADMIN if admin else MAIN_MENU_UZ_CONNECTED
            return (
                MAIN_MENU_UZ_CONNECTED_API_ADMIN
                if admin
                else MAIN_MENU_UZ_CONNECTED_API
            )
        return MAIN_MENU_UZ_ADMIN if admin else MAIN_MENU_UZ

    if connected:
        if access_level == "trial":
            return TRIAL_MAIN_MENU_RU_CONNECTED
        if access_level in {"pending", "expired", "blocked"}:
            return LIMITED_MAIN_MENU_RU_CONNECTED
        if manager_mode:
            return MAIN_MENU_RU_CONNECTED_ADMIN if admin else MAIN_MENU_RU_CONNECTED
        return (
            MAIN_MENU_RU_CONNECTED_API_ADMIN
            if admin
            else MAIN_MENU_RU_CONNECTED_API
        )
    return MAIN_MENU_RU_ADMIN if admin else MAIN_MENU_RU


def sales_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    if telegram_id is not None and subscription_access_level(int(telegram_id)) == "trial":
        return TRIAL_SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else TRIAL_SALES_MENU_RU
    return SALES_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MENU_RU


def today_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return TODAY_MENU_UZ if get_user_language(telegram_id) == "uz" else TODAY_MENU_RU


def supplies_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return SUPPLIES_MENU_UZ if get_user_language(telegram_id) == "uz" else SUPPLIES_MENU_RU


def sales_more_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return SALES_MORE_MENU_UZ if get_user_language(telegram_id) == "uz" else SALES_MORE_MENU_RU


def stock_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return STOCK_MENU_UZ if get_user_language(telegram_id) == "uz" else STOCK_MENU_RU


def notify_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return NOTIFY_MENU_UZ if get_user_language(telegram_id) == "uz" else NOTIFY_MENU_RU


def report_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return REPORT_MENU_UZ if get_user_language(telegram_id) == "uz" else REPORT_MENU_RU


def more_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    lang = get_user_language(telegram_id)
    admin = is_admin(telegram_id)
    connected = _user_has_uzum_connection(telegram_id)
    manager_mode = (
        default_connection_mode(int(telegram_id)) == CONNECTION_MODE_MANAGER
        if telegram_id is not None and connected
        else False
    )
    if lang == "uz":
        if manager_mode:
            return MORE_MENU_UZ_ADMIN if admin else MORE_MENU_UZ
        return MORE_MENU_UZ_API_ADMIN if admin else MORE_MENU_UZ_API
    if manager_mode:
        return MORE_MENU_RU_ADMIN if admin else MORE_MENU_RU
    return MORE_MENU_RU_API_ADMIN if admin else MORE_MENU_RU_API


def settings_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    if telegram_id is not None:
        level = subscription_access_level(int(telegram_id))
        if level == "trial":
            return TRIAL_SETTINGS_MENU_UZ if get_user_language(telegram_id) == "uz" else TRIAL_SETTINGS_MENU_RU
        if level in {"pending", "expired", "blocked"} and _user_has_uzum_connection(telegram_id):
            return LIMITED_MAIN_MENU_UZ_CONNECTED if get_user_language(telegram_id) == "uz" else LIMITED_MAIN_MENU_RU_CONNECTED
    return SETTINGS_MENU_UZ if get_user_language(telegram_id) == "uz" else SETTINGS_MENU_RU


def finance_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return FINANCE_MENU_UZ if get_user_language(telegram_id) == "uz" else FINANCE_MENU_RU


def connection_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    lang = get_user_language(telegram_id)
    manager_mode = False
    if telegram_id is not None:
        try:
            manager_mode = bool(manager_shop_ids_for_user(int(telegram_id)))
        except Exception:
            manager_mode = False
    if lang == "uz":
        return CONNECTION_MENU_UZ_MANAGER if manager_mode else CONNECTION_MENU_UZ
    return CONNECTION_MENU_RU_MANAGER if manager_mode else CONNECTION_MENU_RU


def cancel_input_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return (
        CANCEL_INPUT_MENU_UZ
        if get_user_language(telegram_id) == "uz"
        else CANCEL_INPUT_MENU_RU
    )


def attention_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    return ATTENTION_MENU_UZ if get_user_language(telegram_id) == "uz" else ATTENTION_MENU_RU


def _message_user_id(message: Message) -> int | None:
    try:
        return message.from_user.id if message.from_user else None
    except Exception:
        return None


def sales_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return sales_menu_for_user(_message_user_id(message))


def today_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return today_menu_for_user(_message_user_id(message))


def supplies_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return supplies_menu_for_user(_message_user_id(message))


def sales_more_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return sales_more_menu_for_user(_message_user_id(message))


def stock_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return stock_menu_for_user(_message_user_id(message))


def notify_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return notify_menu_for_user(_message_user_id(message))


def report_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return report_menu_for_user(_message_user_id(message))


def more_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return more_menu_for_user(_message_user_id(message))


def settings_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return settings_menu_for_user(_message_user_id(message))


def finance_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return finance_menu_for_user(_message_user_id(message))


def connection_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return connection_menu_for_user(_message_user_id(message))


def attention_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    return attention_menu_for_user(_message_user_id(message))


def menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    try:
        telegram_id = message.from_user.id if message.from_user else None
    except Exception:
        telegram_id = None
    return main_menu_for_user(telegram_id)


def admin_menu_for_user(telegram_id: int | None) -> ReplyKeyboardMarkup:
    lang = get_user_language(telegram_id)
    if is_owner(telegram_id):
        return ADMIN_PANEL_MENU_UZ if lang == "uz" else ADMIN_PANEL_MENU_RU
    return ADMIN_PANEL_MANAGER_MENU_UZ if lang == "uz" else ADMIN_PANEL_MANAGER_MENU_RU


def admin_menu_for_message(message: Message) -> ReplyKeyboardMarkup:
    try:
        telegram_id = message.from_user.id if message.from_user else None
    except Exception:
        telegram_id = None
    return admin_menu_for_user(telegram_id)


# --- Универсальная постраничность для длинных списков ---
LIST_PAGE_SIZE = max(
    5,
    min(20, int(os.getenv("LIST_PAGE_SIZE", "10") or "10")),
)
PAGED_LIST_TTL_SECONDS = max(
    300,
    int(os.getenv("PAGED_LIST_TTL_SECONDS", "1800") or "1800"),
)
PAGED_LIST_MAX_SESSIONS = max(
    20,
    int(os.getenv("PAGED_LIST_MAX_SESSIONS", "200") or "200"),
)
_paged_list_cache: dict[tuple[int, str], dict[str, Any]] = {}


def _page_size_safe(value: Any = None) -> int:
    try:
        raw = int(value or LIST_PAGE_SIZE)
    except (TypeError, ValueError):
        raw = LIST_PAGE_SIZE
    return max(5, min(20, raw))


def _paged_kind_key(value: Any) -> str:
    safe = "".join(
        char
        for char in str(value or "list").lower()
        if char.isascii() and (char.isalnum() or char in {"_", "-"})
    )
    return safe[:24] or "list"


def _prune_paged_list_cache() -> None:
    now = time.monotonic()
    stale = [
        key
        for key, session in _paged_list_cache.items()
        if now - float(session.get("created_at") or 0) > PAGED_LIST_TTL_SECONDS
    ]
    for key in stale:
        _paged_list_cache.pop(key, None)

    overflow = len(_paged_list_cache) - PAGED_LIST_MAX_SESSIONS
    if overflow <= 0:
        return
    oldest = sorted(
        _paged_list_cache,
        key=lambda key: float(_paged_list_cache[key].get("created_at") or 0),
    )
    for key in oldest[:overflow]:
        _paged_list_cache.pop(key, None)


def _reports_section_text(lang: str) -> str:
    if normalize_lang(lang) == "uz":
        return (
            "📊 <b>Hisobotlar</b>\n\n"
            "📅 <b>Kunlik hisobot</b> — tanlangan kun uchun savdo, xarajat va foyda; chat, PDF va Excel.\n"
            "📄 <b>PDF hisobot</b> — oddiy xulosa; keyin bugun, 7 yoki 30 kunni tanlaysiz.\n"
            "📊 <b>30 kunlik Excel</b> — savdo, tovarlar, qoldiq va muammolar alohida varaqlarda.\n"
            "🌙 <b>Kechagi xulosa</b> — chatdagi qisqa natija.\n"
            "📅 <b>Avtohisobotlar</b> — yuborish jadvali.\n\n"
            "Kerakli tugmani tanlang 👇"
        )
    return (
        "📊 <b>Отчёты</b>\n\n"
        "📅 <b>Отчёт за день</b> — продажи, расходы и прибыль за выбранную дату; в чате, PDF и Excel.\n"
        "📄 <b>PDF-отчёт</b> — простая сводка; после нажатия выберите сегодня, 7 или 30 дней.\n"
        "📊 <b>Excel за 30 дней</b> — продажи, товары, склад и проблемы на отдельных листах.\n"
        "🌙 <b>Сводка за вчера</b> — короткий результат прямо в чате.\n"
        "📅 <b>Автоотчёты</b> — расписание отправки.\n\n"
        "Выберите нужную кнопку 👇"
    )


def _section_text_and_markup(
    section: str,
    telegram_id: int,
    lang: str,
) -> tuple[str, ReplyKeyboardMarkup]:
    if section == "sales":
        text = (
            "💰 <b>Savdo</b>\nKerakli davr yoki hisobotni tanlang 👇"
            if lang == "uz"
            else "💰 <b>Продажи</b>\nВыберите период или отчёт 👇"
        )
        return text, sales_menu_for_user(telegram_id)
    if section == "stock":
        text = (
            "📦 <b>Ombor</b>\nQoldiq, prognoz yoki yo‘qotishlarni tanlang 👇"
            if lang == "uz"
            else "📦 <b>Склад</b>\nВыберите остатки, прогноз или потери 👇"
        )
        return text, stock_menu_for_user(telegram_id)
    if section == "attention":
        text = (
            "🚨 <b>Hozir muhim</b>\nKerakli bo‘limni tanlang 👇"
            if lang == "uz"
            else "🚨 <b>Важно сейчас</b>\nВыберите нужный раздел 👇"
        )
        return text, attention_menu_for_user(telegram_id)
    if section == "reports":
        return _reports_section_text(lang), report_menu_for_user(telegram_id)
    text = "🏠 <b>Asosiy menyu</b>" if lang == "uz" else "🏠 <b>Главное меню</b>"
    return text, main_menu_for_user(telegram_id)


def _paged_markup(
    kind: str,
    page: int,
    total_pages: int,
    lang: str,
    section: str = "main",
) -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = []
    if total_pages > 1:
        navigation: list[InlineKeyboardButton] = []
        if page > 0:
            navigation.append(
                InlineKeyboardButton(
                    text="⬅️ Oldingi" if lang == "uz" else "⬅️ Назад",
                    callback_data=f"pglist:{kind}:{page - 1}",
                )
            )
        navigation.append(
            InlineKeyboardButton(
                text=f"{page + 1}/{total_pages}",
                callback_data="pgnoop",
            )
        )
        if page < total_pages - 1:
            navigation.append(
                InlineKeyboardButton(
                    text="Keyingi ➡️" if lang == "uz" else "Далее ➡️",
                    callback_data=f"pglist:{kind}:{page + 1}",
                )
            )
        rows.append(navigation)
    rows.append(
        [
            InlineKeyboardButton(
                text="⬅️ Bo‘limga" if lang == "uz" else "⬅️ В раздел",
                callback_data=f"pgsection:{section}",
            ),
            InlineKeyboardButton(
                text="🏠 Menyu" if lang == "uz" else "🏠 Меню",
                callback_data="pgmain",
            ),
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=rows)


def _paged_text(session: dict[str, Any], page: int) -> str:
    items = [str(item) for item in (session.get("items") or [])]
    page_size = _page_size_safe(session.get("page_size"))
    total = len(items)
    total_pages = max(1, (total + page_size - 1) // page_size)
    page = max(0, min(int(page), total_pages - 1))
    start_index = page * page_size
    chunk = items[start_index:start_index + page_size]
    start_number = start_index + 1 if total else 0
    end_number = start_index + len(chunk)
    lang = normalize_lang(session.get("lang"))
    if lang == "uz":
        meta = (
            f"Ko‘rsatilmoqda: <b>{start_number}–{end_number}</b> / <b>{total}</b>\n"
            f"Sahifa: <b>{page + 1}/{total_pages}</b>"
        )
    else:
        meta = (
            f"Показано: <b>{start_number}–{end_number}</b> из <b>{total}</b>\n"
            f"Страница: <b>{page + 1}/{total_pages}</b>"
        )
    parts = [
        str(session.get("title") or ""),
        *[str(value) for value in (session.get("summary") or []) if value],
        meta,
    ]
    if chunk:
        parts.append("\n\n".join(chunk))
    return "\n\n".join(part for part in parts if part)


async def send_paginated_list(
    message: Message,
    *,
    kind: str,
    title: str,
    items: list[str],
    summary: list[str] | None = None,
    empty_text: str | None = None,
    section: str = "main",
    page_size: int | None = None,
    reply_markup: ReplyKeyboardMarkup | None = None,
) -> None:
    user_id = message.from_user.id if message.from_user else 0
    lang = get_user_language(user_id)
    if not items:
        await answer_message(message, 
            empty_text
            or ("Ma’lumot topilmadi." if lang == "uz" else "Данные не найдены."),
            reply_markup=reply_markup or menu_for_message(message),
        )
        return

    _prune_paged_list_cache()
    safe_kind = _paged_kind_key(kind)
    safe_section = section if section in {"sales", "stock", "attention", "reports"} else "main"
    session = {
        "title": title,
        "summary": list(summary or []),
        "items": list(items),
        "lang": lang,
        "section": safe_section,
        "page_size": _page_size_safe(page_size),
        "created_at": time.monotonic(),
    }
    _paged_list_cache[(int(user_id), safe_kind)] = session
    total_pages = max(
        1,
        (len(items) + int(session["page_size"]) - 1) // int(session["page_size"]),
    )
    await answer_message(message, 
        _paged_text(session, 0),
        reply_markup=_paged_markup(
            safe_kind,
            0,
            total_pages,
            lang,
            safe_section,
        ),
    )


@dp.callback_query(F.data == "pgnoop")
async def paged_noop_callback(callback: CallbackQuery) -> None:
    await callback.answer()


@dp.callback_query(F.data == "pgmain")
async def paged_main_callback(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id if callback.from_user else 0
    lang = get_user_language(user_id)
    text, markup = _section_text_and_markup("main", user_id, lang)
    if callback.message:
        await answer_message(callback.message, text, reply_markup=markup)
    await callback.answer()


@dp.callback_query(F.data.startswith("pgsection:"))
async def paged_section_callback(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id if callback.from_user else 0
    lang = get_user_language(user_id)
    section = str(callback.data or "").split(":", 1)[-1]
    text, markup = _section_text_and_markup(section, user_id, lang)
    if callback.message:
        await answer_message(callback.message, text, reply_markup=markup)
    await callback.answer()


@dp.callback_query(F.data.startswith("pglist:"))
async def paged_list_callback(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id if callback.from_user else 0
    lang = get_user_language(user_id)
    if not has_paid_subscription(user_id):
        if subscription_access_level(user_id) == "trial":
            await send_trial_premium_locked(callback, user_id)
        else:
            await callback.answer(
                "Obuna tugagan" if lang == "uz" else "Подписка закончилась",
                show_alert=True,
            )
        return
    try:
        _, raw_kind, raw_page = str(callback.data or "").split(":", 2)
        kind = _paged_kind_key(raw_kind)
        page = int(raw_page)
    except (TypeError, ValueError):
        await callback.answer()
        return

    _prune_paged_list_cache()
    session = _paged_list_cache.get((int(user_id), kind))
    if not session:
        await callback.answer(
            "Ro‘yxat eskirdi. Bo‘limni qayta oching."
            if lang == "uz"
            else "Список устарел. Откройте раздел заново.",
            show_alert=True,
        )
        return

    page_size = _page_size_safe(session.get("page_size"))
    total_pages = max(
        1,
        (len(session.get("items") or []) + page_size - 1) // page_size,
    )
    page = max(0, min(page, total_pages - 1))
    try:
        if callback.message:
            await callback.message.edit_text(
                _paged_text(session, page),
                reply_markup=_paged_markup(
                    kind,
                    page,
                    total_pages,
                    str(session.get("lang") or lang),
                    str(session.get("section") or "main"),
                ),
            )
        await callback.answer()
    except Exception:
        logging.exception(
            "Paged list callback failed user=%s kind=%s page=%s",
            user_id,
            kind,
            page,
        )
        await callback.answer(
            "Sahifani ochib bo‘lmadi"
            if lang == "uz"
            else "Не получилось открыть страницу",
            show_alert=True,
        )


# Переопределяем тексты подписки после инициализации языка, чтобы /my_subscription был на выбранном языке.
def subscription_status_text(telegram_id: int) -> str:
    row = ensure_subscription(telegram_id)
    lang = get_user_language(telegram_id)
    level = subscription_access_level(telegram_id)
    if is_admin(telegram_id):
        return "👑 Admin kirish: cheklovsiz" if lang == "uz" else "👑 Админ-доступ: без ограничений"
    if int(row.get("blocked") or 0) == 1:
        return "⛔ Foydalanuvchi bloklangan" if lang == "uz" else "⛔ Пользователь заблокирован"
    if level == "pending":
        return (
            "🎁 Bepul demo-kirish do‘kon ulangandan keyin boshlanadi"
            if lang == "uz"
            else "🎁 Бесплатный демо-доступ начнётся после подключения магазина"
        )
    paid_until = _dt_from_db(row.get("subscription_until"))
    if level == "paid":
        return (
            f"✅ Obuna {_fmt_dt(paid_until)} gacha faol"
            if lang == "uz"
            else f"✅ Подписка активна до {_fmt_dt(paid_until)}"
        )
    if level == "trial":
        return (
            f"🎁 Cheklangan bepul demo · qoldi {demo_remaining_text(telegram_id, lang)}"
            if lang == "uz"
            else f"🎁 Ограниченный бесплатный демо-доступ · осталось {demo_remaining_text(telegram_id, lang)}"
        )
    if row.get("trial_started_at") or row.get("trial_until"):
        return (
            "⛔ Bepul demo-kirish tugagan"
            if lang == "uz"
            else "⛔ Бесплатный демо-доступ закончился"
        )
    return "⛔ Obuna muddati tugagan" if lang == "uz" else "⛔ Подписка закончилась"


def subscription_full_text(telegram_id: int) -> str:
    row = ensure_subscription(telegram_id)
    status = subscription_status_text(telegram_id)
    lang = get_user_language(telegram_id)
    level = subscription_access_level(telegram_id)

    if is_admin(telegram_id):
        if lang == "uz":
            return (
                "💎 <b>Mening obunam</b>\n\n"
                f"Telegram ID: <code>{telegram_id}</code>\n"
                f"Holat: {status}\n\n"
                "Admin uchun demo va to‘lov sanasi muhim emas — kirish doim ochiq.\n\n"
                "Admin buyruqlari:\n"
                "• <code>/admin</code> — admin panel\n"
                "• <code>/users</code> — foydalanuvchilar\n"
                "• <code>/extend ID 30</code> — kirishni uzaytirish\n"
                "• <code>/block ID</code> — bloklash\n"
                "• <code>/unblock ID</code> — blokdan chiqarish\n"
                "• <code>/paid ID summa kun</code> — to‘lovni yozish\n"
                "• <code>/payments</code> — to‘lovlar tarixi\n"
                "• <code>/backup_db</code> — baza zaxirasi"
            )
        return (
            "💎 <b>Моя подписка</b>\n\n"
            f"Telegram ID: <code>{telegram_id}</code>\n"
            f"Статус: {status}\n\n"
            "Демо и дата оплаты для администратора не важны — доступ всегда открыт.\n\n"
            "Команды администратора:\n"
            "• <code>/admin</code> — админ-панель\n"
            "• <code>/users</code> — пользователи\n"
            "• <code>/extend ID 30</code> — продлить доступ\n"
            "• <code>/block ID</code> — заблокировать\n"
            "• <code>/unblock ID</code> — разблокировать\n"
            "• <code>/paid ID сумма дни</code> — записать оплату\n"
            "• <code>/payments</code> — история оплат\n"
            "• <code>/backup_db</code> — скачать базу"
        )

    if lang == "uz":
        demo_line = (
            f"Demo tugash vaqti: <b>{_fmt_dt(row.get('trial_until'))}</b>\n"
            if row.get("trial_until")
            else "Demo do‘kon ulangandan keyin boshlanadi.\n"
        )
        access_note = (
            "Ulanish va sozlamalar saqlangan. To‘liq kirish uchun tarifni tanlang.\n\n"
            if level == "expired"
            else ""
        )
        return (
            "💎 <b>Mening obunam</b>\n\n"
            f"Telegram ID: <code>{telegram_id}</code>\n"
            f"Holat: {status}\n"
            f"{demo_line}"
            f"To‘langan muddat: <b>{_fmt_dt(row.get('subscription_until'))}</b>\n\n"
            f"{access_note}"
            "🎁 Bepul demoda: bugungi savdo, savdo xabarlari va kechagi hisobot.\n"
            "💎 To‘liq obunada: tanlangan ulanish usuli imkoniyatlari.\n"
            "Sharhlar va taymslotlar uchun to‘liq ulanishda API-kalitga "
            "qo‘shimcha ravishda xizmat menejeri ham kerak.\n\n"
            "Tariflar:\n"
            f"<b>{escape(SUBSCRIPTION_PLANS_TEXT_UZ)}</b>\n\n"
            "Tarif, chek va to‘lovlar tarixi: <b>☰ Yana → 💎 Obuna</b>\n"
            "Yordam: <b>☰ Yana → 🆘 Yordam</b>\n"
            "API-kalitni almashtirish yoki ulanishni o‘chirish: "
            "<b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b>"
        )
    demo_line = (
        f"Демо до: <b>{_fmt_dt(row.get('trial_until'))}</b>\n"
        if row.get("trial_until")
        else "Демо начнётся после подключения магазина.\n"
    )
    access_note = (
        "Подключение и настройки сохранены. Для полного доступа выберите тариф.\n\n"
        if level == "expired"
        else ""
    )
    return (
        "💎 <b>Моя подписка</b>\n\n"
        f"Telegram ID: <code>{telegram_id}</code>\n"
        f"Статус: {status}\n"
        f"{demo_line}"
        f"Оплачено до: <b>{_fmt_dt(row.get('subscription_until'))}</b>\n\n"
        f"{access_note}"
        "🎁 В бесплатном демо: продажи за сегодня, уведомления о продажах и отчёт за вчера.\n"
        "💎 В полной подписке: функции выбранного способа подключения.\n"
        "Для отзывов и таймслотов в полном режиме к API-ключу дополнительно "
        "нужен служебный менеджер.\n\n"
        "Тарифы:\n"
        f"<b>{escape(SUBSCRIPTION_PLANS_TEXT)}</b>\n\n"
        "Тариф, чек и история оплат: <b>☰ Ещё → 💎 Подписка</b>\n"
        "Поддержка: <b>☰ Ещё → 🆘 Помощь</b>\n"
        "Заменить API-ключ или удалить подключение: "
        "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>"
    )

class ConnectStates(StatesGroup):
    waiting_for_token = State()
    waiting_for_shop_id = State()


class BarcodePrintStates(StatesGroup):
    waiting_for_items = State()


class PaymentStates(StatesGroup):
    waiting_for_receipt = State()


class ProductSettingsStates(StatesGroup):
    waiting_for_value = State()


class DailyReportStates(StatesGroup):
    waiting_for_date = State()


class ClaimProfileStates(StatesGroup):
    waiting_for_value = State()


class FboSlotStates(StatesGroup):
    waiting_for_date_range = State()
    waiting_for_time_range = State()


class ReviewReplyStates(StatesGroup):
    waiting_for_text = State()


class BroadcastStates(StatesGroup):
    waiting_for_ru = State()
    waiting_for_uz = State()


CLAIM_PROFILE_PROMPTS = {
    "full_name": (
        "Введите Ф.И.О. продавца или руководителя.",
        "Sotuvchi yoki rahbar F.I.Sh. ni kiriting.",
    ),
    "company": (
        "Введите название ИП или организации.",
        "YaTT yoki tashkilot nomini kiriting.",
    ),
    "tax_id": (
        "Введите ПИНФЛ (14 цифр) или ИНН (9 цифр).",
        "JShShIR (14 raqam) yoki STIR (9 raqam) kiriting.",
    ),
    "bank_account": (
        "Введите расчётный счёт (обычно 20 цифр).",
        "Hisob raqamini kiriting (odatda 20 raqam).",
    ),
    "mfo": (
        "Введите МФО банка — 5 цифр.",
        "Bank MFO kodini kiriting — 5 raqam.",
    ),
}


def _claim_profile_input_menu(lang: str) -> ReplyKeyboardMarkup:
    return CLAIM_PROFILE_INPUT_MENU_UZ if normalize_lang(lang) == "uz" else CLAIM_PROFILE_INPUT_MENU_RU


def _claim_profile_prompt(field: str, lang: str, current: str = "") -> str:
    prompt_ru, prompt_uz = CLAIM_PROFILE_PROMPTS[field]
    prompt = prompt_uz if normalize_lang(lang) == "uz" else prompt_ru
    if current:
        current_text = current
        if field == "bank_account" and len(current_text) > 8:
            current_text = current_text[:4] + "…" + current_text[-4:]
        prompt += (
            f"\nHozirgi qiymat: <code>{escape(current_text)}</code>\n"
            "O‘zgartirmaslik uchun bitta nuqta yuboring: <code>.</code>"
            if normalize_lang(lang) == "uz"
            else f"\nСейчас: <code>{escape(current_text)}</code>\n"
            "Чтобы оставить без изменений, отправьте одну точку: <code>.</code>"
        )
    return prompt


def _validate_claim_profile_value(
    field: str,
    value: str,
    *,
    lang: str,
) -> tuple[str | None, str | None]:
    text = " ".join(str(value or "").split()).strip()
    uz = normalize_lang(lang) == "uz"
    if field in {"full_name", "company"}:
        minimum = 3 if field == "full_name" else 2
        if len(text) < minimum or len(text) > 160:
            return None, (
                "Qiymat juda qisqa yoki juda uzun. Iltimos, to‘liq yozing."
                if uz
                else "Значение слишком короткое или длинное. Напишите полностью."
            )
        return text, None
    digits = "".join(character for character in text if character.isdigit())
    if any(not (character.isdigit() or character in " -") for character in text):
        return None, (
            "Bu maydonda faqat raqamlar bo‘lishi kerak."
            if uz
            else "В этом поле должны быть только цифры."
        )
    if field == "tax_id" and len(digits) not in {9, 14}:
        return None, (
            "STIR 9 raqam, JShShIR 14 raqam bo‘lishi kerak."
            if uz
            else "ИНН должен содержать 9 цифр, ПИНФЛ — 14 цифр."
        )
    if field == "bank_account" and not 16 <= len(digits) <= 24:
        return None, (
            "Hisob raqamida 16 dan 24 gacha raqam bo‘lishi kerak."
            if uz
            else "В расчётном счёте должно быть от 16 до 24 цифр."
        )
    if field == "mfo" and len(digits) != 5:
        return None, (
            "MFO 5 raqamdan iborat bo‘lishi kerak."
            if uz
            else "МФО должен содержать ровно 5 цифр."
        )
    return digits, None


async def start_claim_profile_flow(
    message: Message,
    state: FSMContext,
    *,
    return_to_claims: bool = False,
) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    profile = get_claim_profile(telegram_id)
    await state.set_state(ClaimProfileStates.waiting_for_value)
    await state.set_data(
        {
            "claim_profile_index": 0,
            "claim_profile": profile,
            "claim_return_to_claims": bool(return_to_claims),
        }
    )
    status = (
        "✅ Ma’lumotlar saqlangan. Ularni yangilashingiz mumkin."
        if lang == "uz" and claim_profile_complete(profile)
        else "🧾 Ma’lumotlarni bir marta kiriting. Keyingi pretenziyalar avtomatik to‘ldiriladi."
        if lang == "uz"
        else "✅ Реквизиты уже сохранены. Сейчас их можно обновить."
        if claim_profile_complete(profile)
        else "🧾 Заполните реквизиты один раз. Следующие претензии будут заполняться автоматически."
    )
    first_field = CLAIM_PROFILE_FIELDS[0]
    await answer_message(message, 
        status + "\n\n1/5. " + _claim_profile_prompt(first_field, lang, profile.get(first_field, "")),
        reply_markup=_claim_profile_input_menu(lang),
    )


@dp.message(Command("claim_profile", "claim_details"))
@dp.message(F.text.in_({"🧾 Данные для претензий", "🧾 Pretenziya ma’lumotlari"}))
async def claim_profile_start(message: Message, state: FSMContext) -> None:
    await start_claim_profile_flow(message, state)


@dp.message(ClaimProfileStates.waiting_for_value)
async def claim_profile_value(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    text = str(message.text or "").strip()
    if text in {"❌ Отмена", "❌ Bekor qilish", "/cancel"}:
        await state.clear()
        await answer_message(message, 
            "Bekor qilindi." if lang == "uz" else "Заполнение отменено.",
            reply_markup=settings_menu_for_message(message),
        )
        return

    data = await state.get_data()
    index = int(data.get("claim_profile_index") or 0)
    profile = dict(data.get("claim_profile") or {})
    field = CLAIM_PROFILE_FIELDS[index]
    if text == "." and str(profile.get(field) or "").strip():
        normalized = str(profile[field]).strip()
        error = None
    else:
        normalized, error = _validate_claim_profile_value(field, text, lang=lang)
    if error:
        await answer_message(message, 
            "⚠️ " + error + "\n\n" + _claim_profile_prompt(field, lang, profile.get(field, "")),
            reply_markup=_claim_profile_input_menu(lang),
        )
        return
    profile[field] = normalized or ""
    index += 1
    if index < len(CLAIM_PROFILE_FIELDS):
        await state.update_data(
            claim_profile_index=index,
            claim_profile=profile,
        )
        next_field = CLAIM_PROFILE_FIELDS[index]
        await answer_message(message, 
            f"{index + 1}/5. "
            + _claim_profile_prompt(next_field, lang, profile.get(next_field, "")),
            reply_markup=_claim_profile_input_menu(lang),
        )
        return

    return_to_claims = bool(data.get("claim_return_to_claims"))
    save_claim_profile(telegram_id, profile)
    await state.clear()
    await answer_message(message, 
        (
            "✅ Ma’lumotlar shifrlangan holda saqlandi. Endi pretenziyalar avtomatik to‘ldiriladi."
            if lang == "uz"
            else "✅ Реквизиты сохранены в зашифрованном виде. Теперь претензии заполняются автоматически."
        ),
        reply_markup=stock_menu_for_message(message) if return_to_claims else settings_menu_for_message(message),
    )
    if return_to_claims:
        await loss_claim_documents(message, state)


TRIAL_ALLOWED_COMMANDS = frozenset(
    {
        "start",
        "help",
        "menu",
        "cancel",
        "status",
        "connect_shop",
        "staff_connect",
        "addshop",
        "connect",
        "reconnect",
        "disconnect",
        "pinguzum",
        "shops",
        "setshop",
        "language",
        "lang",
        "til",
        "video",
        "api_video",
        "instruction",
        "api_token",
        "token_help",
        "how_token",
        "security",
        "privacy",
        "support",
        "subscribe",
        "my_payments",
        "my_subscription",
        "subscription",
        "today",
        "sales_today",
        "morning_report",
        "daily_report",
        "sales_notify_status",
        "sales_notify_mode",
        "sales_notifications",
    }
)

LIMITED_ALLOWED_COMMANDS = frozenset(
    {
        "start",
        "help",
        "menu",
        "cancel",
        "status",
        "connect_shop",
        "staff_connect",
        "addshop",
        "connect",
        "reconnect",
        "disconnect",
        "pinguzum",
        "shops",
        "setshop",
        "language",
        "lang",
        "til",
        "video",
        "api_video",
        "instruction",
        "api_token",
        "token_help",
        "how_token",
        "security",
        "privacy",
        "support",
        "subscribe",
        "my_payments",
        "my_subscription",
        "subscription",
    }
)

LIMITED_ALLOWED_BUTTONS = frozenset(
    {
        "💎 Полная версия",
        "💎 To‘liq versiya",
        "💎 Подписка",
        "💎 Obuna",
        "💎 Моя подписка",
        "💎 Mening obunam",
        "💳 Выбрать тариф",
        "💳 Tarifni tanlash",
        "⬅️ Настройки",
        "⬅️ Sozlamalar",
        "🏠 Главное",
        "🏠 Asosiy",
        "🏪 Магазины",
        "🏪 Do‘konlar",
        "🔐 Подключение Uzum",
        "🔐 Uzum ulanishi",
        "🔐 API и подключение",
        "🔐 API va ulanish",
        "🔌 Подключить",
        "🔌 Подключить магазин",
        "🔌 Ulash",
        "🔌 Do‘konni ulash",
        "🔌 Обновить API-ключ",
        "🔌 API-kalitni yangilash",
        "👤 Подключить все функции",
        "👤 Barcha imkoniyatlarni ulash",
        "🔒 Отзывы и таймслоты",
        "🔒 Sharhlar va taymslotlar",
        "🔒 Отзывы",
        "🔒 Sharhlar",
        "✅ Проверить подключение",
        "✅ Ulanishni tekshirish",
        "🎥 Видеоинструкция",
        "🎥 Как подключить",
        "🎥 API ulash videosi",
        "🎥 Qanday ulash kerak",
        "🌐 Язык",
        "🌐 Til",
        "ℹ️ Помощь",
        "ℹ️ Yordam",
        "❓ Помощь",
        "🔐 Безопасность",
        "🔐 Xavfsizlik",
        "❌ Отмена",
        "❌ Bekor qilish",
    }
)

TRIAL_ALLOWED_BUTTONS = LIMITED_ALLOWED_BUTTONS | frozenset(
    {
        "💰 Продажи",
        "💰 Savdo",
        "💰 Продажи сегодня",
        "💰 Bugungi savdo",
        "📊 Сегодня",
        "📊 Bugun",
        "🌙 Утренний отчёт",
        "🌙 Ertalabki hisobot",
        "🌙 Отчёт за вчера",
        "🌙 Kechagi hisobot",
        "💸 Уведомления о продажах",
        "💸 Savdo xabarlari",
        "🔒 Остальные возможности",
        "🔒 Boshqa imkoniyatlar",
        "⚙️ Настройки",
        "⚙️ Sozlamalar",
    }
)

TRIAL_ALLOWED_CALLBACK_PREFIXES = (
    "set_lang:",
    "shop_select:",
    "payplan:",
    "paycancel:",
    "salesmode:",
    "demo:",
    "conn:",
)

LIMITED_ALLOWED_CALLBACK_PREFIXES = (
    "set_lang:",
    "shop_select:",
    "payplan:",
    "paycancel:",
    "demo:",
    "conn:",
)


def demo_capabilities_markup(lang: str) -> InlineKeyboardMarkup:
    if normalize_lang(lang) == "uz":
        return InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="💎 To‘liq obuna", callback_data="demo:full")],
                [InlineKeyboardButton(text="💳 Tarifni tanlash", callback_data="demo:plans")],
                [InlineKeyboardButton(text="⬅️ Orqaga", callback_data="demo:back")],
            ]
        )
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="💎 Полная подписка", callback_data="demo:full")],
            [InlineKeyboardButton(text="💳 Выбрать тариф", callback_data="demo:plans")],
            [InlineKeyboardButton(text="⬅️ Назад", callback_data="demo:back")],
        ]
    )


def _locked_feature_description(event: Message | CallbackQuery, lang: str) -> str:
    source = ""
    if isinstance(event, Message):
        source = str(event.text or "")
    elif isinstance(event, CallbackQuery):
        source = str(event.data or "")
    source = source.lower()

    if any(value in source for value in ("прибыл", "profit", "foyda")):
        return (
            "🔒 <b>30 kunlik foyda</b>\nBot tushum, Uzum to‘lovi, tannarx, "
            "soliq, xarajat va yakuniy sof foydani alohida hisoblaydi."
            if lang == "uz"
            else "🔒 <b>Прибыль за 30 дней</b>\nБот отдельно рассчитает выручку, "
            "выплату Uzum, себестоимость, налог, расходы и итоговую чистую прибыль."
        )
    if any(value in source for value in ("склад", "остат", "stock", "ombor", "qoldiq")):
        return (
            "🔒 <b>Ombor va yetkazish prognozi</b>\nBot FBO/FBS qoldiqlarini, "
            "tugayotgan tovarlarni va qancha kunlik zaxira qolganini ko‘rsatadi."
            if lang == "uz"
            else "🔒 <b>Склад и прогноз поставки</b>\nБот покажет остатки FBO/FBS, "
            "заканчивающиеся товары и на сколько дней хватит запаса."
        )
    if any(value in source for value in ("потер", "брак", "claim", "loss", "defect", "yo‘q", "brak")):
        return (
            "🔒 <b>Yo‘qotish, brak va pretenziya</b>\nBot alohida reyestrlar "
            "tayyorlaydi va sotuvchi ma’lumotlari bilan PDF pretenziyani to‘ldiradi."
            if lang == "uz"
            else "🔒 <b>Потери, брак и претензии</b>\nБот сформирует отдельные реестры "
            "и заполнит PDF-претензию сохранёнными реквизитами продавца."
        )
    if any(value in source for value in ("excel", "pdf", "отч", "report", "hisobot")):
        return (
            "🔒 <b>PDF va Excel hisobotlar</b>\nBot savdo, foyda, ombor va "
            "muammolar bo‘yicha sodda, tayyor fayllarni yaratadi."
            if lang == "uz"
            else "🔒 <b>PDF и Excel</b>\nБот создаст простые готовые файлы по продажам, "
            "прибыли, складу и проблемным товарам."
        )
    if any(value in source for value in ("отмен", "возврат", "cancel", "return", "bekor", "qaytar")):
        return (
            "🔒 <b>Bekor qilish va qaytarishlar</b>\nBot ularni alohida ko‘rsatadi; "
            "bu bo‘lim hech qanday buyurtmani bekor qilmaydi."
            if lang == "uz"
            else "🔒 <b>Отмены и возвраты</b>\nБот покажет их отдельным отчётом; "
            "этот раздел сам ничего не отменяет."
        )
    return ""


def demo_capabilities_text(
    telegram_id: int,
    *,
    event: Message | CallbackQuery | None = None,
) -> str:
    lang = get_user_language(telegram_id)
    specific = _locked_feature_description(event, lang) if event is not None else ""
    if lang == "uz":
        details = (
            "✅ <b>Hozir ochiq</b>\n"
            "• bugungi savdo\n"
            "• savdo xabarlari\n"
            "• kechagi qisqa hisobot\n\n"
            "🔒 <b>To‘liq obunada ochiladi</b>\n"
            "• 7 va 30 kunlik savdo\n"
            "• foyda, xarajat va tannarx\n"
            "• qoldiq va yetkazish prognozi\n"
            "• bekor qilish va qaytarishlar\n"
            "• yo‘qotish, brak va tayyor pretenziyalar\n"
            "• PDF va Excel\n"
            "• avtomatik hisobotlar\n"
            "• bir nechta do‘kon bo‘yicha tahlil\n"
            "• veb-kabinet"
        )
    else:
        details = (
            "✅ <b>Доступно сейчас</b>\n"
            "• продажи за сегодня\n"
            "• уведомления о продажах\n"
            "• краткий отчёт за вчера\n\n"
            "🔒 <b>Откроется после оплаты</b>\n"
            "• продажи за 7 и 30 дней\n"
            "• прибыль, расходы и себестоимость\n"
            "• остатки и прогноз поставки\n"
            "• отмены и возвраты\n"
            "• потери, брак и готовые претензии\n"
            "• PDF и Excel\n"
            "• автоматические отчёты\n"
            "• аналитика по нескольким магазинам\n"
            "• веб-кабинет"
        )
    return "\n\n".join(
        part
        for part in (
            demo_status_banner(telegram_id, lang),
            specific,
            details,
        )
        if part
    )


async def send_trial_premium_locked(
    event: Message | CallbackQuery,
    telegram_id: int,
) -> None:
    """Show one clear comparison and, where possible, a feature explanation."""
    lang = get_user_language(telegram_id)
    text = demo_capabilities_text(telegram_id, event=event)
    alert = (
        "Bu funksiya to‘liq obunada mavjud"
        if lang == "uz"
        else "Эта функция доступна в полной подписке"
    )

    if isinstance(event, CallbackQuery):
        await event.answer(alert, show_alert=True)
        if event.message:
            await answer_message(event.message, text, reply_markup=demo_capabilities_markup(lang))
        return
    await answer_message(
        event,
        text,
        reply_markup=demo_capabilities_markup(lang),
    )


async def send_limited_access_screen(
    event: Message | CallbackQuery,
    telegram_id: int,
) -> None:
    lang = get_user_language(telegram_id)
    level = subscription_access_level(telegram_id)
    if level == "pending":
        text = (
            "🎁 <b>Bepul demo-kirish hali boshlanmadi</b>\n\n"
            "Uzum do‘konini ulang. Muvaffaqiyatli tekshiruvdan keyin 3 kunlik "
            "cheklangan demo avtomatik boshlanadi."
            if lang == "uz"
            else "🎁 <b>Бесплатный демо-доступ ещё не начался</b>\n\n"
            "Подключите магазин Uzum. После успешной проверки автоматически "
            "начнутся 3 дня ограниченного демо-доступа."
        )
        markup: Any = main_menu_for_user(telegram_id)
    elif level == "blocked":
        text = (
            "⛔ Kirish administrator tomonidan bloklangan. "
            "<b>☰ Yana → 🆘 Yordam</b> orqali yozing."
            if lang == "uz"
            else "⛔ Доступ заблокирован администратором. Напишите через "
            "<b>☰ Ещё → 🆘 Помощь</b>."
        )
        markup = main_menu_for_user(telegram_id)
    else:
        text = tr_user(telegram_id, "access_limited")
        markup = payment_plan_markup(lang, feedback=True)

    if isinstance(event, CallbackQuery):
        await event.answer(
            "Kirish cheklangan" if lang == "uz" else "Доступ ограничен",
            show_alert=True,
        )
        if event.message:
            await answer_message(event.message, text, reply_markup=markup)
        return
    await answer_message(event, text, reply_markup=markup)


class TrialFeatureMiddleware(BaseMiddleware):
    """Keep stale buttons from bypassing demo or expired-access limits."""

    async def __call__(self, handler: Any, event: Any, data: dict[str, Any]) -> Any:
        user = getattr(event, "from_user", None)
        if user is None:
            return await handler(event, data)
        telegram_id = int(user.id)
        level = subscription_access_level(telegram_id)
        if level in {"admin", "paid"}:
            return await handler(event, data)

        if isinstance(event, CallbackQuery):
            callback_data = str(event.data or "")
            allowed_prefixes = (
                TRIAL_ALLOWED_CALLBACK_PREFIXES
                if level == "trial"
                else LIMITED_ALLOWED_CALLBACK_PREFIXES
            )
            if callback_data.startswith(allowed_prefixes):
                return await handler(event, data)
            if level == "trial":
                await send_trial_premium_locked(event, telegram_id)
            else:
                await send_limited_access_screen(event, telegram_id)
            return None

        if not isinstance(event, Message):
            return await handler(event, data)

        state = data.get("state")
        current_state = await state.get_state() if state is not None else None
        text = str(event.text or "").strip()
        if current_state in {
            ConnectStates.waiting_for_token.state,
            ConnectStates.waiting_for_shop_id.state,
        } and not text.startswith("/"):
            return await handler(event, data)
        if current_state == PaymentStates.waiting_for_receipt.state and (
            bool(event.photo) or event.document is not None
        ):
            return await handler(event, data)

        if text.startswith("/"):
            command = text.split(maxsplit=1)[0].split("@", 1)[0].lstrip("/").lower()
            allowed_commands = (
                TRIAL_ALLOWED_COMMANDS
                if level == "trial"
                else LIMITED_ALLOWED_COMMANDS
            )
            if command in allowed_commands:
                return await handler(event, data)
        else:
            allowed_buttons = (
                TRIAL_ALLOWED_BUTTONS
                if level == "trial"
                else LIMITED_ALLOWED_BUTTONS
            )
            if text in allowed_buttons:
                return await handler(event, data)

        if level == "trial":
            await send_trial_premium_locked(event, telegram_id)
        else:
            await send_limited_access_screen(event, telegram_id)
        return None


_ACTIVE_USER_HANDLERS: set[int] = set()
_ACTIVE_USER_OPERATIONS: dict[int, str] = {}
_ACTIVE_USER_TASKS: dict[int, asyncio.Task[Any]] = {}


def _lightweight_navigation(event: Any) -> bool:
    if isinstance(event, CallbackQuery):
        return str(event.data or "") == "userop:cancel"
    if not isinstance(event, Message):
        return False
    text = str(event.text or "").strip()
    return text in {
        "🏠 Главное",
        "🏠 Основное меню",
        "🏠 Asosiy",
        "🏠 Asosiy menyu",
        "❌ Отмена",
        "❌ Bekor qilish",
    } or text.split(maxsplit=1)[0].lower() in {"/start", "/cancel"}


class UserConcurrencyMiddleware(BaseMiddleware):
    """Keep expensive requests bounded without silently discarding input."""

    async def __call__(self, handler: Any, event: Any, data: dict[str, Any]) -> Any:
        user = getattr(event, "from_user", None)
        if user is None:
            return await handler(event, data)
        telegram_id = int(user.id)
        overloaded = (
            telegram_id in _ACTIVE_USER_HANDLERS
            or len(_ACTIVE_USER_HANDLERS) >= MAX_CONCURRENT_USER_HANDLERS
        )
        if overloaded and _lightweight_navigation(event):
            return await handler(event, data)
        if overloaded and not _lightweight_navigation(event):
            if isinstance(event, CallbackQuery):
                try:
                    await event.answer(
                        "⏳ Дождитесь завершения предыдущего запроса",
                        show_alert=False,
                    )
                except Exception as suppressed_error:
                    logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
            elif isinstance(event, Message):
                lang = get_user_language(telegram_id)
                operation = _ACTIVE_USER_OPERATIONS.get(telegram_id)
                detail = (
                    f"\nТекущая операция: <b>{escape(operation)}</b>."
                    if operation and lang != "uz"
                    else f"\nJoriy amal: <b>{escape(operation)}</b>."
                    if operation
                    else ""
                )
                await answer_message(
                    event,
                    (
                        "⏳ <b>Oldingi so‘rov hali bajarilmoqda</b>"
                        f"{detail}\nNatija tayyor bo‘lganda shu chatga keladi. "
                        "Asosiy menyuga qaytish yoki bekor qilish mumkin."
                        if lang == "uz"
                        else "⏳ <b>Предыдущий запрос ещё выполняется</b>"
                        f"{detail}\nРезультат придёт в этот чат. Можно вернуться "
                        "в главное меню или отменить ввод."
                    ),
                    reply_markup=(
                        InlineKeyboardMarkup(
                            inline_keyboard=[
                                [
                                    InlineKeyboardButton(
                                        text=(
                                            "⛔ Amalni bekor qilish"
                                            if lang == "uz"
                                            else "⛔ Отменить операцию"
                                        ),
                                        callback_data="userop:cancel",
                                    )
                                ]
                            ]
                        )
                        if telegram_id in _ACTIVE_USER_TASKS
                        else main_menu_for_user(telegram_id)
                    ),
                )
            return None

        _ACTIVE_USER_HANDLERS.add(telegram_id)
        operation = getattr(handler, "__name__", "request").replace("_", " ")
        _ACTIVE_USER_OPERATIONS[telegram_id] = operation[:80]
        current_task = asyncio.current_task()
        if current_task is not None:
            _ACTIVE_USER_TASKS[telegram_id] = current_task
        started_at = time.monotonic()
        operation_status = 200
        try:
            return await handler(event, data)
        except asyncio.CancelledError:
            operation_status = 499
            raise
        except Exception:
            operation_status = 500
            raise
        finally:
            _USER_OPERATION_METRICS.record(
                path=f"/handler/{operation}",
                status=operation_status,
                duration_ms=(time.monotonic() - started_at) * 1000,
                priority=0,
            )
            _ACTIVE_USER_HANDLERS.discard(telegram_id)
            _ACTIVE_USER_OPERATIONS.pop(telegram_id, None)
            if _ACTIVE_USER_TASKS.get(telegram_id) is current_task:
                _ACTIVE_USER_TASKS.pop(telegram_id, None)


dp.message.outer_middleware(UserConcurrencyMiddleware())
dp.callback_query.outer_middleware(UserConcurrencyMiddleware())
dp.message.outer_middleware(TrialFeatureMiddleware())
dp.callback_query.outer_middleware(TrialFeatureMiddleware())


@dp.callback_query(F.data == "userop:cancel")
async def cancel_active_user_operation(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    task = _ACTIVE_USER_TASKS.get(telegram_id)
    current_task = asyncio.current_task()
    if task is None or task.done() or task is current_task:
        await callback.answer(
            "Faol amal topilmadi"
            if get_user_language(telegram_id) == "uz"
            else "Активная операция уже завершена",
            show_alert=True,
        )
        return
    operation = _ACTIVE_USER_OPERATIONS.get(telegram_id, "")
    task.cancel()
    await callback.answer(
        "Bekor qilish so‘raldi"
        if get_user_language(telegram_id) == "uz"
        else "Отмена запрошена"
    )
    if callback.message:
        await answer_message(callback.message, 
            (
                "⛔ <b>Amal bekor qilindi</b>\n\n"
                "Vaqtinchalik fayllar o‘chirildi. Asosiy menyudan davom etishingiz mumkin."
                if get_user_language(telegram_id) == "uz"
                else "⛔ <b>Операция отменена</b>\n\n"
                f"{'Операция: ' + escape(operation) + '. ' if operation else ''}"
                "Временные файлы удалены. Можно продолжить из главного меню."
            ),
            reply_markup=main_menu_for_user(telegram_id),
        )


def get_tg_id(message: Message) -> int:
    if not message.from_user:
        raise RuntimeError("Unknown Telegram user")
    return message.from_user.id


def upsert_from_message(message: Message) -> int:
    user = message.from_user
    if not user:
        raise RuntimeError("Unknown Telegram user")
    db.upsert_user(user.id, user.username, user.first_name)
    # An incoming message is reliable proof that the user has unblocked the
    # bot. Resume background work only at that point, never on a timer.
    mark_telegram_delivery_active(user.id)
    return user.id


def get_uzum_for_user(telegram_id: int) -> UzumClient | None:
    encrypted = db.get_encrypted_token(telegram_id)
    if not encrypted:
        return None
    token = cipher.decrypt(encrypted)
    return UzumClient(
        token,
        UZUM_API_BASE_URL,
        language=get_user_language(telegram_id),
    )


def _shop_id_from_obj(shop: Any) -> int | None:
    if not isinstance(shop, dict):
        return None
    for key in ("id", "shopId", "shop_id", "storeId"):
        value = shop.get(key)
        if value is not None:
            try:
                return int(value)
            except Exception as suppressed_error:
                logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    return None


def _find_shop_in_list(shops: list[Any], shop_id: int) -> dict[str, Any] | None:
    for item in shops:
        if isinstance(item, dict) and _shop_id_from_obj(item) == int(shop_id):
            return item
    return None


def _fallback_shop_obj(shop_id: int) -> dict[str, Any]:
    return {
        "id": int(shop_id),
        "shopId": int(shop_id),
        "title": f"Магазин {int(shop_id)}",
        "name": f"Магазин {int(shop_id)}",
    }


def _shop_title_from_obj(shop: Any, shop_id: int) -> str:
    if isinstance(shop, dict):
        for key in ("title", "name", "shopTitle", "shopName"):
            value = str(shop.get(key) or "").strip()
            if value:
                return value[:250]
    return f"Магазин {int(shop_id)}"


def manager_connection_review_markup(request_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="✅ Подтвердить",
                    callback_data=f"mgrconn:approve:{int(request_id)}",
                ),
                InlineKeyboardButton(
                    text="❌ Отклонить",
                    callback_data=f"mgrconn:reject:{int(request_id)}",
                ),
            ]
        ]
    )


def _connection_admin_subscription_text(telegram_id: int) -> str:
    level = subscription_access_level(int(telegram_id))
    row = ensure_subscription(int(telegram_id))
    if level == "paid":
        return f"✅ Платная до {_fmt_dt(row.get('subscription_until'))}"
    if level == "trial":
        return f"🎁 Демо до {_fmt_dt(row.get('trial_until'))}"
    return {
        "admin": "👑 Администратор",
        "pending": "⏳ Демо ещё не запущено",
        "blocked": "🚫 Заблокирован",
        "expired": "⛔ Доступ закончился",
    }.get(level, str(level or "—"))


async def _notify_admins_connection_success(
    telegram_id: int,
    *,
    connection_kind: str,
    shops: Iterable[Any],
    default_shop_id: int | None,
    event_key: str,
    full_flow: bool = False,
) -> None:
    recipients = sorted(
        admin_id
        for admin_id in all_admin_ids()
        if has_admin_permission(admin_id, "connections.view")
    )
    if not recipients:
        logging.warning(
            "Connection succeeded but no connection admins are configured user=%s kind=%s",
            telegram_id,
            connection_kind,
        )
        return
    user = db.get_user(int(telegram_id))
    normalized_shops = []
    for shop in shops:
        shop_id = _shop_id_from_obj(shop)
        if shop_id is not None:
            normalized_shops.append(
                (shop_id, _shop_title_from_obj(shop, shop_id))
            )
    text = build_connection_admin_notice(
        connection_kind=connection_kind,
        telegram_id=int(telegram_id),
        first_name=str(user["first_name"] or "—") if user else "—",
        username=str(user["username"] or "") if user else "",
        shops=normalized_shops,
        default_shop_id=default_shop_id,
        subscription_text=_connection_admin_subscription_text(telegram_id),
        client_language=get_user_language(telegram_id),
        full_flow=full_flow,
    )
    for admin_id in recipients:
        try:
            await send_critical_client_message(
                admin_id,
                text,
                event_key=f"admin:{event_key}",
            )
        except Exception:
            logging.exception(
                "Failed to notify connection admin=%s user=%s kind=%s",
                admin_id,
                telegram_id,
                connection_kind,
            )


async def notify_admins_connection_success(
    telegram_id: int, *, connection_kind: str, shops: Iterable[Any],
    default_shop_id: int | None, event_key: str, full_flow: bool = False,
) -> None:
    try:
        await _notify_admins_connection_success(
            telegram_id, connection_kind=connection_kind, shops=shops,
            default_shop_id=default_shop_id, event_key=event_key,
            full_flow=full_flow,
        )
    except Exception:
        logging.exception(
            "Connection admin notification failed user=%s kind=%s",
            telegram_id,
            connection_kind,
        )


async def _cabinet_shop_visible(shop_id: int) -> dict[str, Any] | None:
    cabinet = get_fbo_cabinet_client()
    if cabinet is None:
        return None
    payload = await cabinet.get_shops()
    rows = _cabinet_shop_rows(payload)
    if not rows:
        rows = [
            item
            for item in extract_items(payload)
            if isinstance(item, dict)
        ]
    return _find_shop_in_list(rows, int(shop_id))


async def _verify_openapi_shop_access(
    client: UzumClient,
    shop_id: int,
) -> None:
    await client.get_products(int(shop_id), page=0, size=1)
    date_from, date_to = _days_range_ms(30)
    await _load_finance_orders(
        client,
        int(shop_id),
        date_from_ms=date_from,
        date_to_ms=date_to,
        max_pages=1,
        page_size=1,
    )


def _saved_user_token(telegram_id: int) -> str | None:
    try:
        encrypted = db.get_encrypted_token(int(telegram_id))
        if not encrypted:
            return None
        return str(cipher.decrypt(encrypted))
    except Exception:
        logging.exception(
            "Could not decrypt saved API token user=%s",
            telegram_id,
        )
        return None


def _upsert_connected_shop(
    telegram_id: int,
    shop_obj: dict[str, Any],
) -> None:
    shop_id = _shop_id_from_obj(shop_obj)
    if shop_id is None:
        raise ValueError("Shop ID is missing")
    title = _shop_title_from_obj(shop_obj, shop_id)
    updated_at = _dt_to_db(_utc_now()) or ""
    raw_json = json.dumps(shop_obj, ensure_ascii=False, default=str)
    with db.connect() as conn:
        existing = conn.execute(
            """
            SELECT 1
            FROM shops
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
        if existing is not None:
            conn.execute(
                """
                UPDATE shops
                SET title = ?, updated_at = ?
                WHERE telegram_id = ? AND shop_id = ?
                """,
                (
                    title,
                    updated_at,
                    int(telegram_id),
                    int(shop_id),
                ),
            )
        else:
            conn.execute(
                """
                INSERT INTO shops (
                    telegram_id, shop_id, title, raw_json, updated_at
                )
                VALUES (?, ?, ?, ?, ?)
                """,
                (
                    int(telegram_id),
                    int(shop_id),
                    title,
                    raw_json,
                    updated_at,
                ),
            )
        conn.execute(
            """
            UPDATE users
            SET default_shop_id = COALESCE(default_shop_id, ?),
                updated_at = ?
            WHERE telegram_id = ?
            """,
            (
                int(shop_id),
                updated_at,
                int(telegram_id),
            ),
        )
        conn.commit()


async def finalize_manager_connection(
    telegram_id: int,
    shop_id: int,
    *,
    verified_by: int,
) -> dict[str, Any]:
    """Open cabinet-only features for one API-connected, verified shop.

    Ordinary data always uses the seller's own OpenAPI key. The global,
    encrypted manager web-session is used only for reviews and time slots.
    This keeps tenants isolated and does not depend on a manager OpenAPI key,
    which Uzum does not allow an employee to create.
    """
    telegram_id = int(telegram_id)
    shop_id = int(shop_id)

    saved_token = _saved_user_token(telegram_id)
    if not saved_token:
        raise RuntimeError("personal_api_required")

    personal_client = UzumClient(
        saved_token,
        UZUM_API_BASE_URL,
        language=get_user_language(telegram_id),
    )
    try:
        await _verify_openapi_shop_access(personal_client, shop_id)
    except Exception as error:
        logging.warning(
            "Full connection API does not cover shop user=%s shop=%s error=%s",
            telegram_id,
            shop_id,
            str(error)[:300],
        )
        raise RuntimeError("existing_api_does_not_cover_manager_shop") from error

    cabinet_shop = await _cabinet_shop_visible(shop_id)
    if cabinet_shop is None:
        raise RuntimeError("manager_shop_not_visible")

    shop_obj = dict(cabinet_shop)
    shop_obj.setdefault("id", shop_id)
    shop_obj.setdefault("shopId", shop_id)
    shop_obj.setdefault("title", _shop_title_from_obj(cabinet_shop, shop_id))
    _upsert_connected_shop(telegram_id, shop_obj)
    _clear_verified_uzum_access(saved_token, [shop_obj])
    demo_activation = activate_demo_after_connection(
        telegram_id,
        saved_token,
        [shop_obj],
    )
    set_shop_connection_mode(
        telegram_id,
        shop_id,
        CONNECTION_MODE_MANAGER,
        verified_by=int(verified_by),
    )
    save_staff_shop_status(telegram_id, shop_id, "connected")
    try:
        db.set_default_shop_id(telegram_id, shop_id)
    except Exception as suppressed_error:
        logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    return {
        "telegram_id": telegram_id,
        "shop_id": shop_id,
        "shop_title": _shop_title_from_obj(shop_obj, shop_id),
        "demo": demo_activation,
        "base_access": "personal_api_plus_manager",
    }


async def connect_shop_by_staff(message: Message, shop_id_text: str, state: FSMContext | None = None) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    shop_id_text = (shop_id_text or "").strip()
    if not shop_id_text.isdigit():
        if lang == "uz":
            await answer_message(message, 
                "Shop ID faqat raqamlardan iborat bo‘lishi kerak.\nMasalan: <code>113982</code>",
                reply_markup=menu_for_message(message),
            )
        else:
            await answer_message(message, 
                "ID магазина должен состоять только из цифр.\nНапример: <code>113982</code>",
                reply_markup=menu_for_message(message),
            )
        return

    if subscription_access_level(telegram_id) == "blocked":
        await send_limited_access_screen(message, telegram_id)
        return

    if (
        not STAFF_CONNECT_ENABLED
        or not FBO_SERVICE_PHONE
        or get_fbo_cabinet_client() is None
    ):
        await answer_message(message, 
            (
                "⚠️ To‘liq API + menejer ulanishi hozircha serverda sozlanmagan.\n\n"
                "Hozircha API orqali ulanishni tanlang yoki administratorga yozing."
                if lang == "uz"
                else "⚠️ Полное подключение API + менеджер пока не настроено на сервере.\n\n"
                "Пока выберите подключение через API или напишите администратору."
            ),
            reply_markup=menu_for_message(message),
        )
        if state:
            await state.clear()
        return

    shop_id = int(shop_id_text)
    save_staff_shop_status(telegram_id, shop_id, "pending")

    try:
        saved_token = _saved_user_token(telegram_id)
        if not saved_token:
            raise RuntimeError("personal_api_required")

        candidate = UzumClient(
            saved_token,
            UZUM_API_BASE_URL,
            language=lang,
        )
        try:
            await _verify_openapi_shop_access(candidate, shop_id)
        except Exception as error:
            raise RuntimeError(
                "existing_api_does_not_cover_manager_shop"
            ) from error

        shop_obj = await _cabinet_shop_visible(shop_id)
        if shop_obj is None:
            raise RuntimeError("manager_shop_not_visible")

        request_row = save_manager_connection_request(
            telegram_id,
            shop_id,
            _shop_title_from_obj(shop_obj, shop_id),
        )
        if state:
            await state.clear()

        # Both independent ownership checks have already succeeded:
        # the seller's personal OpenAPI token covers this Shop ID and the
        # isolated service-manager session sees the same shop. Re-run them in
        # ``finalize_manager_connection`` immediately and grant the scoped
        # manager mode without an administrator becoming a runtime bottleneck.
        try:
            result = await finalize_manager_connection(
                telegram_id,
                shop_id,
                verified_by=0,
            )
        except Exception as error:
            update_manager_connection_request(
                int(request_row["id"]),
                "failed",
                reviewed_by=0,
                error=str(error),
            )
            raise

        if not update_manager_connection_request(
            int(request_row["id"]),
            "approved",
            reviewed_by=0,
        ):
            raise RuntimeError("manager_request_state_changed")

        access_control.audit(
            actor_id=0,
            action="connection.auto_approved",
            target_type="manager_connection_request",
            target_id=str(int(request_row["id"])),
            details={"telegram_id": telegram_id, "shop_id": shop_id},
        )
        logging.info(
            "Manager connection auto-approved request=%s user=%s shop=%s",
            request_row.get("id"),
            telegram_id,
            shop_id,
        )
        await notify_admins_connection_success(
            telegram_id,
            connection_kind="manager_connected",
            shops=[{"id": shop_id, "title": result.get("shop_title")}],
            default_shop_id=shop_id,
            event_key=f"connection:manager:{int(request_row['id'])}",
        )

        demo_activation = dict(result.get("demo") or {})
        if lang == "uz":
            text_ok = (
                "✅ <b>To‘liq ulanish avtomatik tasdiqlandi</b>\n\n"
                f"Shop ID: <code>{shop_id}</code>\n"
                "Shaxsiy API-kalit va xizmat menejeri bir xil do‘konni "
                "ko‘rayotgani tekshirildi.\n\n"
                "Savdo, qoldiq va hisobotlar bilan birga sharhlar hamda "
                "taymslotlar ham ochildi."
            )
        else:
            text_ok = (
                "✅ <b>Полное подключение подтверждено автоматически</b>\n\n"
                f"Shop ID: <code>{shop_id}</code>\n"
                "Бот проверил, что личный API-ключ и служебный менеджер "
                "видят один и тот же магазин.\n\n"
                "Доступны продажи, остатки и отчёты, а также отзывы "
                "и таймслоты."
            )
        if demo_activation.get("status") == "active":
            text_ok += "\n\n" + demo_status_banner(telegram_id, lang)
        elif demo_activation.get("status") in {"already_used", "expired"}:
            text_ok += (
                "\n\n⛔ Demo qayta berilmaydi. "
                "<b>💳 Tarifni tanlash</b> tugmasini bosing."
                if lang == "uz"
                else "\n\n⛔ Демо повторно не выдаётся. "
                "Нажмите <b>💳 Выбрать тариф</b>."
            )
        await answer_message(
            message,
            text_ok,
            reply_markup=menu_for_message(message),
        )
        if demo_activation.get("started"):
            mark_trial_notice_sent(telegram_id, "connected")

    except Exception as e:
        save_staff_shop_status(telegram_id, shop_id, "no_access", str(e))
        raw = str(e)
        low = raw.lower()
        if "personal_api_required" in low:
            text = (
                "🔑 <b>Avval shaxsiy API-kalitingizni ulang</b>\n\n"
                "To‘liq ulanish ikki kirishdan iborat:\n"
                "1. Sizning API-kalitingiz — savdo, qoldiq, moliya va hisobotlar uchun.\n"
                "2. Xizmat menejeri — sharhlar va taymslotlar uchun.\n\n"
                "Uzum xodim-menejerga do‘kon API-kalitini yaratishga ruxsat "
                "bermaydi, shuning uchun bitta menejer sessiyasi API-kalitni "
                "almashtirmaydi."
                if lang == "uz"
                else "🔑 <b>Сначала подключите свой API-ключ</b>\n\n"
                "Полное подключение состоит из двух доступов:\n"
                "1. Ваш API-ключ — для продаж, остатков, финансов и отчётов.\n"
                "2. Служебный менеджер — для отзывов и таймслотов.\n\n"
                "Uzum не разрешает сотруднику-менеджеру создавать API-ключ "
                "магазина, поэтому одна менеджерская сессия не заменяет API."
            )
            await answer_message(message, 
                text,
                reply_markup=connection_choice_markup(lang),
            )
            return
        if "existing_api_does_not_cover_manager_shop" in low:
            text = (
                "⚠️ Bu Shop ID joriy API-kalitingizdagi do‘konlar orasida yo‘q.\n\n"
                "Do‘kon egasi akkauntida aynan shu do‘kon uchun API-kalit "
                "yarating yoki yangilang, botga ulang va keyin qayta urinib ko‘ring."
                if lang == "uz"
                else "⚠️ Этого Shop ID нет среди магазинов текущего API-ключа.\n\n"
                "Создайте или обновите API-ключ именно для этого магазина в "
                "аккаунте владельца, подключите его к боту и повторите попытку."
            )
            await answer_message(message, text, reply_markup=menu_for_message(message))
            return
        if (
            "manager_shop_not_visible" in low
            or "403" in raw
            or "rbac" in low
            or "forbidden" in low
            or "access" in low
        ):
            if lang == "uz":
                text = (
                    "⛔ <b>Do‘konga kirish topilmadi</b>\n\n"
                    "Xizmat raqami hali qo‘shilmagan yoki aynan shu do‘kon uchun "
                    "«Menejer» roli tanlanmagan.\n\n"
                    "1. Uzum Seller → Xodimlar bo‘limini tekshiring.\n"
                    f"2. <code>{escape(FBO_SERVICE_PHONE)}</code> raqamiga «Menejer» rolini bering.\n"
                    "3. Keyin Shop ID ni qayta yuboring."
                )
            else:
                text = (
                    "⛔ <b>Доступ к магазину не найден</b>\n\n"
                    "Служебный номер ещё не добавлен либо для этого магазина "
                    "выбрана не роль «Менеджер».\n\n"
                    "1. Проверьте, что сотрудник добавлен в Uzum Seller.\n"
                    f"2. Дайте номеру <code>{escape(FBO_SERVICE_PHONE)}</code> роль «Менеджер».\n"
                    "3. После этого отправьте Shop ID ещё раз."
                )
            await answer_message(message, text, reply_markup=menu_for_message(message))
            return
        if isinstance(e, sqlite3.Error):
            logging.exception(
                "Full connection storage failed user=%s shop=%s",
                telegram_id,
                shop_id,
            )
            text = (
                "⚠️ Ulanishni saqlab bo‘lmadi. Ma’lumotlaringiz va API-kalitingiz "
                "o‘zgarmadi. Administrator xatoni loglarda ko‘radi."
                if lang == "uz"
                else "⚠️ Не удалось сохранить полное подключение. Ваши данные "
                "и API-ключ не изменены. Администратор увидит ошибку в логах."
            )
            await answer_message(message, text, reply_markup=menu_for_message(message))
            return
        await send_api_error(message, e)


async def require_connection(message: Message) -> tuple[int, UzumClient, int] | None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return None
    client = get_uzum_for_user(telegram_id)
    shop_id = db.get_default_shop_id(telegram_id)

    if client is None:
        lang = get_user_language(telegram_id)
        if lang == "uz":
            text = (
                "🔌 <b>Avval do‘konni ulang</b>\n\n"
                "Pastdagi <b>🎥 Qanday ulash kerak</b> videosini ko‘ring, so‘ng "
                "<b>🔌 Do‘konni ulash</b> tugmasini bosing."
            )
        else:
            text = (
                "🔌 <b>Сначала подключите магазин</b>\n\n"
                "Посмотрите <b>🎥 Как подключить</b>, затем нажмите "
                "<b>🔌 Подключить магазин</b>."
            )
        await answer_message(message, text, reply_markup=menu_for_message(message))
        return None

    if shop_id is None:
        lang = get_user_language(telegram_id)
        await answer_message(message, 
            (
                "API-kalit ulangan, lekin faol do‘kon tanlanmagan.\n"
                "<b>⚙️ Sozlamalar → 🏪 Do‘konlar</b> bo‘limidan do‘konni tanlang."
                if lang == "uz"
                else "API-ключ подключён, но активный магазин не выбран.\n"
                "Откройте <b>⚙️ Настройки → 🏪 Магазины</b> и выберите магазин."
            ),
            reply_markup=menu_for_message(message),
        )
        return None

    return telegram_id, client, int(shop_id)


def manager_features_locked_text(lang: str) -> str:
    if normalize_lang(lang) == "uz":
        return (
            "🔒 <b>Sharhlar va taymslotlar mavjud emas</b>\n\n"
            "Bu do‘kon API orqali ulangan. API savdo, qoldiq, moliya, hisobot "
            "va xabarnomalarni beradi, lekin Uzum API’da sharhlar va "
            "taymslotlar yo‘q.\n\n"
            "To‘liq rejimda joriy API-kalit saqlanadi va unga xizmat menejeri "
            "qo‘shiladi. Pastdagi tugmani bosing."
        )
    return (
        "🔒 <b>Отзывы и таймслоты недоступны</b>\n\n"
        "Этот магазин подключён через API. Через него работают продажи, остатки, "
        "финансы, отчёты и уведомления, но Uzum не отдаёт через Seller API "
        "отзывы и таймслоты.\n\n"
        "В полном режиме текущий API-ключ сохраняется, а к нему добавляется "
        "служебный менеджер. Нажмите кнопку ниже."
    )


def manager_upgrade_markup(lang: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text=(
                        "🌟 To‘liq ulanish"
                        if normalize_lang(lang) == "uz"
                        else "🌟 Полное подключение"
                    ),
                    callback_data="conn:manager",
                )
            ]
        ]
    )


async def require_manager_features(
    message: Message,
    telegram_id: int,
    shop_id: int,
) -> bool:
    if manager_features_enabled_for_shop(telegram_id, shop_id):
        return True
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        manager_features_locked_text(lang),
        reply_markup=manager_upgrade_markup(lang),
    )
    return False


async def send_api_error(message: Message, error: Exception) -> None:
    telegram_id = int(message.from_user.id) if message.from_user else 0
    lang = get_user_language(telegram_id) if telegram_id else "ru"
    known = classify_client_error(error)
    if known is not None:
        title = known.title_uz if lang == "uz" else known.title_ru
        body = known.body_uz if lang == "uz" else known.body_ru
        user_text = f"⚠️ <b>{escape(title)}</b>\n\n{escape(body)}"
    else:
        incident = log_exception_with_id(
            logging.getLogger("sellerpro"),
            error,
            action="telegram_request",
            user_id=telegram_id,
        )
        if lang == "uz":
            user_text = (
                "⚠️ <b>So‘rovni bajarib bo‘lmadi</b>\n\n"
                "Hech qanday maxfiy ma’lumot ko‘rsatilmadi. Keyinroq qayta "
                f"urinib ko‘ring.\nXato ID: <code>{incident}</code>"
            )
        else:
            user_text = (
                "⚠️ <b>Не удалось выполнить запрос</b>\n\n"
                "Данные не потеряны, технические подробности скрыты. "
                f"Попробуйте позже.\nID ошибки: <code>{incident}</code>"
            )
    await answer_message(message, user_text, reply_markup=menu_for_message(message))


def client_error_summary(
    error: BaseException | Any,
    *,
    action: str,
    user_id: int | None = None,
    shop_id: int | None = None,
    lang: str = "ru",
) -> str:
    exception = (
        error
        if isinstance(error, BaseException)
        else RuntimeError(str(error or "unknown_error"))
    )
    known = classify_client_error(exception)
    if known is not None:
        return known.title_uz if normalize_lang(lang) == "uz" else known.title_ru
    incident = log_exception_with_id(
        logging.getLogger("sellerpro"),
        exception,
        action=action,
        user_id=user_id,
        shop_id=shop_id,
    )
    return (
        f"texnik xato, ID {incident}"
        if normalize_lang(lang) == "uz"
        else f"техническая ошибка, ID {incident}"
    )


def parse_args(text: str) -> str:
    text = (text or "").strip()
    # Аргументы берём только у настоящих slash-команд.
    # Если пользователь нажал русскую кнопку вроде "📦 Товары",
    # это не должно уходить в Uzum API как поисковый запрос или статус заказа.
    if not text.startswith("/"):
        return ""
    parts = text.split(maxsplit=1)
    return parts[1].strip() if len(parts) > 1 else ""


async def load_products(
    client: UzumClient,
    shop_id: int,
    *,
    search_query: str = "",
    max_pages: int = 20,
    page_size: int = 100,
    product_filter: str = "ALL",
) -> list[Any]:
    all_products: list[Any] = []
    for page in range(max_pages):
        data = await client.get_products(
            shop_id,
            search_query=search_query,
            page=page,
            size=page_size,
            product_filter=product_filter,
        )
        items = extract_items(data)
        if not items:
            break
        all_products.extend(items)
        total_products: int | None = None
        if isinstance(data, dict):
            raw_total = data.get("totalProductsAmount")
            try:
                if raw_total is not None:
                    total_products = max(0, int(raw_total))
            except (TypeError, ValueError):
                total_products = None
        if total_products is not None and total_products > 0:
            if len(all_products) >= total_products:
                break
        elif len(items) < page_size:
            break
    return all_products


async def load_cabinet_loss_products(
    cabinet: UzumCabinetClient,
    shop_id: int,
    *,
    max_pages: int,
    page_size: int = 100,
    product_filter: str = "ALL",
) -> list[Any]:
    """Load the product shape used by the authenticated seller cabinet."""

    all_products: list[Any] = []
    for page in range(max(1, int(max_pages))):
        data = await cabinet.get_loss_products_page(
            shop_id,
            page=page,
            size=page_size,
            product_filter=product_filter,
        )
        items = extract_items(data)
        if not items:
            break
        all_products.extend(items)
        total_products: int | None = None
        raw_total = data.get("totalProductsAmount") if isinstance(data, dict) else None
        try:
            if raw_total is not None:
                total_products = max(0, int(raw_total))
        except (TypeError, ValueError):
            total_products = None
        if total_products is not None and total_products > 0:
            if len(all_products) >= total_products:
                break
        elif len(items) < page_size:
            break
    return all_products


def _official_stock_number(raw: dict[str, Any], *names: str) -> float | None:
    """Read a numeric stock field without confusing it with another quantity.

    Uzum's current Product API exposes quantityActive (warehouse stock) and
    quantityFbs (seller warehouse) as separate values.  Older bot versions
    treated quantityActive as a combined total and then subtracted FBS from it,
    which could produce misleading FBO/total figures.
    """
    if not isinstance(raw, dict):
        return None
    lower_keys = {str(key).lower(): key for key in raw}
    for name in names:
        actual = name if name in raw else lower_keys.get(name.lower())
        if actual is None:
            continue
        value = _num_from_value(raw.get(actual))
        if value is not None:
            return value
    return None


def _stock_row_identity(row: dict[str, Any]) -> str:
    """Stable SKU identity used to prevent double counting API duplicates."""
    for field in ("sku_id", "barcode", "seller_item_code"):
        value = row.get(field)
        if value not in (None, "", 0, "0", "—"):
            return f"{field}:{str(value).strip().lower()}"
    return "fallback:" + "|".join(
        str(row.get(field) or "").strip().lower()
        for field in ("product_id", "sku_full_title", "sku_title", "product_title")
    )


def _normalize_current_stock_row(source: dict[str, Any]) -> dict[str, Any]:
    """Normalize one Product API row using the documented current fields."""
    row = dict(source)
    raw = row.get("raw") if isinstance(row.get("raw"), dict) else {}

    active = _official_stock_number(raw, "quantityActive")
    fbs = _official_stock_number(raw, "quantityFbs")
    if active is not None or fbs is not None:
        # Official Swagger descriptions:
        # quantityActive — active SKU units at the warehouse;
        # quantityFbs — units available under Fulfillment by Seller.
        fbo_units = max(0.0, float(active or 0.0))
        fbs_units = max(0.0, float(fbs or 0.0))
        row["active"] = fbo_units
        row["fbo"] = fbo_units
        row["fbs"] = fbs_units
        row["total"] = fbo_units + fbs_units
        row["stock_source"] = "quantityActive + quantityFbs"
    else:
        # Compatibility fallback for a different/older response shape.
        fbo_units = max(0.0, float(_num_from_value(row.get("fbo")) or 0.0))
        fbs_units = max(0.0, float(_num_from_value(row.get("fbs")) or 0.0))
        total = _num_from_value(row.get("total"))
        row["fbo"] = fbo_units
        row["fbs"] = fbs_units
        row["total"] = max(0.0, float(total)) if total is not None else fbo_units + fbs_units
        row["stock_source"] = "compatibility"

    # Uzum also exposes an official per-SKU average.  It is used only as a
    # fallback when a Finance API row cannot be matched to this SKU.
    row["avg_daily_sales_api"] = max(
        0.0,
        float(_official_stock_number(raw, "avgdsales", "avgDailySales") or 0.0),
    )
    row["avg_daily_active_api"] = max(
        0.0,
        float(_official_stock_number(raw, "avgdquantity", "avgDailyQuantity") or 0.0),
    )
    # Keep documented financial/catalog values distinct from sale price.
    if row.get("purchase_price") is None:
        row["purchase_price"] = _official_stock_number(raw, "purchasePrice")
    if not row.get("ikpu"):
        row["ikpu"] = raw.get("ikpu")
    if row.get("paid_storage_price_item") is None:
        row["paid_storage_price_item"] = _official_stock_number(raw, "paidStoragePriceItem")
    if row.get("paid_storage_amount") is None:
        row["paid_storage_amount"] = _official_stock_number(raw, "paidStorageAmount")
    row["paid_storage"] = bool(row.get("paid_storage") or raw.get("pstorage"))
    row["duplicate_count"] = max(1, int(row.get("duplicate_count") or 1))
    return dict(annotate_stock_availability(row))


def _normalize_current_stock_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Normalize and deduplicate current stock without summing repeated SKUs."""
    merged: dict[str, dict[str, Any]] = {}
    ordered_keys: list[str] = []
    quantity_fields = (
        "active",
        "fbo",
        "fbs",
        "total",
        "additional",
        "sold",
        "returned",
        "missing",
        "defected",
        "pending",
        "avg_daily_sales_api",
        "avg_daily_active_api",
    )
    descriptive_fields = (
        "product_id",
        "sku_id",
        "barcode",
        "seller_item_code",
        "product_title",
        "sku_title",
        "sku_full_title",
        "category",
        "price",
        "market_price",
        "purchase_price",
        "ikpu",
        "paid_storage_price_item",
        "paid_storage_amount",
        "paid_storage",
        "status",
        "product_status",
        "product_status_title",
        "product_status_description",
        "moderation_status",
        "moderation_status_title",
        "has_any_sku_blocked",
        "sku_blocked",
        "archived",
        "blocking_reason",
        "sku_block_reason_title",
        "sku_block_reason_message",
        "sku_block_reason_date",
    )
    restriction_fields = (
        "status",
        "product_status",
        "product_status_title",
        "product_status_description",
        "moderation_status",
        "moderation_status_title",
        "has_any_sku_blocked",
        "sku_blocked",
        "archived",
        "blocking_reason",
        "sku_block_reason_title",
        "sku_block_reason_message",
        "sku_block_reason_date",
    )

    for source in rows:
        row = _normalize_current_stock_row(source)
        key = _stock_row_identity(row)
        current = merged.get(key)
        if current is None:
            merged[key] = row
            ordered_keys.append(key)
            continue

        current["duplicate_count"] = int(current.get("duplicate_count") or 1) + 1
        # A repeated API row is the same SKU, not more physical stock.  Keep
        # the greatest observed counter instead of adding it twice.
        for field in quantity_fields:
            current_value = _num_from_value(current.get(field))
            row_value = _num_from_value(row.get(field))
            if row_value is not None and (current_value is None or row_value > current_value):
                current[field] = row_value
        for field in descriptive_fields:
            if current.get(field) in (None, "", "—") and row.get(field) not in (None, "", "—"):
                current[field] = row.get(field)

        # Duplicate catalogue rows can carry different status snapshots.  A
        # restrictive status must win so a stale active row never makes a
        # blocked SKU look sellable.
        if stock_availability_rank(row) > stock_availability_rank(current):
            for field in restriction_fields:
                if row.get(field) not in (None, "", "—"):
                    current[field] = row.get(field)

        # Rebuild total from the two documented live-stock components.
        if current.get("stock_source") == "quantityActive + quantityFbs":
            current["total"] = max(0.0, float(current.get("fbo") or 0.0)) + max(
                0.0, float(current.get("fbs") or 0.0)
            )
        annotate_stock_availability(current)

    result = [merged[key] for key in ordered_keys]
    duplicate_rows = sum(max(0, int(row.get("duplicate_count") or 1) - 1) for row in result)
    if duplicate_rows:
        logging.warning(
            "Stock normalization removed %s duplicate SKU rows (raw=%s unique=%s)",
            duplicate_rows,
            len(rows),
            len(result),
        )
    return result


async def load_sku_rows(
    client: UzumClient,
    shop_id: int,
    *,
    search_query: str = "",
    max_pages: int = 20,
) -> list[dict[str, Any]]:
    products = await load_products(
        client, shop_id, search_query=search_query, max_pages=max_pages, page_size=100
    )
    return _normalize_current_stock_rows(
        flatten_sku_rows(
            products,
            lang=getattr(client, "language", "ru"),
        )
    )


UZUM_SKU_FINANCE_CACHE_SECONDS = max(
    60,
    min(3600, int(os.getenv("UZUM_SKU_FINANCE_CACHE_SECONDS", "600") or "600")),
)
_UZUM_SKU_FINANCE_SYNCED_AT: dict[tuple[int, int], float] = {}
_UZUM_SKU_FINANCE_LOCKS: dict[tuple[int, int], tuple[Any, asyncio.Lock]] = {}


def _uzum_sku_finance_lock(key: tuple[int, int]) -> asyncio.Lock:
    loop = asyncio.get_running_loop()
    stored = _UZUM_SKU_FINANCE_LOCKS.get(key)
    if stored is None or stored[0] is not loop:
        lock = asyncio.Lock()
        _UZUM_SKU_FINANCE_LOCKS[key] = (loop, lock)
        return lock
    return stored[1]


def _uzum_sku_finance_status(
    telegram_id: int,
    shop_id: int,
    *,
    stale: bool = False,
) -> dict[str, Any]:
    rows = list_uzum_sku_financials(telegram_id, shop_id)
    with_cost = sum(1 for row in rows if float(row.get("purchase_price") or 0) > 0)
    with_ikpu = sum(1 for row in rows if str(row.get("ikpu") or "").strip())
    paid_storage = sum(1 for row in rows if int(row.get("paid_storage") or 0))
    fetched_values = [str(row.get("fetched_at") or "") for row in rows if row.get("fetched_at")]
    return {
        "total": len(rows),
        "with_cost": with_cost,
        "missing_cost": max(0, len(rows) - with_cost),
        "with_ikpu": with_ikpu,
        "missing_ikpu": max(0, len(rows) - with_ikpu),
        "paid_storage": paid_storage,
        "fetched_at": max(fetched_values) if fetched_values else None,
        "stale": bool(stale),
    }


def _replace_uzum_sku_financials(
    telegram_id: int,
    shop_id: int,
    stock_rows: list[dict[str, Any]],
) -> dict[str, Any]:
    records = build_stock_records(stock_rows)
    now_text = _dt_to_db(_utc_now()) or ""
    values = [
        (
            int(telegram_id),
            int(shop_id),
            str(record.get("sku_key") or ""),
            json.dumps(record.get("aliases") or [], ensure_ascii=False),
            str(record.get("sku_id") or ""),
            str(record.get("barcode") or ""),
            str(record.get("seller_item_code") or ""),
            str(record.get("sku_title") or ""),
            str(record.get("product_title") or ""),
            record.get("purchase_price"),
            str(record.get("ikpu") or ""),
            record.get("paid_storage_price_item"),
            record.get("paid_storage_amount"),
            1 if record.get("paid_storage") else 0,
            now_text,
        )
        for record in records
        if str(record.get("sku_key") or "")
    ]
    init_unit_economy_tables()
    with db.connect() as conn:
        conn.execute(
            "DELETE FROM uzum_sku_financials WHERE telegram_id = ? AND shop_id = ?",
            (int(telegram_id), int(shop_id)),
        )
        if values:
            conn.executemany(
                """
                INSERT INTO uzum_sku_financials (
                    telegram_id, shop_id, sku_key, aliases_json, sku_id,
                    barcode, seller_item_code, sku_title, product_title,
                    purchase_price, ikpu, paid_storage_price_item,
                    paid_storage_amount, paid_storage, fetched_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                values,
            )
        conn.commit()
    return _uzum_sku_finance_status(telegram_id, shop_id)


async def sync_uzum_sku_financials(
    client: UzumClient,
    telegram_id: int,
    shop_id: int,
    *,
    stock_rows: list[dict[str, Any]] | None = None,
    force: bool = False,
) -> dict[str, Any]:
    """Refresh purchase prices/catalog fields exclusively from Uzum.

    A temporary blank/error response never overwrites a non-empty cache.  This
    keeps reports stable during an Uzum outage while the UI marks cached data.
    """
    key = (int(telegram_id), int(shop_id))
    cached_rows = list_uzum_sku_financials(*key)
    last_sync = _UZUM_SKU_FINANCE_SYNCED_AT.get(key, 0.0)
    if not force and cached_rows and time.monotonic() - last_sync < UZUM_SKU_FINANCE_CACHE_SECONDS:
        return _uzum_sku_finance_status(*key)

    async with _uzum_sku_finance_lock(key):
        cached_rows = list_uzum_sku_financials(*key)
        last_sync = _UZUM_SKU_FINANCE_SYNCED_AT.get(key, 0.0)
        if not force and cached_rows and time.monotonic() - last_sync < UZUM_SKU_FINANCE_CACHE_SECONDS:
            return _uzum_sku_finance_status(*key)
        try:
            rows = stock_rows
            if rows is None:
                rows = await load_sku_rows(client, int(shop_id), max_pages=100)
            if not rows and cached_rows:
                logging.warning(
                    "Uzum SKU finance sync returned empty rows; keeping cache user=%s shop=%s",
                    telegram_id,
                    shop_id,
                )
                return _uzum_sku_finance_status(*key, stale=True)
            status = _replace_uzum_sku_financials(*key, list(rows or []))
            _UZUM_SKU_FINANCE_SYNCED_AT[key] = time.monotonic()
            logging.info(
                "Uzum SKU finance sync user=%s shop=%s sku=%s with_cost=%s missing=%s ikpu=%s",
                telegram_id,
                shop_id,
                status["total"],
                status["with_cost"],
                status["missing_cost"],
                status["with_ikpu"],
            )
            return status
        except Exception as error:
            if cached_rows:
                if _uzum_access_error_kind(error) or _is_uzum_rate_limit_error(error):
                    _log_watcher_api_failure(
                        "Uzum SKU finance sync",
                        error,
                        shop_id=shop_id,
                        telegram_ids=[telegram_id],
                    )
                else:
                    logging.exception(
                        "Uzum SKU finance sync failed; using cached data user=%s shop=%s",
                        telegram_id,
                        shop_id,
                    )
                return _uzum_sku_finance_status(*key, stale=True)
            raise


async def connect_token(
    message: Message, token: str, state: FSMContext | None = None
) -> None:
    telegram_id = upsert_from_message(message)
    had_api_connection = db.has_uzum_connection(telegram_id)
    state_data = await state.get_data() if state is not None else {}
    continue_full_connection = (
        str(state_data.get("connection_target") or "").strip().lower() == "full"
    )
    token = token.strip()
    if not token or len(token) < 20:
        lang = get_user_language(telegram_id)
        await answer_message(message, 
            (
                "Bu API-kalitga o‘xshamaydi. To‘liq kalitni bitta xabar qilib yuboring."
                if lang == "uz"
                else "Похоже, это не API-ключ. Отправьте полный ключ одним сообщением."
            ),
            reply_markup=CONNECT_INPUT_MENU_UZ if lang == "uz" else CONNECT_INPUT_MENU_RU,
        )
        return

    try:
        client = UzumClient(
            token,
            UZUM_API_BASE_URL,
            language=get_user_language(telegram_id),
        )
        data = await client.get_shops()
        shops = extract_items(data)
        if not shops:
            lang = get_user_language(telegram_id)
            await answer_message(message, 
                (
                    "Kalit qabul qilindi, lekin unga bog‘langan do‘kon topilmadi. "
                    "Kalit huquqlarini tekshiring yoki boshqa kalit yuboring."
                    if lang == "uz"
                    else "Ключ принят, но доступных магазинов не найдено. "
                    "Проверьте права ключа или отправьте другой ключ."
                ),
                reply_markup=CONNECT_INPUT_MENU_UZ if lang == "uz" else CONNECT_INPUT_MENU_RU,
            )
            return

        manager_shop_ids = set(manager_shop_ids_for_user(telegram_id))
        connected_shop_ids = set(_demo_shop_ids(shops))
        missing_manager_shops = sorted(manager_shop_ids - connected_shop_ids)
        if missing_manager_shops:
            lang = get_user_language(telegram_id)
            missing_text = ", ".join(str(value) for value in missing_manager_shops)
            await answer_message(message, 
                (
                    "⛔ Yangi API-kalit to‘liq rejim yoqilgan barcha do‘konlarni "
                    "qamramaydi.\n\n"
                    f"Yetishmayotgan Shop ID: <code>{escape(missing_text)}</code>\n\n"
                    "Kalit almashtirilmadi. Avval shu do‘konlarni yangi API-kalitga "
                    "qo‘shing yoki administratorga yozing."
                    if lang == "uz"
                    else "⛔ Новый API-ключ не охватывает все магазины, для которых "
                    "уже включён полный режим API + менеджер.\n\n"
                    f"Не хватает Shop ID: <code>{escape(missing_text)}</code>\n\n"
                    "Ключ не заменён. Сначала добавьте эти магазины к новому API-ключу "
                    "либо обратитесь к администратору."
                ),
                reply_markup=CONNECT_INPUT_MENU_UZ if lang == "uz" else CONNECT_INPUT_MENU_RU,
            )
            return

        encrypted = cipher.encrypt(token)
        default_shop_id = db.save_connection(telegram_id, encrypted, shops)
        ensure_api_connection_modes(telegram_id, shops)
        _clear_verified_uzum_access(token, shops)
        demo_activation = activate_demo_after_connection(
            telegram_id,
            token,
            shops,
        )
        track_product_event(
            telegram_id,
            "shop.api_connected",
            shop_id=default_shop_id,
            properties={
                "shop_count": len(shops),
                "demo_status": str(demo_activation.get("status") or ""),
                "demo_started": bool(demo_activation.get("started")),
            },
        )
        if demo_activation.get("started"):
            track_product_event(
                telegram_id,
                "trial.started",
                shop_id=default_shop_id,
            )

        # Remove the message containing the seller's API key as soon as the
        # verified encrypted connection is durable. Admin notifications must
        # never keep the plaintext key visible longer than necessary.
        try:
            await message.delete()
        except Exception as suppressed_error:
            logging.debug(
                "Best-effort operation skipped error=%s",
                type(suppressed_error).__name__,
            )

        await notify_admins_connection_success(
            telegram_id,
            connection_kind=(
                "api_updated" if had_api_connection else "api_connected"
            ),
            shops=shops,
            default_shop_id=default_shop_id,
            event_key=(
                f"connection:api:{telegram_id}:"
                f"{_demo_token_fingerprint(token)[:24]}"
            ),
            full_flow=continue_full_connection,
        )

        lang = get_user_language(telegram_id)
        if demo_activation["status"] == "active":
            demo_word = (
                "boshlandi"
                if demo_activation.get("started")
                else "davom etmoqda"
            )
            if lang == "uz":
                access_text = (
                    f"\n\n{demo_status_banner(telegram_id, lang)}\n"
                    f"Demo {demo_word}; tugash vaqti: "
                    f"<b>{_fmt_dt(demo_activation.get('trial_until'))}</b>\n\n"
                    "Hozir ochiq:\n"
                    "• 💰 bugungi savdo\n"
                    "• 💸 savdo xabarlari\n"
                    "• 🌙 kechagi hisobot"
                )
            else:
                demo_word = (
                    "запущен"
                    if demo_activation.get("started")
                    else "продолжается"
                )
                access_text = (
                    f"\n\n{demo_status_banner(telegram_id, lang)}\n"
                    f"Демо-доступ {demo_word}; закончится: "
                    f"<b>{_fmt_dt(demo_activation.get('trial_until'))}</b>\n\n"
                    "Сейчас открыты:\n"
                    "• 💰 продажи за сегодня\n"
                    "• 💸 уведомления о продажах\n"
                    "• 🌙 отчёт за вчера"
                )
        elif demo_activation["status"] in {"already_used", "expired"}:
            access_text = (
                "\n\n⛔ <b>Bepul demo-kirish qayta berilmaydi</b>\n"
                "Bu Telegram akkaunti, API-kalit yoki do‘kon uchun demo avval ishlatilgan. "
                "Ulanish va sozlamalar saqlandi; to‘liq kirish uchun tarifni tanlang."
                if lang == "uz"
                else "\n\n⛔ <b>Бесплатный демо-доступ повторно не выдаётся</b>\n"
                "Для этого Telegram-аккаунта, API-ключа или магазина демо уже использовалось. "
                "Подключение и настройки сохранены; для полного доступа выберите тариф."
            )
        else:
            access_text = (
                "\n\n✅ To‘liq obuna faol."
                if lang == "uz"
                else "\n\n✅ Полная подписка активна."
            )

        if lang == "uz" and continue_full_connection:
            text_ok = (
                "✅ <b>1/2-qadam tayyor — API-kalit ulandi</b>\n\n"
                f"Topilgan do‘konlar: <b>{len(shops)}</b>\n"
                "Faol do‘kon: "
                + (f"<code>{default_shop_id}</code>" if default_shop_id else "tanlanmagan")
                + access_text
                + "\n\nEndi 2-qadamda xizmat raqamini do‘konga menejer "
                "qilib qo‘shamiz. Shundan keyin sharhlar va taymslotlar ochiladi."
            )
        elif lang == "uz":
            text_ok = (
                "✅ <b>Do‘kon ulandi</b>\n\n"
                f"Topilgan do‘konlar: <b>{len(shops)}</b>\n"
                "Faol do‘kon: "
                + (f"<code>{default_shop_id}</code>" if default_shop_id else "tanlanmagan")
                + access_text
                + "\n\n🔑 Ulanish usuli: <b>API</b>\n"
                "✅ Savdo, qoldiq, moliya, hisobot va xabarnomalar ishlaydi.\n"
                "❌ Sharhlar va taymslotlar bu usulda mavjud emas.\n\n"
                "Ularni ham ochish uchun <b>🌟 To‘liq ulanish</b> "
                "tugmasidan foydalaning."
            )
        elif continue_full_connection:
            text_ok = (
                "✅ <b>Шаг 1 из 2 готов — API-ключ подключён</b>\n\n"
                f"Найдено магазинов: <b>{len(shops)}</b>\n"
                "Активный магазин: "
                + (f"<code>{default_shop_id}</code>" if default_shop_id else "не выбран")
                + access_text
                + "\n\nТеперь добавим служебный номер менеджером магазина. "
                "После проверки откроются отзывы и таймслоты."
            )
        else:
            text_ok = (
                "✅ <b>Магазин подключён</b>\n\n"
                f"Найдено магазинов: <b>{len(shops)}</b>\n"
                "Активный магазин: "
                + (f"<code>{default_shop_id}</code>" if default_shop_id else "не выбран")
                + access_text
                + "\n\n🔑 Способ подключения: <b>API</b>\n"
                "✅ Работают продажи, остатки, финансы, отчёты и уведомления.\n"
                "❌ Отзывы и таймслоты при этом способе недоступны.\n\n"
                "Чтобы открыть их, используйте кнопку "
                "<b>🌟 Полное подключение</b>."
            )
        await answer_message(message, text_ok, reply_markup=menu_for_message(message))
        if demo_activation.get("started"):
            mark_trial_notice_sent(telegram_id, "connected")
        elif demo_activation["status"] in {"already_used", "expired"}:
            mark_trial_notice_sent(telegram_id, "expired")
        if state:
            await state.clear()
        if continue_full_connection:
            await answer_message(message, 
                manager_connection_text(lang),
                reply_markup=manager_connection_markup(lang),
            )
    except Exception as e:
        await send_api_error(message, e)
        if state:
            lang = get_user_language(telegram_id)
            await answer_message(message, 
                "Boshqa kalit yuboring yoki bekor qiling."
                if lang == "uz"
                else "Отправьте другой ключ или отмените подключение.",
                reply_markup=CONNECT_INPUT_MENU_UZ if lang == "uz" else CONNECT_INPUT_MENU_RU,
            )


@dp.message(Command("language", "lang", "til"))
async def language_command(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        f"{tr(lang, 'language_title')}\n\n{tr(lang, 'language_body')}",
        reply_markup=language_markup(),
    )


@dp.message(F.text == "🌐 Язык")
@dp.message(F.text == "🌐 Til")
async def language_button(message: Message) -> None:
    await language_command(message)


@dp.callback_query(F.data.startswith("set_lang:"))
async def set_language_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = callback.from_user.id
    db.upsert_user(telegram_id, callback.from_user.username, callback.from_user.first_name)
    lang = normalize_lang((callback.data or "").split(":", 1)[-1])
    set_user_language(telegram_id, lang)
    track_product_event(
        telegram_id,
        "language.selected",
        properties={"language": lang},
    )
    await callback.answer("OK")
    if callback.message:
        await answer_message(callback.message, tr(lang, "language_set"), reply_markup=main_menu_for_user(telegram_id))


# ---------------------------------------------------------------------------
# Telegram ↔ Seller Assistant Web (встроенная интеграция)
# ---------------------------------------------------------------------------
def _web_row_value(row: Any, name: str, default: Any = None) -> Any:
    if row is None:
        return default
    if isinstance(row, dict):
        return row.get(name, default)
    try:
        return row[name]
    except Exception:
        return getattr(row, name, default)


def _web_iso(value: Any) -> str | None:
    if not value:
        return None
    if isinstance(value, datetime):
        dt = value
    else:
        try:
            dt = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        except (TypeError, ValueError):
            return str(value)
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc).isoformat()


def _web_subscription_payload(telegram_id: int) -> tuple[str, str | None]:
    try:
        subscription = get_subscription_row(telegram_id)
    except Exception:
        logging.exception("WEB_BRIDGE: не удалось прочитать подписку")
        subscription = None
    if not subscription:
        return "unknown", None

    blocked = bool(int(_web_row_value(subscription, "blocked", 0) or 0))
    paid_until = _dt_from_db(_web_row_value(subscription, "subscription_until"))
    trial_until = _dt_from_db(_web_row_value(subscription, "trial_until"))
    now = datetime.now(timezone.utc)
    if blocked:
        state = "blocked"
        until = max(
            (value for value in (paid_until, trial_until) if value is not None),
            default=None,
        )
    elif is_admin(telegram_id) or (paid_until and paid_until > now):
        state = "active"
        until = paid_until
    elif trial_until and trial_until > now:
        state = "trial"
        until = trial_until
    elif not trial_until and not paid_until:
        state = "pending"
        until = None
    else:
        state = "expired"
        until = max(
            (value for value in (paid_until, trial_until) if value is not None),
            default=None,
        )
    return state, _web_iso(until)


def _web_cost_rows(telegram_id: int, shop_id: int | None) -> list[dict[str, Any]]:
    if not shop_id:
        return []
    try:
        values = get_unit_cost_map(telegram_id, int(shop_id)) or {}
    except Exception:
        logging.exception("WEB_BRIDGE: не удалось прочитать себестоимость")
        return []

    rows: list[dict[str, Any]] = []
    if isinstance(values, dict):
        for sku, row in values.items():
            rows.append(
                {
                    "sku_id": str(sku),
                    "product_name": str(_web_row_value(row, "title", "") or ""),
                    "unit_cost": float(_web_row_value(row, "cost", 0) or 0),
                }
            )
            if len(rows) >= 3000:
                break
    return rows


def _web_payload_for(message: Message, *, sensitive: bool) -> dict[str, Any]:
    if not message.from_user:
        raise RuntimeError("Telegram не передал данные пользователя")

    telegram_id = int(message.from_user.id)
    db.upsert_user(telegram_id, message.from_user.username, message.from_user.first_name)
    try:
        user = db.get_user(telegram_id)
    except Exception:
        logging.exception("WEB_BRIDGE: не удалось прочитать пользователя")
        user = None

    locale = "uz" if get_user_language(telegram_id).lower().startswith("uz") else "ru"
    subscription_state, subscription_until = _web_subscription_payload(telegram_id)
    default_shop_id = _web_row_value(user, "default_shop_id")
    default_shop_id = int(default_shop_id) if str(default_shop_id or "").isdigit() else None

    payload: dict[str, Any] = {
        "telegram_id": telegram_id,
        "first_name": message.from_user.first_name or "",
        "last_name": message.from_user.last_name or "",
        "username": message.from_user.username or "",
        "locale": locale,
        "subscription_until": subscription_until,
        "subscription_state": subscription_state,
        "default_shop_id": default_shop_id,
        "iat": int(time.time()),
    }

    # `sensitive` is retained only for call-site compatibility. Seller API
    # keys, ciphertext and bulk cost data never leave the bot process.
    return payload


def _web_validate_settings() -> None:
    if not WEB_APP_URL:
        raise RuntimeError("добавьте WEB_APP_URL в переменные BotHost бота")
    parsed = urlparse(WEB_APP_URL)
    if (
        parsed.scheme != "https"
        or not parsed.hostname
        or parsed.username
        or parsed.password
        or parsed.query
        or parsed.fragment
        or parsed.path not in {"", "/"}
    ):
        raise RuntimeError(
            "WEB_APP_URL должен быть точным HTTPS-origin без пути, "
            "query, fragment или userinfo"
        )
    origin = f"https://{parsed.hostname}"
    if parsed.port and parsed.port != 443:
        origin += f":{parsed.port}"
    if origin not in WEB_ALLOWED_ORIGINS:
        raise RuntimeError("WEB_APP_URL отсутствует в WEB_ALLOWED_ORIGINS")
    if len(WEB_SYNC_SECRET) < 32:
        raise RuntimeError("WEB_SYNC_SECRET должен содержать не менее 32 символов")


def _web_signed_url(message: Message) -> str:
    _web_validate_settings()
    payload_data = _web_payload_for(message, sensitive=False)
    now = int(time.time())
    payload_data.update(
        {
            "iat": now,
            "exp": now + 60,
            "nonce": create_web_nonce(
                db.connect,
                telegram_id=int(payload_data["telegram_id"]),
                ttl_seconds=60,
            ),
        }
    )
    raw = json.dumps(
        payload_data,
        ensure_ascii=False,
        separators=(",", ":"),
    ).encode("utf-8")
    payload = base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")
    signature = hmac.new(
        WEB_SYNC_SECRET.encode("utf-8"),
        payload.encode("ascii"),
        hashlib.sha256,
    ).hexdigest()
    return f"{WEB_APP_URL}/auth/telegram/bridge?payload={payload}&sig={signature}"


def _web_sync_request(payload: dict[str, Any]) -> None:
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    signature = hmac.new(WEB_SYNC_SECRET.encode("utf-8"), raw, hashlib.sha256).hexdigest()
    request = urllib.request.Request(
        f"{WEB_APP_URL}/api/integrations/telegram/sync",
        data=raw,
        method="POST",
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json",
            "X-Seller-Signature": signature,
            "User-Agent": "uzum-seller-assistant-bot/builtin-web-bridge",
        },
    )
    try:
        with urllib.request.urlopen(request, timeout=WEB_SYNC_TIMEOUT_SECONDS) as response:
            response.read()
            if response.status >= 300:
                raise RuntimeError(f"сайт вернул HTTP {response.status}")
    except urllib.error.HTTPError as exc:
        exc.read(500)
        raise RuntimeError(f"сайт вернул HTTP {exc.code}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"сайт недоступен: {exc.reason}") from exc


async def sync_to_web_cabinet(message: Message) -> None:
    _web_validate_settings()
    # Only identity, subscription and selected Shop ID are synchronized.
    await asyncio.to_thread(_web_sync_request, _web_payload_for(message, sensitive=True))


def web_cabinet_markup(message: Message) -> InlineKeyboardMarkup:
    locale = _web_payload_for(message, sensitive=False).get("locale")
    label = "🌐 Veb-kabinetni ochish" if locale == "uz" else "🌐 Открыть веб-кабинет"
    # URL-кнопка надёжнее WebApp-кнопки: не требует предварительной настройки
    # домена через BotFather, но всё равно выполняет безопасный вход через Telegram.
    return InlineKeyboardMarkup(
        inline_keyboard=[[InlineKeyboardButton(text=label, url=_web_signed_url(message))]]
    )


@dp.message(Command("site", "web", "cabinet"))
async def open_web_cabinet_command(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_premium_subscription(message, telegram_id):
        return
    locale = get_user_language(telegram_id)
    try:
        # Передаём только несекретный профиль, подписку и выбранный Shop ID.
        await sync_to_web_cabinet(message)
        markup = web_cabinet_markup(message)
    except Exception as exc:
        incident = log_exception_with_id(
            logging.getLogger("sellerpro"),
            exc,
            action="web_bridge",
            user_id=telegram_id,
        )
        if locale == "uz":
            await answer_message(message, 
                "⚠️ Veb-kabinet hozircha mavjud emas.\n"
                f"Xato ID: <code>{incident}</code>"
            )
        else:
            await answer_message(message, 
                "⚠️ Веб-кабинет пока недоступен.\n"
                f"ID ошибки: <code>{incident}</code>"
            )
        return

    if locale == "uz":
        text = (
            "🌐 <b>Seller Assistant veb-kabineti</b>\n\n"
            "Bot va sayt bitta akkauntda ishlaydi. Til, obuna va tanlangan "
            "do‘kon sinxronlandi. API-kalit saytga berilmaydi."
        )
    else:
        text = (
            "🌐 <b>Веб-кабинет Seller Assistant</b>\n\n"
            "Бот и сайт работают под одним аккаунтом. Язык, подписка и выбранный "
            "магазин синхронизированы. API-ключ никогда не передаётся сайту."
        )
    await answer_message(message, text, reply_markup=markup)


@dp.message(F.text.in_({"🌐 Веб-кабинет", "🌐 Открыть сайт", "🌐 Veb-kabinet"}))
async def open_web_cabinet_button(message: Message) -> None:
    await open_web_cabinet_command(message)


@dp.message(Command("start", "help"))
async def start(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    ensure_subscription(telegram_id)
    track_product_event(telegram_id, "bot.started")
    lang = get_user_language(telegram_id)
    is_connected = db.has_uzum_connection(telegram_id)
    demo_started_on_saved_connection = False
    if is_connected and subscription_access_level(telegram_id) == "pending":
        # Compatibility for a very old installation that already has a
        # verified saved connection but no subscription dates yet.
        try:
            encrypted = db.get_encrypted_token(telegram_id)
            saved_shops = [
                dict(row) if not isinstance(row, dict) else row
                for row in (db.list_shops(telegram_id) or [])
            ]
            default_shop_id = db.get_default_shop_id(telegram_id)
            if not saved_shops and default_shop_id is not None:
                saved_shops = [_fallback_shop_obj(int(default_shop_id))]
            if encrypted and saved_shops:
                activation = activate_demo_after_connection(
                    telegram_id,
                    cipher.decrypt(encrypted),
                    saved_shops,
                )
                demo_started_on_saved_connection = bool(activation.get("started"))
        except Exception:
            logging.exception(
                "Saved connection demo migration failed user=%s",
                telegram_id,
            )
    connected = "✅ подключён" if is_connected else "❌ не подключён"
    if lang == "uz":
        connected = "✅ ulangan" if is_connected else "❌ ulanmagan"
    sub_line = subscription_status_text(telegram_id)
    access_level = subscription_access_level(telegram_id)
    connection_mode = default_connection_mode(telegram_id) if is_connected else None
    manager_mode = connection_mode == CONNECTION_MODE_MANAGER

    if lang == "uz":
        if is_connected:
            if access_level == "trial":
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Do‘kon: {connected}\n\n"
                    f"{demo_status_banner(telegram_id, lang)}\n\n"
                    "Hozir ochiq:\n"
                    "💰 bugungi savdo\n💸 savdo xabarlari\n🌙 kechagi hisobot\n\n"
                    "Kerakli tugmani pastdan bosing 👇"
                )
            elif access_level in {"admin", "paid"}:
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Do‘kon: {connected}\n"
                    f"Ulanish: <b>{'To‘liq — API + menejer' if manager_mode else 'API — sharhlar va taymslotlarsiz'}</b>\n"
                    f"Kirish: {sub_line}\n\n"
                    "Bot savdo va muhim o‘zgarishlarni o‘zi yuboradi.\n\n"
                    "<b>Asosiy bo‘limlar:</b>\n"
                    "💰 Savdo · 📦 Ombor\n"
                    "📊 Hisobotlar · ☰ Yana\n\n"
                    + (
                        "Sharhlar va taymslotlar <b>☰ Yana</b> ichida."
                        if manager_mode
                        else "Sharhlar va taymslotlar <b>☰ Yana</b> ichida "
                        "qulflangan — to‘liq ulanish kerak."
                    )
                )
            else:
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Do‘kon: {connected}\nKirish: {sub_line}\n\n"
                    "Uzum ulanishi va barcha sozlamalar saqlangan. "
                    "To‘liq kirish uchun tarifni tanlang 👇"
                )
        else:
            text = (
                "👋 <b>Seller.pro.uz</b>\n\n"
                "Uzum do‘koningizni Telegram orqali nazorat qilish uchun yordamchi.\n\n"
                f"Do‘kon: {connected}\n"
                f"Kirish: {sub_line}\n\n"
                "<b>Boshlash juda oson:</b>\n"
                "1. <b>🔌 Do‘konni ulash</b> tugmasini bosing\n"
                "2. Oddiy API yoki to‘liq <b>API + menejer</b> usulini tanlang\n\n"
                + (
                    "Muvaffaqiyatli ulanishdan keyin 3 kunlik cheklangan bepul demo boshlanadi:\n"
                    "• bugungi savdo\n• savdo xabarlari\n• kechagi hisobot."
                    if access_level == "pending"
                    else "Bepul demo avval ishlatilgan. Ulanishdan keyin to‘liq kirish uchun tarifni tanlang."
                )
            )
    else:
        if is_connected:
            if access_level == "trial":
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Магазин: {connected}\n\n"
                    f"{demo_status_banner(telegram_id, lang)}\n\n"
                    "Сейчас открыты:\n"
                    "💰 продажи за сегодня\n💸 уведомления о продажах\n🌙 отчёт за вчера\n\n"
                    "Нажмите нужную кнопку внизу 👇"
                )
            elif access_level in {"admin", "paid"}:
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Магазин: {connected}\n"
                    f"Подключение: <b>{'полное — API + менеджер' if manager_mode else 'API — без отзывов и таймслотов'}</b>\n"
                    f"Доступ: {sub_line}\n\n"
                    "Бот сам присылает продажи и важные изменения.\n\n"
                    "<b>Основные разделы:</b>\n"
                    "💰 Продажи · 📦 Склад\n"
                    "📊 Отчёты · ☰ Ещё\n\n"
                    + (
                        "Отзывы и таймслоты находятся внутри <b>☰ Ещё</b>."
                        if manager_mode
                        else "Отзывы и таймслоты внутри <b>☰ Ещё</b> "
                        "показаны закрытыми — требуется полное подключение."
                    )
                )
            else:
                text = (
                    "👋 <b>Seller.pro.uz</b>\n\n"
                    f"Магазин: {connected}\nДоступ: {sub_line}\n\n"
                    "Подключение Uzum и все настройки сохранены. "
                    "Для полного доступа выберите тариф 👇"
                )
        else:
            text = (
                "👋 <b>Seller.pro.uz</b>\n\n"
                "Помощник для контроля магазина Uzum прямо в Telegram.\n\n"
                f"Магазин: {connected}\n"
                f"Доступ: {sub_line}\n\n"
                "<b>Начать очень просто:</b>\n"
                "1. Нажмите <b>🔌 Подключить магазин</b>\n"
                "2. Выберите обычный API или полный режим <b>API + менеджер</b>\n\n"
                + (
                    "После успешного подключения начнутся 3 дня ограниченного бесплатного демо:\n"
                    "• продажи за сегодня\n• уведомления о продажах\n• отчёт за вчера."
                    if access_level == "pending"
                    else "Бесплатное демо уже использовалось. После подключения выберите тариф для полного доступа."
                )
            )
    if is_connected and access_level in {"admin", "paid"}:
        text = _today_dashboard_text(telegram_id)
    await answer_message(message, text, reply_markup=menu_for_message(message))
    if demo_started_on_saved_connection:
        mark_trial_notice_sent(telegram_id, "connected")


@dp.message(Command("menu"))
async def menu(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    text = tr_user(telegram_id, "choose_section")
    if subscription_access_level(telegram_id) == "trial":
        text = demo_status_banner(telegram_id) + "\n\n" + text
    await answer_message(message, text, reply_markup=menu_for_message(message))


@dp.message(Command("cancel"))
@dp.message(F.text.in_({"❌ Отмена", "❌ Bekor qilish"}))
async def cancel(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    current_state = await state.get_state()
    if current_state == PaymentStates.waiting_for_receipt.state:
        data = await state.get_data()
        request_id = int(data.get("payment_request_id") or 0)
        if request_id:
            cancel_payment_request(request_id, telegram_id)
    await state.clear()
    await answer_message(message, tr_user(telegram_id, "cancelled"), reply_markup=menu_for_message(message))


@dp.message(Command("status"))
async def status(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    ensure_subscription(telegram_id)
    lang = get_user_language(telegram_id)
    user = db.get_user(telegram_id)
    shops = db.list_shops(telegram_id)
    connected = bool(user and user["uzum_token_encrypted"])
    default_shop_id = user["default_shop_id"] if user else None
    mode = get_shop_connection_mode(telegram_id, default_shop_id)
    manager_mode = mode == CONNECTION_MODE_MANAGER
    if lang == "uz":
        text = (
            "⚙️ <b>Holat</b>\n\n"
            f"Uzum: {'✅ ulangan' if connected else '❌ ulanmagan'}\n"
            f"Ulanish usuli: <b>{'To‘liq (API + menejer)' if manager_mode else ('API' if connected else '—')}</b>\n"
            f"Do‘konlar: {len(shops)}\n"
            f"Asosiy do‘kon: {f'<code>{default_shop_id}</code>' if default_shop_id else 'tanlanmagan'}\n"
            f"Sharhlar: {'✅ mavjud' if manager_mode else '❌ API usulida yo‘q'}\n"
            f"Taymslotlar: {'✅ mavjud' if manager_mode else '❌ API usulida yo‘q'}\n"
            f"Obuna: {subscription_status_text(telegram_id)}\n"
        )
    else:
        text = (
            "⚙️ <b>Статус</b>\n\n"
            f"Uzum: {'✅ подключён' if connected else '❌ не подключён'}\n"
            f"Способ: <b>{'полный (API + менеджер)' if manager_mode else ('API' if connected else '—')}</b>\n"
            f"Магазинов: {len(shops)}\n"
            f"Основной магазин: {f'<code>{default_shop_id}</code>' if default_shop_id else 'не выбран'}\n"
            f"Отзывы: {'✅ доступны' if manager_mode else '❌ недоступны через API'}\n"
            f"Таймслоты: {'✅ доступны' if manager_mode else '❌ недоступны через API'}\n"
            f"Подписка: {subscription_status_text(telegram_id)}\n"
        )
    await answer_message(message, text, reply_markup=menu_for_message(message))


def api_already_connected_text(lang: str) -> str:
    if lang == "uz":
        return (
            "✅ <b>Do‘kon allaqachon ulangan</b>\n\n"
            "Amaldagi API-kalit xavfsiz saqlangan.\n\n"
            "API orqali sharhlar va taymslotlar mavjud emas. Ularni ham ochish "
            "uchun <b>🌟 To‘liq ulanish</b> tugmasini bosing.\n\n"
            "Kalitni almashtirish: <b>⚙️ Sozlamalar → 🔐 Uzum ulanishi → "
            "🔌 API-kalitni yangilash</b>."
        )
    return (
        "✅ <b>Магазин уже подключён</b>\n\n"
        "Текущий API-ключ сохранён и продолжает работать.\n\n"
        "При подключении через API отзывы и таймслоты недоступны. Чтобы открыть "
        "их, нажмите <b>🌟 Полное подключение</b>.\n\n"
        "Заменить ключ: <b>⚙️ Настройки → 🔐 Подключение Uzum → "
        "🔌 Обновить API-ключ</b>."
    )


def connected_method_text(telegram_id: int, lang: str) -> str:
    shop_id = db.get_default_shop_id(int(telegram_id))
    if not manager_features_enabled_for_shop(int(telegram_id), shop_id):
        return api_already_connected_text(lang)
    if normalize_lang(lang) == "uz":
        return (
            "✅ <b>To‘liq ulanish faol: API + menejer</b>\n\n"
            "Sizda barcha imkoniyatlar ochiq: savdo, qoldiq, moliya, "
            "hisobotlar, xabarnomalar, sharhlar va taymslotlar.\n\n"
            "Boshqa do‘konni ulash uchun <b>🌟 To‘liq: API + menejer</b> "
            "usulini yana tanlashingiz mumkin."
        )
    return (
        "✅ <b>Полное подключение активно: API + менеджер</b>\n\n"
        "У вас открыт полный набор функций: продажи, остатки, финансы, "
        "отчёты, уведомления, отзывы и таймслоты.\n\n"
        "Чтобы подключить ещё один магазин, снова выберите "
        "<b>🌟 Полное: API + менеджер</b>."
    )


def connection_choice_text(lang: str) -> str:
    if normalize_lang(lang) == "uz":
        return (
            "🔌 <b>Ulanish usulini tanlang</b>\n\n"
            "<b>🔑 API orqali</b>\n"
            "✅ Savdo, qoldiq, moliya, hisobot va xabarnomalar\n"
            "❌ Sharhlar va taymslotlar bo‘lmaydi\n\n"
            "<b>🌟 To‘liq ulanish: API + menejer</b>\n"
            "✅ API usulidagi barcha funksiyalar\n"
            "✅ Yangi sharhlar, javob tayyorlash va tasdiqlab yuborish\n"
            "✅ Bo‘sh taymslotlarni izlash; avtomatik bronlash hozir o‘chiq\n\n"
            "To‘liq ulanishda 2 qadam bor:\n"
            "1. O‘zingizning API-kalitingizni botga ulaysiz.\n"
            "2. Seller.pro.uz xizmat raqamini tanlangan do‘konga «Menejer» "
            "qilib qo‘shasiz.\n\n"
            "Uzum xodim-menejerga do‘kon API-kalitini yaratishga ruxsat "
            "bermaydi. Shu sababli to‘liq rejimda ikkala kirish ham kerak.\n\n"
            "Parol, SMS-kod va shaxsiy sessiya tokenlarini botga yubormaysiz.\n\n"
            "ℹ️ Uzumdagi «Menejer» roli pul yechishdan tashqari do‘konni "
            "boshqarish huquqlarini beradi. Kirishni istalgan vaqtda "
            "«Xodimlar» bo‘limidan olib tashlashingiz mumkin.\n"
            '<a href="https://seller.uzum.uz/manual/11.employee/">'
            "Uzum xodim huquqlari bo‘yicha yo‘riqnomasi</a>"
        )
    return (
        "🔌 <b>Выберите способ подключения</b>\n\n"
        "<b>🔑 Через API</b>\n"
        "✅ Продажи, остатки, финансы, отчёты и уведомления\n"
        "❌ Отзывов и таймслотов не будет\n\n"
        "<b>🌟 Полное подключение: API + менеджер</b>\n"
        "✅ Всё, что доступно через API\n"
        "✅ Новые отзывы, подготовка ответа и публикация после подтверждения\n"
        "✅ Поиск свободного таймслота; автоматическая бронь сейчас выключена\n\n"
        "Полное подключение состоит из 2 шагов:\n"
        "1. Вы подключаете к боту свой API-ключ.\n"
        "2. Добавляете служебный номер Seller.pro.uz менеджером выбранного "
        "магазина.\n\n"
        "Uzum не разрешает сотруднику-менеджеру создавать API-ключ магазина, "
        "поэтому для полного режима нужны оба доступа.\n\n"
        "Пароль, SMS-код и личные токены сессии отправлять боту не нужно.\n\n"
        "ℹ️ Роль «Менеджер» в Uzum даёт права управления магазином, кроме "
        "вывода денег. Доступ можно в любой момент удалить в разделе «Сотрудники».\n"
        '<a href="https://seller.uzum.uz/manual/11.employee/">'
        "Инструкция Uzum о правах сотрудников</a>"
    )


def connection_choice_markup(lang: str) -> InlineKeyboardMarkup:
    uz = normalize_lang(lang) == "uz"
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🔑 API orqali" if uz else "🔑 Через API",
                    callback_data="conn:api",
                )
            ],
            [
                InlineKeyboardButton(
                    text=(
                        "🌟 To‘liq: API + menejer"
                        if uz
                        else "🌟 Полное: API + менеджер"
                    ),
                    callback_data="conn:manager",
                )
            ],
        ]
    )


def manager_connection_text(lang: str) -> str:
    phone = escape(FBO_SERVICE_PHONE or "не настроен")
    if normalize_lang(lang) == "uz":
        return (
            "🌟 <b>To‘liq ulanish · 2/2-qadam</b>\n\n"
            "✅ 1-qadam: shaxsiy API-kalit ulangan.\n\n"
            "1. Uzum Seller’da <b>Profil → Xodimlar → Xodim qo‘shish</b> "
            "bo‘limini oching.\n"
            f"2. Xizmat raqamini kiriting: <code>{phone}</code>\n"
            "3. <b>Menejer</b> rolini tanlang.\n"
            "4. Bot ishlashi kerak bo‘lgan do‘konni belgilang va saqlang.\n"
            "5. Pastdagi tasdiqlash tugmasini bosing.\n\n"
            "<b>Nimaga ruxsat berasiz</b>\n"
            "• bot yangi sharhlarni o‘qiydi va faqat siz tasdiqlagan javobni yuboradi;\n"
            "• bo‘sh taymslotlarni qidiradi; avtomatik bronlash hozir o‘chiq "
            "va faqat alohida xavfsiz pilotdan keyin yoqiladi;\n"
            "• texnik holat va tasdiqlangan amallar jurnali takrorlarni oldini "
            "olish va xavfsizlik uchun saqlanadi.\n\n"
            "Bot parol, SMS-kod yoki shaxsiy sessiyangizni olmaydi. To‘liq "
            "kirishni bot sozlamalarida o‘chirish mumkin — API ulanishi qoladi, "
            "sharhlarning mahalliy nusxasi o‘chiriladi. Uzumdagi huquqni ham "
            "butunlay bekor qilish uchun xizmat raqamini <b>Xodimlar</b> "
            "bo‘limidan olib tashlang.\n"
            '<a href="https://seller.uzum.uz/manual/11.employee/">'
            "Uzum xodim huquqlari bo‘yicha yo‘riqnomasi</a>\n\n"
            "Keyin bot Shop ID ni so‘raydi va ulanishni tekshiradi. "
            "Administrator tasdiqlamaguncha do‘kon ma’lumotlari ochilmaydi."
        )
    return (
        "🌟 <b>Полное подключение · шаг 2 из 2</b>\n\n"
        "✅ Шаг 1: личный API-ключ подключён.\n\n"
        "1. В Uzum Seller откройте <b>Профиль → Сотрудники → Добавить сотрудника</b>.\n"
        f"2. Укажите служебный номер: <code>{phone}</code>\n"
        "3. Выберите роль <b>Менеджер</b>.\n"
        "4. Отметьте магазин, с которым должен работать бот, и сохраните.\n"
        "5. Нажмите кнопку подтверждения ниже.\n\n"
        "<b>На что вы соглашаетесь</b>\n"
        "• бот читает новые отзывы и отправляет только подтверждённые вами ответы;\n"
        "• ищет свободные таймслоты; автоматическая бронь сейчас выключена "
        "и включается только после отдельного безопасного пилота;\n"
        "• технический статус и журнал подтверждённых действий хранятся для "
        "защиты от повторов и разбора инцидентов.\n\n"
        "Бот не получает пароль, SMS-код или вашу личную сессию. Полный доступ "
        "можно отключить в настройках бота: API останется подключённым, а "
        "локальная копия отзывов будет удалена. Чтобы полностью отозвать права "
        "в Uzum, удалите служебный номер в разделе <b>Сотрудники</b>.\n"
        '<a href="https://seller.uzum.uz/manual/11.employee/">'
        "Инструкция Uzum о правах сотрудников</a>\n\n"
        "Затем бот попросит Shop ID и проверит доступ. До подтверждения "
        "администратором данные магазина не открываются."
    )


def manager_connection_markup(lang: str) -> InlineKeyboardMarkup:
    uz = normalize_lang(lang) == "uz"
    rows: list[list[InlineKeyboardButton]] = []
    if FBO_SERVICE_PHONE and STAFF_CONNECT_ENABLED:
        rows.append(
            [
                InlineKeyboardButton(
                    text=(
                        "✅ Huquqlarni tushundim, menejer qo‘shildi"
                        if uz
                        else "✅ Права понятны, менеджер добавлен"
                    ),
                    callback_data="conn:manager_ready",
                )
            ]
        )
    rows.append(
        [
            InlineKeyboardButton(
                text="⬅️ Orqaga" if uz else "⬅️ Назад",
                callback_data="conn:back",
            )
        ]
    )
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def send_connection_choice(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        connection_choice_text(lang),
        reply_markup=connection_choice_markup(lang),
    )


@dp.message(Command("connect_shop", "staff_connect", "addshop"))
async def connect_shop_command(message: Message, state: FSMContext) -> None:
    await state.clear()
    await send_connection_choice(message)


@dp.message(F.text.in_({"🔌 Подключить", "🔌 Подключить магазин", "🔌 Ulash", "🔌 Do‘konni ulash"}))
async def connect_shop_button(message: Message, state: FSMContext) -> None:
    await connect_shop_command(message, state)


@dp.message(F.text.in_({
    "👤 Подключить все функции",
    "👤 Barcha imkoniyatlarni ulash",
    "🌟 Полное подключение",
    "🌟 To‘liq ulanish",
    "🔒 Отзывы и таймслоты",
    "🔒 Sharhlar va taymslotlar",
    "🔒 Отзывы",
    "🔒 Sharhlar",
}))
async def manager_connection_button(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    await state.clear()
    await answer_message(message, 
        connection_choice_text(lang),
        reply_markup=connection_choice_markup(lang),
    )


@dp.callback_query(F.data.startswith("conn:"))
async def connection_method_callback(
    callback: CallbackQuery,
    state: FSMContext,
) -> None:
    if not callback.from_user or not callback.message:
        return
    telegram_id = int(callback.from_user.id)
    lang = get_user_language(telegram_id)
    action = str(callback.data or "").split(":", 1)[-1]

    if action == "revoke_cancel":
        await callback.message.edit_text(
            (
                "Bekor qilindi. To‘liq kirish o‘zgarishsiz qoldi."
                if normalize_lang(lang) == "uz"
                else "Отменено. Полный доступ остался без изменений."
            )
        )
        await callback.answer()
        return

    if action == "revoke_confirm":
        shop_ids = revoke_manager_access_for_user(telegram_id)
        track_product_event(
            telegram_id,
            "manager_access.revoked",
            shop_id=shop_ids[0] if len(shop_ids) == 1 else None,
            properties={"shop_count": len(shop_ids)},
        )
        shops_text = ", ".join(str(value) for value in shop_ids)
        await state.clear()
        await callback.message.edit_text(
            (
                "✅ <b>To‘liq kirish o‘chirildi</b>\n\n"
                f"Do‘konlar: <code>{escape(shops_text or '—')}</code>\n"
                "API-kalit saqlandi: savdo, qoldiq, moliya va hisobotlar "
                "ishlashda davom etadi.\n\n"
                "Uzumdagi huquqni ham bekor qilish uchun xizmat raqamini "
                "<b>Profil → Xodimlar</b> bo‘limidan olib tashlang."
                if normalize_lang(lang) == "uz"
                else "✅ <b>Полный доступ отключён</b>\n\n"
                f"Магазины: <code>{escape(shops_text or '—')}</code>\n"
                "API-ключ сохранён: продажи, остатки, финансы и отчёты "
                "продолжат работать.\n\n"
                "Чтобы отозвать права и на стороне Uzum, удалите служебный "
                "номер в разделе <b>Профиль → Сотрудники</b>."
            )
        )
        await answer_message(callback.message, 
            (
                "Ulanish sozlamalari yangilandi."
                if normalize_lang(lang) == "uz"
                else "Настройки подключения обновлены."
            ),
            reply_markup=connection_menu_for_user(telegram_id),
        )
        await callback.answer()
        return

    if action == "back":
        await state.clear()
        await callback.message.edit_text(
            connection_choice_text(lang),
            reply_markup=connection_choice_markup(lang),
        )
        await callback.answer()
        return

    if action == "manager":
        track_product_event(
            telegram_id,
            "connection_method.selected",
            properties={"method": "full"},
        )
        await state.clear()
        if not _user_has_uzum_connection(telegram_id):
            await state.set_state(ConnectStates.waiting_for_token)
            await state.update_data(connection_target="full")
            text = (
                "🌟 <b>To‘liq ulanish · 1/2-qadam</b>\n\n"
                "Avval do‘kon egasi akkauntida yaratilgan shaxsiy API-kalitni "
                "yuboring.\n\n"
                "Bu kalit savdo, qoldiq, moliya, hisobot va xabarnomalar uchun "
                "ishlatiladi. Tekshiruvdan keyin bot avtomatik ravishda "
                "menejerni qo‘shish bo‘yicha 2-qadamni ko‘rsatadi.\n\n"
                "Kalitni olish bo‘yicha yo‘riqnoma: "
                "<b>⚙️ Sozlamalar → 🔐 Uzum ulanishi → 🔑 API-kalit yo‘riqnomasi</b>"
                if normalize_lang(lang) == "uz"
                else "🌟 <b>Полное подключение · шаг 1 из 2</b>\n\n"
                "Сначала отправьте личный API-ключ, созданный в аккаунте "
                "владельца магазина.\n\n"
                "Он нужен для продаж, остатков, финансов, отчётов и "
                "уведомлений. После проверки бот автоматически покажет шаг 2 — "
                "добавление менеджера.\n\n"
                "Инструкция по получению ключа: "
                "<b>⚙️ Настройки → 🔐 Подключение Uzum → 🔑 Инструкция API-ключа</b>"
            )
            await callback.message.edit_text(text)
            await callback.answer()
            return
        await callback.message.edit_text(
            manager_connection_text(lang),
            reply_markup=manager_connection_markup(lang),
        )
        await callback.answer()
        return

    if action == "manager_ready":
        if not _user_has_uzum_connection(telegram_id):
            await state.clear()
            await state.set_state(ConnectStates.waiting_for_token)
            await state.update_data(connection_target="full")
            await callback.message.edit_text(
                (
                    "🔑 Avval shaxsiy API-kalitingizni yuboring. Shundan keyin "
                    "to‘liq ulanishning menejer qismini tekshiramiz."
                    if normalize_lang(lang) == "uz"
                    else "🔑 Сначала отправьте свой API-ключ. После этого "
                    "проверим подключение служебного менеджера."
                )
            )
            await callback.answer()
            return
        if (
            not STAFF_CONNECT_ENABLED
            or not FBO_SERVICE_PHONE
            or get_fbo_cabinet_client() is None
        ):
            await callback.answer(
                (
                    "Menejer ulanishi serverda sozlanmagan"
                    if normalize_lang(lang) == "uz"
                    else "Полное подключение пока не настроено на сервере"
                ),
                show_alert=True,
            )
            return
        await state.set_state(ConnectStates.waiting_for_shop_id)
        text = (
            "🏪 <b>Shop ID ni yuboring</b>\n\n"
            "Faqat raqamni yuboring. Masalan: <code>113982</code>\n\n"
            "Shop ID Uzum Seller’da do‘kon nomi yonida ko‘rsatiladi."
            if normalize_lang(lang) == "uz"
            else "🏪 <b>Отправьте Shop ID</b>\n\n"
            "Пришлите только цифры. Например: <code>113982</code>\n\n"
            "Shop ID указан в Uzum Seller рядом с названием магазина."
        )
        await callback.message.edit_text(text)
        await callback.answer()
        return

    if action == "api":
        track_product_event(
            telegram_id,
            "connection_method.selected",
            properties={"method": "api"},
        )
        if _user_has_uzum_connection(telegram_id):
            await state.clear()
            await callback.message.edit_text(
                connected_method_text(telegram_id, lang),
                reply_markup=InlineKeyboardMarkup(
                    inline_keyboard=[
                        [
                            InlineKeyboardButton(
                                text=(
                                    "🌟 To‘liq ulanish"
                                    if normalize_lang(lang) == "uz"
                                    else "🌟 Полное подключение"
                                ),
                                callback_data="conn:manager",
                            )
                        ],
                        [
                            InlineKeyboardButton(
                                text="⬅️ Orqaga" if normalize_lang(lang) == "uz" else "⬅️ Назад",
                                callback_data="conn:back",
                            )
                        ],
                    ]
                ),
            )
            await callback.answer()
            return
        await state.clear()
        await state.set_state(ConnectStates.waiting_for_token)
        await state.update_data(connection_target="api")
        text = (
            "🔑 <b>API-kalit orqali ulanish</b>\n\n"
            "Uzum Seller kabinetidagi API-kalitni keyingi xabarda yuboring.\n\n"
            "✅ Savdo, qoldiq, moliya, hisobot va xabarnomalar ishlaydi.\n"
            "❌ Sharhlar va taymslotlar bu usulda bo‘lmaydi.\n\n"
            "Yo‘riqnoma: <b>⚙️ Sozlamalar → 🔐 Uzum ulanishi → "
            "🔑 API-kalit yo‘riqnomasi</b>"
            if normalize_lang(lang) == "uz"
            else "🔑 <b>Подключение через API</b>\n\n"
            "Отправьте следующим сообщением API-ключ из кабинета Uzum Seller.\n\n"
            "✅ Будут работать продажи, остатки, финансы, отчёты и уведомления.\n"
            "❌ Отзывы и таймслоты при этом способе недоступны.\n\n"
            "Инструкция: <b>⚙️ Настройки → 🔐 Подключение Uzum → "
            "🔑 Инструкция API-ключа</b>"
        )
        await callback.message.edit_text(text)
        await callback.answer()
        return

    await callback.answer("Неизвестное действие", show_alert=True)


@dp.message(F.text.in_({"🔌 Обновить API-ключ", "🔌 API-kalitni yangilash"}))
async def reconnect_shop_button(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    await state.clear()
    await state.set_state(ConnectStates.waiting_for_token)
    await state.update_data(connection_target="api")
    if lang == "uz":
        text = (
            "🔁 <b>API-kalitni yangilash</b>\n\n"
            "Yangi API-kalitni keyingi xabarda yuboring. Eski ulanish faqat yangi kalit "
            "muvaffaqiyatli tekshirilgandan keyin almashtiriladi."
        )
    else:
        text = (
            "🔁 <b>Обновление API-ключа</b>\n\n"
            "Отправьте новый API-ключ следующим сообщением. Старое подключение заменится "
            "только после успешной проверки нового ключа."
        )
    await answer_message(message, 
        text,
        reply_markup=CONNECT_INPUT_MENU_UZ if lang == "uz" else CONNECT_INPUT_MENU_RU,
    )


@dp.message(ConnectStates.waiting_for_shop_id, F.text.in_({"❌ Отмена", "❌ Bekor qilish"}))
@dp.message(ConnectStates.waiting_for_token, F.text.in_({"❌ Отмена", "❌ Bekor qilish"}))
async def cancel_connect_button(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    await state.clear()
    await answer_message(message, 
        "Bekor qilindi." if get_user_language(telegram_id) == "uz" else "Подключение отменено.",
        reply_markup=menu_for_message(message),
    )


@dp.message(ConnectStates.waiting_for_shop_id, F.text)
async def connect_waiting_shop_id(message: Message, state: FSMContext) -> None:
    await connect_shop_by_staff(message, message.text or "", state)


@dp.message(Command("connect", "reconnect"))
async def connect(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    raw_text = (message.text or "").strip()
    command = raw_text.split()[0].lower() if raw_text.startswith("/") else ""
    is_reconnect = command.startswith("/reconnect")
    token = parse_args(raw_text)

    # Безопасность: /connect не заменяет уже подключённый ключ.
    # Замена разрешена только через явную команду /reconnect или если пользователь сразу передал токен в /reconnect <token>.
    if db.has_uzum_connection(telegram_id) and not is_reconnect:
        await state.clear()
        await answer_message(message, 
            connected_method_text(telegram_id, lang),
            reply_markup=menu_for_message(message),
        )
        return

    if token:
        await state.clear()
        await state.update_data(connection_target="api")
        await connect_token(message, token, state)
        return

    if not is_reconnect:
        await state.clear()
        await send_connection_choice(message)
        return

    await state.clear()
    await state.set_state(ConnectStates.waiting_for_token)
    await state.update_data(connection_target="api")
    if lang == "uz":
        title = "🔁 <b>API-kalitni almashtirish</b>" if is_reconnect else "🔑 <b>API-kalitni ulash</b>"
        text_connect = (
            f"{title}\n\n"
            "Uzum Seller kabinetidan olingan API-kalitni keyingi xabarda yuboring.\n\n"
            "Kalit yo‘riqnomasi ulanish sozlamalarida mavjud.\n\n"
            "Muhim:\n"
            "• API-kalit kabinet paroli emas;\n"
            "• eski kalit faqat yangi kalit muvaffaqiyatli tekshirilgandan keyin almashtiriladi;\n"
            "• tekshiruvdan so‘ng bot kalit yuborilgan xabarni o‘chirishga harakat qiladi;\n"
            "• bekor qilish uchun pastdagi <b>❌ Bekor qilish</b> tugmasini bosing."
        )
    else:
        title = "🔁 <b>Замена API-ключа</b>" if is_reconnect else "🔑 <b>Подключение API-ключа</b>"
        text_connect = (
            f"{title}\n\n"
            "Отправьте следующим сообщением API-ключ из кабинета Uzum Seller.\n\n"
            "Инструкция по ключу доступна в настройках подключения.\n\n"
            "Важно:\n"
            "• API-ключ — это не пароль от кабинета;\n"
            "• старый ключ заменится только после успешной проверки нового;\n"
            "• после проверки бот постарается удалить сообщение с ключом;\n"
            "• для отмены нажмите кнопку <b>❌ Отмена</b> ниже."
        )
    await answer_message(message, text_connect, reply_markup=menu_for_message(message))


@dp.message(ConnectStates.waiting_for_token, F.text)
async def connect_waiting_token(message: Message, state: FSMContext) -> None:
    # Пока бот ждёт API-ключ, команды помощи не должны восприниматься как токен.
    # Иначе /video или /api_token попадают в проверку токена и пользователь видит ошибку.
    raw_text = (message.text or "").strip()
    command = raw_text.split()[0].lower() if raw_text.startswith("/") else ""

    if command in {"/video", "/api_video", "/instruction"}:
        await video_instruction(message)
        return

    if command in {"/api_token", "/token_help", "/how_token"}:
        await api_token_help(message)
        return

    if command == "/cancel":
        await cancel(message, state)
        return

    if command == "/menu":
        await state.clear()
        await menu(message)
        return

    if raw_text.startswith("/"):
        telegram_id = upsert_from_message(message)
        lang = get_user_language(telegram_id)
        if lang == "uz":
            await answer_message(message, 
                "Hozir bot API-kalitni kutyapti.\n\n"
                "API-kalitni yuboring yoki pastdagi <b>❌ Bekor qilish</b> "
                "tugmasini bosing. Yo‘riqnoma ulanish sozlamalarida mavjud.",
                reply_markup=menu_for_message(message),
            )
        else:
            await answer_message(message, 
                "Сейчас бот ждёт API-ключ.\n\n"
                "Отправьте API-ключ или нажмите кнопку <b>❌ Отмена</b> "
                "ниже. Инструкция доступна в настройках подключения.",
                reply_markup=menu_for_message(message),
            )
        return

    await connect_token(message, raw_text, state)


def disconnect_uzum_for_user(telegram_id: int) -> None:
    if hasattr(db, "disconnect_uzum"):
        db.disconnect_uzum(telegram_id)
    else:
        with db.connect() as conn:
            conn.execute(
                "UPDATE users SET uzum_token_encrypted = NULL, default_shop_id = NULL, updated_at = ? WHERE telegram_id = ?",
                (_dt_to_db(_utc_now()), int(telegram_id)),
            )
            try:
                conn.execute("DELETE FROM shops WHERE telegram_id = ?", (int(telegram_id),))
            except Exception as suppressed_error:
                logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
            conn.commit()
    init_connection_mode_tables()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            "DELETE FROM shop_connection_modes WHERE telegram_id = ?",
            (int(telegram_id),),
        )
        conn.execute(
            """
            UPDATE manager_connection_requests
            SET status = 'rejected', reviewed_at = ?, last_error = ?,
                updated_at = ?
            WHERE telegram_id = ? AND status = 'pending'
            """,
            (
                now_text,
                "connection_deleted_by_user",
                now_text,
                int(telegram_id),
            ),
        )
        conn.execute(
            """
            UPDATE fbo_slot_requests
            SET status = 'cancelled', cancelled_at = ?, next_check_at = NULL,
                last_error = 'connection_deleted_by_user', updated_at = ?
            WHERE telegram_id = ?
              AND status IN ('searching', 'checking', 'awaiting_confirmation',
                             'booking', 'verification_required', 'paused')
            """,
            (now_text, now_text, int(telegram_id)),
        )
        conn.commit()


def revoke_manager_access_for_user(telegram_id: int) -> list[int]:
    """Downgrade manager shops to API-only and erase manager-derived content."""

    shop_ids = manager_shop_ids_for_user(int(telegram_id))
    if not shop_ids:
        return []
    now_text = _dt_to_db(_utc_now()) or ""
    placeholders = ",".join("?" for _ in shop_ids)
    shop_params = (int(telegram_id), *shop_ids)
    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        conn.execute(
            """
            UPDATE shop_connection_modes
            SET mode = 'api', verified_at = NULL, verified_by = NULL,
                updated_at = ?
            WHERE telegram_id = ? AND mode = 'manager'
            """,
            (now_text, int(telegram_id)),
        )
        conn.execute(
            """
            UPDATE manager_connection_requests
            SET status = 'rejected', reviewed_at = ?, last_error = ?,
                updated_at = ?
            WHERE telegram_id = ? AND status = 'pending'
            """,
            (
                now_text,
                "manager_access_revoked_by_user",
                now_text,
                int(telegram_id),
            ),
        )
        conn.execute(
            f"""
            UPDATE fbo_slot_requests
            SET status = 'cancelled', cancelled_at = ?, next_check_at = NULL,
                last_error = 'manager_access_revoked_by_user', updated_at = ?
            WHERE telegram_id = ? AND shop_id IN ({placeholders})
              AND status IN ('searching', 'checking', 'awaiting_confirmation',
                             'booking', 'verification_required', 'paused')
            """,
            (now_text, now_text, *shop_params),
        )
        existing_tables = {
            str(row[0])
            for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            ).fetchall()
        }
        for table in (
            "cabinet_review_items",
            "cabinet_review_scopes",
            "review_reply_preferences",
            "review_reply_templates",
        ):
            if table in existing_tables:
                conn.execute(
                    f"""
                    DELETE FROM {table}
                    WHERE telegram_id = ? AND shop_id IN ({placeholders})
                    """,
                    shop_params,
                )
        conn.commit()
    access_control.audit(
        actor_id=int(telegram_id),
        action="manager_access.revoke_self",
        target_type="user",
        target_id=str(int(telegram_id)),
        details={"shop_ids": shop_ids, "api_connection_preserved": True},
    )
    return shop_ids


@dp.message(F.text.in_({"🔓 Отключить полный доступ", "🔓 To‘liq kirishni o‘chirish"}))
async def revoke_manager_access_button(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    shop_ids = manager_shop_ids_for_user(telegram_id)
    if not shop_ids:
        await answer_message(message, 
            (
                "To‘liq kirish faol emas."
                if lang == "uz"
                else "Полный доступ уже не активен."
            ),
            reply_markup=connection_menu_for_message(message),
        )
        return
    shops_text = ", ".join(str(value) for value in shop_ids)
    await answer_message(message, 
        (
            "🔓 <b>To‘liq kirishni o‘chirasizmi?</b>\n\n"
            f"Do‘konlar: <code>{escape(shops_text)}</code>\n"
            "• API-kalit va savdo hisobotlari ishlashda davom etadi;\n"
            "• sharh va taymslot funksiyalari o‘chadi;\n"
            "• kutilayotgan bronlar bekor qilinadi;\n"
            "• botdagi sharhlarning mahalliy nusxasi o‘chiriladi.\n\n"
            "Uzumdagi huquqni ham bekor qilish uchun xizmat raqamini "
            "<b>Profil → Xodimlar</b> bo‘limidan olib tashlang."
            if lang == "uz"
            else "🔓 <b>Отключить полный доступ?</b>\n\n"
            f"Магазины: <code>{escape(shops_text)}</code>\n"
            "• API-ключ и отчёты о продажах продолжат работать;\n"
            "• отзывы и таймслоты будут отключены;\n"
            "• незавершённые бронирования отменятся;\n"
            "• локальная копия отзывов в боте будет удалена.\n\n"
            "Чтобы отозвать права и на стороне Uzum, удалите служебный номер "
            "в разделе <b>Профиль → Сотрудники</b>."
        ),
        reply_markup=InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text=(
                            "🔓 Ha, o‘chirish"
                            if lang == "uz"
                            else "🔓 Да, отключить"
                        ),
                        callback_data="conn:revoke_confirm",
                    )
                ],
                [
                    InlineKeyboardButton(
                        text="❌ Bekor qilish" if lang == "uz" else "❌ Отмена",
                        callback_data="conn:revoke_cancel",
                    )
                ],
            ]
        ),
    )


@dp.message(Command("disconnect"))
async def disconnect(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    had_manager_access = bool(manager_shop_ids_for_user(telegram_id))
    lang = get_user_language(telegram_id)
    disconnect_uzum_for_user(telegram_id)
    await answer_message(message, 
        (
            "✅ Uzum ulanishi o‘chirildi.\n\n"
            + (
                "Muhim: xizmat raqamining Uzumdagi huquqini ham butunlay olib "
                "tashlash uchun <b>Profil → Xodimlar</b> bo‘limidan uni o‘chiring.\n\n"
                if had_manager_access
                else ""
            )
            + "Qayta ulash uchun <b>🔌 Uzum’ni ulash</b> tugmasini bosing."
            if lang == "uz"
            else "✅ Подключение Uzum удалено.\n\n"
            + (
                "Важно: чтобы полностью отозвать права служебного номера в Uzum, "
                "удалите его также в разделе <b>Профиль → Сотрудники</b>.\n\n"
                if had_manager_access
                else ""
            )
            + "Чтобы подключить заново, нажмите <b>🔌 Подключить Uzum</b>."
        ),
        reply_markup=menu_for_message(message),
    )


@dp.message(Command("pinguzum"))
async def ping_uzum(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(message, 
            "Сначала подключите Uzum в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=menu_for_message(message),
        )
        return
    try:
        data = await client.get_shops()
        shops = extract_items(data)
        await answer_message(message, 
            (
                f"✅ Uzum отвечает. Подтверждено магазинов: {len(shops)}"
                if get_user_language(telegram_id) == "ru"
                else f"✅ Uzum javob berdi. Tasdiqlangan do‘konlar: {len(shops)}"
            ),
            reply_markup=menu_for_message(message),
        )
    except Exception as e:
        await send_api_error(message, e)


def shop_selection_markup(
    shops_list: list[dict[str, Any]],
    current_shop_id: int | None,
    lang: str = "ru",
) -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = []
    for shop in shops_list[:30]:
        shop_id = _shop_id_from_obj(shop)
        if shop_id is None:
            continue

        name = ""
        for key in ("title", "name", "shopName", "storeName", "displayName"):
            value = shop.get(key)
            if value not in (None, ""):
                name = str(value).strip()
                break

        if not name:
            name = f"Do‘kon {shop_id}" if normalize_lang(lang) == "uz" else f"Магазин {shop_id}"

        name = name[:42]
        marker = "✅" if current_shop_id and int(current_shop_id) == int(shop_id) else "▫️"
        rows.append([
            InlineKeyboardButton(
                text=f"{marker} {name} · {shop_id}",
                callback_data=f"shop_select:{shop_id}",
            )
        ])

    return InlineKeyboardMarkup(inline_keyboard=rows)


@dp.callback_query(F.data.startswith("shop_select:"))
async def select_shop_callback(callback: CallbackQuery) -> None:
    import re
    user = callback.from_user
    if not user:
        await callback.answer("Не удалось определить пользователя", show_alert=True)
        return

    db.upsert_user(user.id, user.username, user.first_name)
    raw_shop_id = str(callback.data or "").split(":", 1)[-1]
    if not raw_shop_id.isdigit():
        await callback.answer("Некорректный магазин", show_alert=True)
        return

    shop_id = int(raw_shop_id)
    if not db.set_default_shop_id(user.id, shop_id):
        lang = get_user_language(user.id)
        error_text = (
            "Bu do‘kon topilmadi. Do‘konlar ro‘yxatini qayta oching."
            if lang == "uz"
            else "Этот магазин не найден. Откройте список магазинов заново."
        )
        await callback.answer(error_text, show_alert=True)
        return

    try:
        if callback.message and callback.message.reply_markup:
            new_rows: list[list[InlineKeyboardButton]] = []
            for row in callback.message.reply_markup.inline_keyboard:
                new_row: list[InlineKeyboardButton] = []
                for button in row:
                    button_data = str(button.callback_data or "")
                    label = str(button.text or "")
                    label = re.sub(r"^(✅|▫️)\s*", "", label)
                    selected = button_data == f"shop_select:{shop_id}"
                    new_row.append(
                        InlineKeyboardButton(
                            text=f"{'✅' if selected else '▫️'} {label}",
                            callback_data=button.callback_data,
                        )
                    )
                new_rows.append(new_row)
            await callback.message.edit_reply_markup(
                reply_markup=InlineKeyboardMarkup(inline_keyboard=new_rows)
            )
    except Exception:
        logging.exception("Failed to refresh shop selection keyboard")

    lang = get_user_language(user.id)
    await callback.answer("Do‘kon tanlandi" if lang == "uz" else "Магазин выбран")

    if callback.message:
        confirmation = (
            f"✅ Asosiy do‘kon tanlandi: <code>{shop_id}</code>"
            if lang == "uz"
            else f"✅ Основной магазин выбран: <code>{shop_id}</code>"
        )
        await answer_message(callback.message, 
            confirmation,
            reply_markup=main_menu_for_user(user.id),
        )


@dp.message(Command("shops"))
async def shops(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    client = get_uzum_for_user(telegram_id)
    if client is None:
        text_no_api = (
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if lang == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>."
        )
        await answer_message(message, text_no_api, reply_markup=menu_for_message(message))
        return

    try:
        data = await client.get_shops()
        items = extract_items(data)
        if not items:
            no_shops_text = (
                "API javob berdi, lekin do‘konlar topilmadi."
                if lang == "uz"
                else "API ответил, но магазины не найдены."
            )
            await answer_message(message, no_shops_text, reply_markup=menu_for_message(message))
            return

        encrypted = db.get_encrypted_token(telegram_id)
        if encrypted:
            db.save_connection(telegram_id, encrypted, items)
            ensure_api_connection_modes(telegram_id, items)
            _clear_verified_uzum_access(cipher.decrypt(encrypted), items)
            try:
                activate_demo_after_connection(
                    telegram_id,
                    cipher.decrypt(encrypted),
                    items,
                )
            except Exception:
                logging.exception(
                    "Demo identifier refresh failed user=%s",
                    telegram_id,
                )

        current = db.get_default_shop_id(telegram_id)
        markup = shop_selection_markup(items, current, lang)

        if lang == "uz":
            screen_text = (
                "🏪 <b>Do‘konlaringiz</b>\n\n"
                "Kerakli do‘konni pastdagi tugma orqali tanlang.\n"
                "✅ belgisi hozirgi asosiy do‘konni ko‘rsatadi."
            )
        else:
            screen_text = (
                "🏪 <b>Ваши магазины</b>\n\n"
                "Выберите нужный магазин кнопкой ниже.\n"
                "✅ отмечен текущий основной магазин."
            )

        await answer_message(message, screen_text, reply_markup=markup)
    except Exception as e:
        await send_api_error(message, e)


@dp.message(Command("setshop"))
async def setshop(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    arg = parse_args(message.text or "")
    if not arg.isdigit():
        await answer_message(message, 
            "Напишите так: <code>/setshop SHOP_ID</code>\nНапример: <code>/setshop 12345</code>",
            reply_markup=menu_for_message(message),
        )
        return

    shop_id = int(arg)
    ok = db.set_default_shop_id(telegram_id, shop_id)
    if not ok:
        await answer_message(message, "Этот магазин не найден среди подключённых. Сначала обновите список: <code>/shops</code>", reply_markup=menu_for_message(message))
        return

    await answer_message(message, f"✅ Основной магазин выбран: <code>{shop_id}</code>", reply_markup=menu_for_message(message))


async def send_stock_list(message: Message, *, mode: str = "all") -> None:
    """Send current stock as a product-grouped PDF for all, FBO or FBS."""
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    safe_mode = mode if mode in {"all", "fbo", "fbs"} else "all"
    pdf_path: Path | None = None

    try:
        await answer_message(message, 
            "⌛ Qoldiqni tovarlar bo'yicha PDFga tayyorlayapman..."
            if lang == "uz"
            else "⌛ Формирую PDF с остатками по товарам...",
            reply_markup=stock_menu_for_message(message),
        )
        rows = await load_sku_rows(client, shop_id, max_pages=50)
        if safe_mode == "fbo":
            visible_rows = [row for row in rows if float(row.get("fbo") or 0) > 0]
        elif safe_mode == "fbs":
            visible_rows = [row for row in rows if float(row.get("fbs") or 0) > 0]
        else:
            visible_rows = rows

        title_by_mode = {
            "all": ("📦 <b>Остатки по товарам</b>", "📦 <b>Tovarlar bo'yicha qoldiq</b>"),
            "fbo": ("🏭 <b>Остатки FBO по товарам</b>", "🏭 <b>Tovarlar bo'yicha FBO qoldiq</b>"),
            "fbs": ("🏠 <b>Остатки FBS/DBS по товарам</b>", "🏠 <b>Tovarlar bo'yicha FBS/DBS qoldiq</b>"),
        }
        ru_title, uz_title = title_by_mode[safe_mode]
        if not visible_rows:
            if lang == "uz":
                empty_text = (
                    "FBO omborida qoldiq topilmadi."
                    if safe_mode == "fbo"
                    else "FBS/DBS omborida qoldiq topilmadi."
                    if safe_mode == "fbs"
                    else "Tovar qoldiqlari topilmadi."
                )
            else:
                empty_text = (
                    "Остатки FBO не найдены."
                    if safe_mode == "fbo"
                    else "Остатки FBS/DBS не найдены."
                    if safe_mode == "fbs"
                    else "Остатки товаров не найдены."
                )
            await answer_message(message, empty_text, reply_markup=stock_menu_for_message(message))
            return

        product_rows = prepare_stock_product_rows(visible_rows)
        total_fbo = sum(
            stock_physical_quantity(row, "fbo")
            for row in visible_rows
        )
        total_fbs = sum(
            stock_physical_quantity(row, "fbs")
            for row in visible_rows
        )
        physical_all_units = sum(
            stock_physical_quantity(row)
            for row in visible_rows
        )
        if safe_mode == "fbo":
            physical_units = total_fbo
            sellable_units = sum(
                stock_sellable_quantity(row, "fbo")
                for row in visible_rows
            )
            physical_line_uz = f"📦 FBO omborida: <b>{clean_num(physical_units)}</b>"
            physical_line_ru = f"📦 Физически на складе FBO: <b>{clean_num(physical_units)}</b>"
        elif safe_mode == "fbs":
            physical_units = total_fbs
            sellable_units = sum(
                stock_sellable_quantity(row, "fbs")
                for row in visible_rows
            )
            physical_line_uz = f"📦 FBS/DBS omborida: <b>{clean_num(physical_units)}</b>"
            physical_line_ru = f"📦 Физически на складе FBS/DBS: <b>{clean_num(physical_units)}</b>"
        else:
            physical_units = physical_all_units
            sellable_units = sum(
                stock_sellable_quantity(row)
                for row in visible_rows
            )
            physical_line_uz = (
                f"📦 Omborda: FBO <b>{clean_num(total_fbo)}</b> · "
                f"FBS/DBS <b>{clean_num(total_fbs)}</b> · "
                f"jami <b>{clean_num(physical_units)}</b>"
            )
            physical_line_ru = (
                f"📦 Физически на складе: FBO <b>{clean_num(total_fbo)}</b> · "
                f"FBS/DBS <b>{clean_num(total_fbs)}</b> · "
                f"всего <b>{clean_num(physical_units)}</b>"
            )
        unavailable_units = max(0.0, physical_units - sellable_units)
        pdf_path = await asyncio.to_thread(
            build_stock_products_pdf,
            product_rows,
            shop_id=shop_id,
            sku_count=len(visible_rows),
            mode=safe_mode,
            lang=lang,
            generated_at=datetime.now(UZT),
        )
        validate_pdf_file(pdf_path)

        if lang == "uz":
            caption = (
                f"{uz_title}\n"
                f"🏪 Do'kon: <code>{shop_id}</code>\n"
                f"🛍 Tovarlar: <b>{len(product_rows)}</b> · Variantlar: <b>{len(visible_rows)}</b>\n"
                f"{physical_line_uz}\n"
                f"✅ Sotuvga mavjud: <b>{clean_num(sellable_units)}</b>\n"
                f"⛔ Sotuvga mavjud emas: <b>{clean_num(unavailable_units)}</b>\n\n"
                "Bloklangan, arxivdagi va moderatsiyadagi qoldiq sotuvga "
                "mavjud miqdorga qo‘shilmaydi."
            )
        else:
            caption = (
                f"{ru_title}\n"
                f"🏪 Магазин: <code>{shop_id}</code>\n"
                f"🛍 Товаров: <b>{len(product_rows)}</b> · Вариантов: <b>{len(visible_rows)}</b>\n"
                f"{physical_line_ru}\n"
                f"✅ Доступно к продаже: <b>{clean_num(sellable_units)}</b>\n"
                f"⛔ Недоступно к продаже: <b>{clean_num(unavailable_units)}</b>\n\n"
                "Заблокированный, архивный и находящийся на модерации остаток "
                "не включается в доступное количество."
            )

        filename_mode = {"all": "all", "fbo": "fbo", "fbs": "fbs"}[safe_mode]
        await message.answer_document(
            FSInputFile(
                str(pdf_path),
                filename=f"SellerPro_stock_by_products_{shop_id}_{filename_mode}.pdf",
            ),
            caption=caption,
            reply_markup=stock_menu_for_message(message),
        )
    except Exception as error:
        await send_api_error(message, error)
    finally:
        if pdf_path is not None:
            try:
                pdf_path.unlink(missing_ok=True)
            except OSError:
                pass


@dp.message(Command("products"))
async def products(message: Message) -> None:
    """Показывает варианты SKU с корректным разделением FBO и FBS/DBS."""
    await send_stock_list(message, mode="all")


@dp.message(Command("stock"))
async def stock(message: Message) -> None:
    await send_stock_list(message, mode="all")


@dp.message(Command("fbo"))
async def fbo(message: Message) -> None:
    await send_stock_list(message, mode="fbo")


@dp.message(Command("fbs"))
async def fbs(message: Message) -> None:
    await send_stock_list(message, mode="fbs")


@dp.message(Command("lowstock"))
async def lowstock(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    _, client, shop_id = req
    telegram_id = message.from_user.id if message.from_user else 0
    lang = get_user_language(telegram_id)
    arg = parse_args(message.text or "")
    settings = ensure_product_settings(telegram_id)
    threshold = (
        min(100_000, int(arg))
        if arg.isdigit()
        else max(0, int(settings.get("low_stock_threshold") or LOW_STOCK_THRESHOLD))
    )

    try:
        rows = await load_sku_rows(client, shop_id, max_pages=50)
        if not rows:
            await answer_message(message, "SKU qoldiqlari topilmadi." if lang == "uz" else "SKU-остатки не найдены.", reply_markup=stock_menu_for_message(message))
            return

        low = [
            row
            for row in rows
            if stock_sale_eligible(row)
            and stock_sellable_quantity(row) <= threshold
        ]
        unavailable_count = sum(
            1
            for row in rows
            if not stock_sale_eligible(row)
            and stock_physical_quantity(row) > 0
        )
        if not low:
            text = (
                f"✅ Sotuvga mavjud qoldig‘i ≤ {threshold} bo‘lgan SKU topilmadi."
                if lang == "uz"
                else f"✅ Товаров с доступным остатком ≤ {threshold} не найдено."
            )
            if unavailable_count:
                text += (
                    f"\n\n⛔ Omborda bor, ammo sotuvga mavjud emas: <b>{unavailable_count}</b> SKU."
                    if lang == "uz"
                    else f"\n\n⛔ Физически есть на складе, но недоступны к продаже: <b>{unavailable_count}</b> SKU."
                )
            await answer_message(message, text, reply_markup=stock_menu_for_message(message))
            return

        items = [
            format_sku_stock_line(row, mode="all", lang=lang)
            for row in low
        ]
        title = "⚠️ <b>Kam qoldiqdagi tovarlar</b>" if lang == "uz" else "⚠️ <b>Низкие остатки</b>"
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            f"📉 Sotuvga mavjud qoldiq: ≤ <b>{threshold}</b> dona" if lang == "uz" else f"📉 Доступный остаток: ≤ <b>{threshold}</b> шт.",
            (
                f"⛔ Sotuvga mavjud bo‘lmagan {unavailable_count} SKU bu ro‘yxatga kiritilmadi."
                if lang == "uz" and unavailable_count
                else f"⛔ {unavailable_count} недоступных к продаже SKU исключены из списка."
                if unavailable_count
                else ""
            ),
        ]
        summary = [line for line in summary if line]
        await send_paginated_list(message, kind="lowstock", title=title, summary=summary, items=items, section="stock", reply_markup=stock_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


@dp.message(Command("orders"))
async def orders(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    status = parse_args(message.text or "").upper() or "CREATED"

    try:
        data = await client.get_fbs_orders(shop_id, status=status, page=0, size=10)
        items = extract_items(data)
        if not items:
            default_queue = status == "CREATED"
            await answer_message(
                message,
                (
                    (
                        "📭 Yig‘ish uchun yangi FBS buyurtmalar yo‘q."
                        if default_queue
                        else "📭 Tanlangan holatdagi FBS buyurtmalar topilmadi."
                    )
                    if lang == "uz"
                    else (
                        "📭 Новых FBS-заказов для сборки нет."
                        if default_queue
                        else "📭 FBS-заказы с выбранным статусом не найдены."
                    )
                ),
                reply_markup=menu_for_message(message),
            )
            return

        lines = [format_order_line(item, lang=lang) for item in items[:10]]
        default_queue = status == "CREATED"
        title = (
            (
                "🛒 <b>Yig‘ish uchun FBS buyurtmalar</b>\n"
                if default_queue
                else "🛒 <b>FBS buyurtmalar</b>\n"
            )
            + f"🏪 Do‘kon: <code>{shop_id}</code>"
            if lang == "uz"
            else (
                "🛒 <b>FBS-заказы для сборки</b>\n"
                if default_queue
                else "🛒 <b>FBS-заказы</b>\n"
            )
            + f"🏪 Магазин: <code>{shop_id}</code>"
        )
        await answer_message(
            message,
            title + ":\n\n" + "\n".join(lines),
            reply_markup=menu_for_message(message),
        )
    except Exception as e:
        await send_api_error(message, e)


# --- Продажи / Финансы ---
# Используем официальный Finance endpoint Uzum Seller OpenAPI:
# GET /v1/finance/orders?shopIds=...&dateFrom=...&dateTo=...

def _epoch_ms(dt: datetime) -> int:
    return int(dt.timestamp() * 1000)


UZT = timezone(timedelta(hours=5))
_FBO_CABINET_CLIENT: UzumCabinetClient | None = None


def _save_cabinet_request_audit(
    *,
    shop_id: int | None,
    method: str,
    endpoint: str,
    operation_class: str,
    outcome: str,
    status_code: int,
    duration_ms: float,
) -> None:
    with db.connect() as connection:
        connection.execute(
            """
            INSERT INTO cabinet_api_audit (
                shop_id, method, endpoint, operation_class, outcome,
                status_code, duration_ms, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                int(shop_id) if shop_id is not None else None,
                str(method)[:12],
                str(endpoint)[:240],
                str(operation_class)[:20],
                str(outcome)[:20],
                int(status_code),
                max(0.0, float(duration_ms)),
                _dt_to_db(_utc_now()) or "",
            ),
        )
        connection.commit()


def get_fbo_cabinet_client() -> UzumCabinetClient | None:
    global _FBO_CABINET_CLIENT
    if _FBO_CABINET_CLIENT is not None:
        return _FBO_CABINET_CLIENT
    tokens = _load_fbo_cabinet_tokens()
    if tokens is None:
        return None
    _FBO_CABINET_CLIENT = UzumCabinetClient(
        tokens[0],
        tokens[1],
        base_url=FBO_CABINET_BASE_URL,
        timeout_seconds=FBO_CABINET_TIMEOUT_SECONDS,
        token_saver=_save_fbo_cabinet_tokens,
        audit_saver=_save_cabinet_request_audit,
    )
    return _FBO_CABINET_CLIENT


def _today_range_ms() -> tuple[int, int]:
    # Считаем день по времени Узбекистана, а не по UTC.
    now = datetime.now(UZT)
    start = now.replace(hour=0, minute=0, second=0, microsecond=0)
    return _epoch_ms(start), _epoch_ms(now)


def _days_range_ms(days: int) -> tuple[int, int]:
    # 7 дней = с начала дня 6 дней назад до текущего момента по Ташкенту.
    now = datetime.now(UZT)
    start_today = now.replace(hour=0, minute=0, second=0, microsecond=0)
    start = start_today - timedelta(days=max(1, days) - 1)
    return _epoch_ms(start), _epoch_ms(now)


def _yesterday_range_ms() -> tuple[int, int]:
    # Вчера = прошлый полный день по времени Узбекистана.
    now = datetime.now(UZT)
    start_today = now.replace(hour=0, minute=0, second=0, microsecond=0)
    start_yesterday = start_today - timedelta(days=1)
    return _epoch_ms(start_yesterday), _epoch_ms(start_today)


def _last_7_days_range_ms() -> tuple[int, int]:
    return _days_range_ms(7)


def _deep_items(obj: Any) -> list[dict[str, Any]]:
    """Достаём список строк из разных возможных форматов ответа Uzum."""
    direct = extract_items(obj)
    if direct:
        return [x for x in direct if isinstance(x, dict)]

    keys = (
        "orderItems",
        "orders",
        "items",
        "content",
        "data",
        "payload",
        "result",
        "list",
        "financeOrders",
        "sellerOrders",
    )
    found: list[dict[str, Any]] = []

    def walk(x: Any) -> None:
        if isinstance(x, dict):
            for k in keys:
                v = x.get(k)
                if isinstance(v, list):
                    for item in v:
                        if isinstance(item, dict):
                            found.append(item)
                elif isinstance(v, dict):
                    walk(v)
        elif isinstance(x, list):
            for item in x:
                if isinstance(item, dict):
                    found.append(item)

    walk(obj)
    # Убираем явные дубли по JSON-представлению.
    unique: list[dict[str, Any]] = []
    seen: set[str] = set()
    for item in found:
        sig = json.dumps(item, ensure_ascii=False, sort_keys=True, default=str)[:1000]
        if sig not in seen:
            seen.add(sig)
            unique.append(item)
    return unique


def _num_from_value(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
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
        except Exception:
            return None
    return None


def _pick_number(item: dict[str, Any], names: tuple[str, ...]) -> float | None:
    for name in names:
        value = item.get(name)
        number = _num_from_value(value)
        if number is not None:
            return number
    return None


def _finance_status(item: dict[str, Any]) -> str:
    value = pick(
        item,
        "status",
        "orderStatus",
        "financeStatus",
        "state",
        "statusName",
        "statusTitle",
    )
    if isinstance(value, dict):
        value = pick(value, "title", "name", "value", "code")
    return str(value or "UNKNOWN")


def _finance_title(item: dict[str, Any], lang: str | None = None) -> str:
    """Return the Uzum product-card name, never a SKU/variant name.

    The Seller OpenAPI exposes ``productTitle`` and ``skuTitle`` as different
    fields.  A SKU title is useful for identifying a size or colour, but using
    it as the product name makes reports show the same text twice and can merge
    unrelated cards.  Generic ``title``/``name`` fields are accepted only when
    they are not the same value as the documented SKU fields.
    """

    if lang is not None:
        localized = localized_product_title(
            item,
            lang,
            default="",
            include_generic=False,
        )
        if localized:
            return localized

    sku_value = _deep_pick_value(
        item,
        ("skuTitle", "skuName", "skuFullTitle", "offerName"),
    )
    if isinstance(sku_value, dict):
        sku_value = pick(sku_value, "title", "name", "value")
    sku_text = " ".join(str(sku_value or "").split()).casefold()

    for field in ("productTitle", "productName"):
        value = _deep_pick_value(item, (field,))
        if isinstance(value, dict):
            value = pick(value, "title", "name", "value")
        text = " ".join(str(value or "").split())
        if text and text not in {"-", "—"}:
            return text

    for field in ("title", "name"):
        value = _deep_pick_value(item, (field,))
        if isinstance(value, dict):
            value = pick(value, "title", "name", "value")
        text = " ".join(str(value or "").split())
        if (
            text
            and text not in {"-", "—"}
            and text.casefold() != sku_text
        ):
            return text
    return "—"


def _distinct_sku_for_display(title: Any, sku: Any) -> str:
    """Return SKU detail only when it adds information to the product name."""
    title_text = " ".join(str(title or "").split())
    sku_text = " ".join(str(sku or "").split())
    if not sku_text or sku_text in {"-", "—"}:
        return ""
    if title_text and title_text.casefold() == sku_text.casefold():
        return ""
    return sku_text


def _format_money(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ") + " сум"


async def _finance_orders_request(
    client: UzumClient,
    shop_id: int,
    *,
    date_from_ms: int,
    date_to_ms: int,
    date_mode: str = "compatibility",
    page: int = 0,
    size: int = 100,
) -> Any:
    date_from = (
        int(date_from_ms)
        if date_mode == "milliseconds"
        else int(date_from_ms / 1000)
    )
    params = [
        ("page", page),
        ("size", size),
        ("group", "false"),
        # Some live deployments still require seconds for dateFrom, while the
        # current Swagger-compatible mode uses milliseconds. Callers that need
        # reporting truth probe both modes and validate returned row dates.
        ("dateFrom", date_from),
        ("dateTo", date_to_ms),
        ("shopIds", shop_id),
    ]
    path = "/v1/finance/orders?" + urlencode(params)
    return await client._request("GET", path)


def _localized_finance_rows(
    rows: Iterable[dict[str, Any]],
    client: UzumClient,
) -> list[dict[str, Any]]:
    lang = normalize_lang(getattr(client, "language", "ru"))
    localized_rows: list[dict[str, Any]] = []
    for source in rows:
        if not isinstance(source, dict):
            continue
        item = dict(source)
        product_title = localized_product_title(
            source,
            lang,
            default="",
            include_generic=False,
        )
        if product_title:
            item["productTitle"] = product_title
        sku_title = localized_sku_title(source, lang, default="")
        if sku_title:
            item["skuTitle"] = sku_title
        localized_rows.append(item)
    return localized_rows


async def _load_finance_orders(
    client: UzumClient,
    shop_id: int,
    *,
    date_from_ms: int,
    date_to_ms: int,
    max_pages: int = 10,
    page_size: int = 100,
) -> tuple[list[dict[str, Any]], Any | None]:
    rows, first_response, _ = await _load_finance_range_flexible(
        client,
        shop_id,
        date_from_ms,
        date_to_ms,
        max_pages=max_pages,
        page_size=page_size,
    )
    return _localized_finance_rows(rows, client), first_response


def _short_period_title(days: int) -> str:
    if days == 1:
        return "сегодня"
    return f"за {days} дней"


async def _sales_period_stats(
    client: UzumClient, shop_id: int, days: int
) -> tuple[dict[str, Any], Any | None]:
    if days == 1:
        date_from, date_to = _today_range_ms()
    else:
        date_from, date_to = _days_range_ms(days)
    rows, first = await _load_finance_orders(
        client, shop_id, date_from_ms=date_from, date_to_ms=date_to
    )
    return _build_sales_stats(rows), first


def _format_sales_summary_line(title: str, stats: dict[str, Any]) -> str:
    return (
        f"<b>{escape(title)}</b>\n"
        f"• Выручка: <b>{_format_money(float(stats['revenue']))}</b>\n"
        f"• Позиций/строк: <b>{stats['active_rows']}</b>\n"
        f"• Штук: <b>{float(stats['units']):.0f}</b>\n"
        f"• Средняя строка: <b>{_format_money(float(stats['avg']))}</b>"
    )


def _format_sales_details(days: int, shop_id: int, stats: dict[str, Any], first_response: Any | None) -> str:
    title = _short_period_title(days)
    lines = [
        f"💰 <b>Продажи {title}</b>",
        f"Магазин: <code>{shop_id}</code>",
        "",
        f"Выручка: <b>{_format_money(float(stats['revenue']))}</b>",
        f"Проданных строк/позиций: <b>{stats['active_rows']}</b>",
        f"Штук: <b>{float(stats['units']):.0f}</b>",
        f"Средняя строка: <b>{_format_money(float(stats['avg']))}</b>",
        f"Отменённых строк: <b>{stats['cancelled']}</b>",
    ]

    top_products = stats.get("top_products") or []
    if top_products:
        lines.append("")
        lines.append("<b>Топ товаров по сумме:</b>")
        for idx, item in enumerate(top_products, start=1):
            title_item = str(item.get("title") or "Без названия")
            if len(title_item) > 70:
                title_item = title_item[:67] + "..."
            lines.append(
                f"{idx}. {escape(title_item)} — "
                f"{float(item.get('qty') or 0):.0f} шт, "
                f"{_format_money(float(item.get('revenue') or 0))}"
            )

    if stats.get("rows") == 0 and first_response is not None:
        lines.append("")
        lines.append(
            "Uzum ответил, но за выбранный период не вернул строк продаж. "
            "Попробуйте другой период или повторите позже."
        )

    return "\n".join(lines)


# --- Короткие разделы в стиле Noorza Bot ---
# Блок "Сегодня" работает в стиле второго бота: берёт Finance API за текущий день
# и показывает выручку, комиссию, логистику и к выплате.

def _deep_pick_number(obj: Any, names: tuple[str, ...]) -> float | None:
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in names:
                n = _num_from_value(v)
                if n is not None:
                    return n
        for v in obj.values():
            n = _deep_pick_number(v, names)
            if n is not None:
                return n
    elif isinstance(obj, list):
        for v in obj:
            n = _deep_pick_number(v, names)
            if n is not None:
                return n
    return None


def _finance_commission(item: dict[str, Any]) -> float:
    value = _deep_pick_number(
        item,
        (
            "commission", "commissionAmount", "commissionSum", "uzumCommission",
            "marketplaceCommission", "sellerCommission", "fee", "feeAmount",
        ),
    )
    return abs(value or 0.0)


def _finance_logistics(item: dict[str, Any]) -> float:
    value = _deep_pick_number(
        item,
        (
            "logisticDeliveryFee", "logistics", "logistic", "logisticAmount", "logisticsAmount",
            "logisticsSum", "delivery", "deliveryAmount", "deliveryPrice",
            "deliveryCost", "shipping", "shippingAmount",
        ),
    )
    return abs(value or 0.0)


def _finance_payout_direct(item: dict[str, Any]) -> float | None:
    return _deep_pick_number(
        item,
        (
            "sellerProfit", "amountToWithdraw", "toWithdraw", "withdrawAmount", "sellerPayout",
            "payout", "payoutAmount", "sellerAmount", "accrual", "accrualAmount",
        ),
    )


def _finance_withdrawn(item: dict[str, Any]) -> float:
    value = _deep_pick_number(
        item,
        (
            "withdrawnProfit", "withdrawn", "withdrawnAmount", "paid", "paidAmount", "transferred",
            "transferredAmount", "alreadyWithdrawn",
        ),
    )
    return max(0.0, value or 0.0)


async def _finance_orders_request_extra(
    client: UzumClient,
    shop_id: int,
    *,
    date_from_ms: int,
    date_to_ms: int,
    date_mode: str = "compatibility",
    extra_params: list[tuple[str, Any]] | None = None,
    page: int = 0,
    size: int = 100,
) -> Any:
    if date_mode == "milliseconds":
        date_from = int(date_from_ms)
        date_to = int(date_to_ms)
    else:
        # Some live Uzum deployments still require the historical mixed form
        # even though the current Swagger describes both values as epoch ms.
        date_from = int(date_from_ms / 1000)
        date_to = int(date_to_ms)
    params: list[tuple[str, Any]] = [
        ("page", page),
        ("size", size),
        ("group", "false"),
        ("dateFrom", date_from),
        ("dateTo", date_to),
        ("shopIds", shop_id),
    ]
    if extra_params:
        params.extend(extra_params)
    path = "/v1/finance/orders?" + urlencode(params)
    return await client._request("GET", path)


async def _load_today_finance_flexible(
    client: UzumClient, shop_id: int
) -> tuple[list[dict[str, Any]], Any | None, str]:
    date_from, date_to = _today_range_ms()
    return await _load_finance_range_flexible(client, shop_id, date_from, date_to)


def _finance_rows_outside_requested_window(
    rows: list[dict[str, Any]],
    date_from_ms: int,
    date_to_ms: int,
) -> bool:
    """Detect a timestamp-unit mismatch from dates returned by Uzum.

    If a deployment interprets a seconds value as milliseconds, ``dateFrom``
    becomes a date in 1970 and the API may return the seller's entire history.
    Rejecting such a page prevents an apparently valid but inflated report.
    A one-day tolerance covers timezone boundaries and delayed metadata without
    accepting unrelated historical rows.
    """
    start = datetime.fromtimestamp(float(date_from_ms) / 1000.0, UZT).replace(tzinfo=None)
    end = datetime.fromtimestamp(float(date_to_ms) / 1000.0, UZT).replace(tzinfo=None)
    tolerance = timedelta(days=1)
    lower = start - tolerance
    upper = end + tolerance
    for row in rows:
        row_date = _finance_order_datetime(row)
        if row_date is not None and not (lower <= row_date <= upper):
            return True
    return False


async def _load_finance_range_flexible(
    client: UzumClient,
    shop_id: int,
    date_from_ms: int,
    date_to_ms: int,
    *,
    max_pages: int | None = None,
    page_size: int = 100,
) -> tuple[list[dict[str, Any]], Any | None, str]:
    """Load every Finance page using only documented query parameters.

    The old implementation requested only page 0, so Telegram and Excel silently
    understated totals when a period contained more than 100 rows.  Earlier
    fallback attempts also sent undocumented status names and incompatible
    filter combinations, which produced HTTP 400 responses on some deployments.
    """
    max_pages = max(1, int(max_pages or FINANCE_REPORT_MAX_PAGES))
    page_size = max(1, min(100, int(page_size or 100)))
    attempts: list[tuple[str, str, list[tuple[str, Any]]]] = [
        ("совместимый диапазон", "compatibility", []),
        ("официальный диапазон ms", "milliseconds", []),
    ]
    all_rows: list[dict[str, Any]] = []
    first_response: Any | None = None
    used_attempts: list[str] = []
    first_error: Exception | None = None
    range_mismatch_error: Exception | None = None
    successful_attempts = 0
    truncated = False
    for label, date_mode, extra in attempts:
        attempt_rows_list: list[dict[str, Any]] = []
        attempt_seen: set[str] = set()
        attempt_first_response: Any | None = None
        attempt_truncated = False
        attempt_range_mismatch = False
        try:
            attempt_rows = 0
            attempt_pages = 0
            for page in range(max_pages):
                data = await _finance_orders_request_extra(
                    client,
                    shop_id,
                    date_from_ms=date_from_ms,
                    date_to_ms=date_to_ms,
                    date_mode=date_mode,
                    extra_params=extra,
                    page=page,
                    size=page_size,
                )
                attempt_pages += 1
                if attempt_first_response is None:
                    attempt_first_response = data
                rows = _deep_items(data)
                if not rows:
                    break
                if _finance_rows_outside_requested_window(
                    rows,
                    date_from_ms,
                    date_to_ms,
                ):
                    attempt_range_mismatch = True
                    mismatch_error = RuntimeError(
                        f"Finance {label} returned rows outside the requested period"
                    )
                    range_mismatch_error = range_mismatch_error or mismatch_error
                    logging.warning(
                        "Finance timestamp mode rejected shop=%s mode=%s: rows outside requested range",
                        shop_id,
                        date_mode,
                    )
                    break
                attempt_rows += len(rows)
                for row in rows:
                    raw = json.dumps(row, ensure_ascii=False, sort_keys=True, default=str)
                    sig = hashlib.sha256(raw.encode("utf-8")).hexdigest()
                    if sig not in attempt_seen:
                        attempt_seen.add(sig)
                        attempt_rows_list.append(row)
                if len(rows) < page_size:
                    break
                if page + 1 >= max_pages:
                    attempt_truncated = True
                await asyncio.sleep(0.04)
            if attempt_range_mismatch:
                used_attempts.append(f"{label}: отклонён по датам строк")
                await asyncio.sleep(0.05)
                continue
            successful_attempts += 1
            if first_response is None:
                first_response = attempt_first_response
            used_attempts.append(f"{label}: {attempt_pages} стр./{attempt_rows} строк")
            if attempt_rows_list:
                all_rows = attempt_rows_list
                first_response = attempt_first_response
                truncated = attempt_truncated
                break
            await asyncio.sleep(0.15)
        except Exception as e:
            first_error = first_error or e
            logging.info("Finance attempt failed: %s: %s", label, e)
            # Access and rate-limit failures are not an empty sales period.
            # Propagate them so reports cannot silently display false zeroes.
            if _uzum_access_error_kind(e) or _is_uzum_rate_limit_error(e):
                raise
            continue
    if successful_attempts == 0 and first_error is not None:
        raise first_error
    if successful_attempts == 0 and range_mismatch_error is not None:
        raise range_mismatch_error
    if (
        not all_rows
        and successful_attempts < len(attempts)
        and first_error is not None
        and "400" not in str(first_error)
    ):
        # One timestamp mode returned an empty page, while the other failed for
        # a reason unrelated to the request shape. The true result is unknown.
        raise first_error
    if truncated:
        warning = f"Достигнут защитный лимит {max_pages * page_size} строк"
        used_attempts.append(warning)
        logging.warning(
            "Finance report reached row limit shop=%s from=%s to=%s limit=%s",
            shop_id,
            date_from_ms,
            date_to_ms,
            max_pages * page_size,
        )
    return (
        _localized_finance_rows(all_rows, client),
        first_response,
        "; ".join(used_attempts),
    )


UZUM_EXPENSE_MAX_PAGES = max(
    1,
    min(200, int(os.getenv("UZUM_EXPENSE_MAX_PAGES", "100") or "100")),
)
UZUM_EXPENSE_CACHE_SECONDS = max(
    30,
    min(1800, int(os.getenv("UZUM_EXPENSE_CACHE_SECONDS", "300") or "300")),
)
_UZUM_EXPENSE_CACHE: dict[tuple[str, int, int, int], tuple[float, dict[str, Any]]] = {}
_UZUM_EXPENSE_LOCKS: dict[tuple[str, int, int, int], tuple[Any, asyncio.Lock]] = {}


def _uzum_expense_cache_key(
    client: UzumClient,
    shop_id: int,
    date_from_ms: int,
    date_to_ms: int,
) -> tuple[str, int, int, int]:
    token = str((getattr(client, "headers", {}) or {}).get("Authorization") or "")
    fingerprint = hashlib.sha256(token.encode("utf-8")).hexdigest()[:20]
    return fingerprint, int(shop_id), int(date_from_ms), int(date_to_ms)


def _uzum_expense_lock(key: tuple[str, int, int, int]) -> asyncio.Lock:
    loop = asyncio.get_running_loop()
    stored = _UZUM_EXPENSE_LOCKS.get(key)
    if stored is None or stored[0] is not loop:
        lock = asyncio.Lock()
        _UZUM_EXPENSE_LOCKS[key] = (loop, lock)
        return lock
    return stored[1]


async def _load_uzum_expense_rows_attempt(
    client: UzumClient,
    shop_id: int,
    *,
    date_from: int,
    date_to: int,
) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    seen: set[str] = set()
    for page in range(UZUM_EXPENSE_MAX_PAGES):
        data = await client.get_expenses(
            shop_id=int(shop_id),
            date_from=int(date_from),
            date_to=int(date_to),
            page=page,
            size=100,
        )
        rows = expense_items(data)
        if not rows:
            break
        for row in rows:
            raw = json.dumps(row, ensure_ascii=False, sort_keys=True, default=str)
            signature = hashlib.sha256(raw.encode("utf-8")).hexdigest()
            if signature not in seen:
                seen.add(signature)
                result.append(row)
        if len(rows) < 100:
            break
        await asyncio.sleep(0.04)
    if len(result) >= UZUM_EXPENSE_MAX_PAGES * 100:
        logging.warning(
            "Uzum expenses reached safety limit shop=%s rows=%s",
            shop_id,
            len(result),
        )
    return result


async def load_uzum_expense_summary(
    client: UzumClient,
    shop_id: int,
    date_from_ms: int,
    date_to_ms: int,
    *,
    force: bool = False,
) -> dict[str, Any]:
    """Load booked Uzum expenses with timestamp compatibility and caching."""
    key = _uzum_expense_cache_key(client, shop_id, date_from_ms, date_to_ms)
    cached = _UZUM_EXPENSE_CACHE.get(key)
    if not force and cached and time.monotonic() - cached[0] < UZUM_EXPENSE_CACHE_SECONDS:
        return dict(cached[1])

    async with _uzum_expense_lock(key):
        cached = _UZUM_EXPENSE_CACHE.get(key)
        if not force and cached and time.monotonic() - cached[0] < UZUM_EXPENSE_CACHE_SECONDS:
            return dict(cached[1])
        errors: list[str] = []
        rows: list[dict[str, Any]] = []
        date_mode = "milliseconds"
        successful_attempts = 0
        fatal_error: Exception | None = None
        last_error: Exception | None = None
        # Swagger declares int64 but deployments have historically differed on
        # dateFrom units. Try the documented millisecond range first, then the
        # compatibility form already required by Finance orders.
        attempts = (
            (int(date_from_ms), int(date_to_ms), "milliseconds"),
            (int(date_from_ms / 1000), int(date_to_ms), "seconds/milliseconds"),
        )
        for attempt_from, attempt_to, label in attempts:
            try:
                attempt_rows = await _load_uzum_expense_rows_attempt(
                    client,
                    shop_id,
                    date_from=attempt_from,
                    date_to=attempt_to,
                )
                successful_attempts += 1
                date_mode = label
                if attempt_rows:
                    rows = attempt_rows
                    break
            except Exception as error:
                last_error = error
                errors.append(f"{label}: {error}")
                logging.info(
                    "Uzum expenses attempt failed shop=%s mode=%s: %s",
                    shop_id,
                    label,
                    error,
                )
                if _uzum_access_error_kind(error) or _is_uzum_rate_limit_error(error):
                    fatal_error = error
                    break
        unavailable = fatal_error is not None or (
            not rows
            and successful_attempts == 0
            and bool(errors)
        )
        if (
            not unavailable
            and not rows
            and last_error is not None
            and successful_attempts < len(attempts)
            and "400" not in str(last_error)
        ):
            # An empty result in one timestamp mode plus a transport/server
            # failure in the other mode is not proof that expenses are zero.
            unavailable = True
        if unavailable:
            summary = {
                **summarize_expenses([]),
                "available": False,
                "date_mode": date_mode,
                "error": errors[-1] if errors else "Uzum expenses unavailable",
            }
            return summary
        summary = {
            **summarize_expenses(rows),
            "available": True,
            "date_mode": date_mode,
            "error": None,
        }
        _UZUM_EXPENSE_CACHE[key] = (time.monotonic(), dict(summary))
        if len(_UZUM_EXPENSE_CACHE) > 200:
            stale_before = time.monotonic() - UZUM_EXPENSE_CACHE_SECONDS * 3
            for cache_key, (saved_at, _) in list(_UZUM_EXPENSE_CACHE.items()):
                if saved_at < stale_before:
                    _UZUM_EXPENSE_CACHE.pop(cache_key, None)
                    _UZUM_EXPENSE_LOCKS.pop(cache_key, None)
        return summary


def _is_returned_status(status: str) -> bool:
    value = str(status or "").upper()
    return "RETURN" in value or "ВОЗВРАТ" in value or "QAYTAR" in value


def _finance_order_key_for_stats(item: dict[str, Any]) -> str:
    value = pick(
        item,
        "orderId",
        "order_id",
        "postingNumber",
        "orderNumber",
        "financeOrderId",
        "operationId",
        "id",
    )
    if isinstance(value, dict):
        value = pick(value, "id", "value", "number")
    if value not in (None, ""):
        return str(value)
    raw = json.dumps(item, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:20]


def _format_noorza_today(shop_id: int, stats: dict[str, Any], rows: list[dict[str, Any]]) -> str:
    extra = ""
    if not rows:
        extra = (
            "\n\n<i>Пока продаж за выбранный период не найдено. "
            "Если продажа только появилась в кабинете, она может отобразиться чуть позже.</i>"
        )
    return (
        "💰 <b>Продажи за сегодня</b>\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n\n"
        f"🛒 Заказов: <b>{int(stats.get('orders') or 0)}</b>\n"
        f"🧾 Позиций: <b>{int(stats['rows'])}</b>\n"
        f"📦 Товаров продано: <b>{float(stats['units']):.0f} шт.</b>\n"
        f"❌ Отмен: <b>{int(stats.get('cancelled') or 0)}</b>\n"
        f"↩️ Возвратов: <b>{float(stats['returns']):.0f} шт.</b>\n\n"
        f"💵 Выручка: <b>{_format_money(float(stats['revenue']))}</b>\n"
        f"🏷 Комиссия Uzum: <b>{_format_money(float(stats['commission']))}</b> "
        f"({float(stats.get('commission_rate') or 0) * 100:.1f}%)\n"
        f"🚚 Логистика: <b>{_format_money(float(stats['logistics']))}</b> "
        f"({float(stats.get('logistics_rate') or 0) * 100:.1f}%)\n\n"
        f"✅ К выплате: <b>{_format_money(float(stats['payout_total']))}</b>\n"
        f"💳 Уже выведено: <b>{_format_money(float(stats['withdrawn']))}</b>\n"
        f"🧾 Остаток к выплате: <b>{_format_money(float(stats['left_to_withdraw']))}</b>\n"
        f"🛍 Средний чек: <b>{_format_money(float(stats.get('average_order') or 0))}</b>" + extra
    )


def _percent_change(current: float, previous: float) -> float | None:
    current = float(current or 0)
    previous = float(previous or 0)
    if abs(previous) < 0.000001:
        return None if abs(current) < 0.000001 else 1.0
    return (current - previous) / abs(previous)


def _format_change(value: float | None, *, lang: str = "ru") -> str:
    if value is None:
        return "—"
    if value >= 0:
        return f"📈 +{value * 100:.1f}%"
    return f"📉 {value * 100:.1f}%"


def _format_premium_period_report(
    title_ru: str,
    title_uz: str,
    shop_id: int,
    stats: dict[str, Any],
    rows: list[dict[str, Any]],
    previous_stats: dict[str, Any],
    *,
    lang: str = "ru",
) -> str:
    lang = normalize_lang(lang)
    revenue_change = _format_change(
        _percent_change(float(stats.get("revenue") or 0), float(previous_stats.get("revenue") or 0)),
        lang=lang,
    )
    payout_change = _format_change(
        _percent_change(float(stats.get("payout_total") or 0), float(previous_stats.get("payout_total") or 0)),
        lang=lang,
    )
    top_products = list(stats.get("top_products") or [])[:3]

    if lang == "uz":
        lines = [
            f"📊 <b>{escape(title_uz)}</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            "",
            f"🛒 Buyurtmalar: <b>{int(stats.get('orders') or 0)}</b> | 🧾 Pozitsiyalar: <b>{int(stats.get('rows') or 0)}</b>",
            f"📦 Sotildi: <b>{float(stats.get('units') or 0):.0f} dona</b>",
            f"❌ Bekor qilish: <b>{int(stats.get('cancelled') or 0)}</b> | ↩️ Qaytarish: <b>{float(stats.get('returns') or 0):.0f} dona</b>",
            "",
            f"💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"🏷 Uzum komissiyasi: <b>{_format_money(float(stats.get('commission') or 0))}</b> ({float(stats.get('commission_rate') or 0) * 100:.1f}%)",
            f"🚚 Logistika: <b>{_format_money(float(stats.get('logistics') or 0))}</b> ({float(stats.get('logistics_rate') or 0) * 100:.1f}%)",
            f"✅ To‘lovga: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
            f"🛍 O‘rtacha chek: <b>{_format_money(float(stats.get('average_order') or 0))}</b>",
            "",
            f"🔄 Oldingi shu davrga nisbatan: tushum {revenue_change}, to‘lov {payout_change}",
            "",
            "ℹ️ <b>Bu savdo hisoboti.</b> Tannarx, soliq va qo‘shimcha xarajatlar ayrilmaydi.",
            "Sof natijani ko‘rish uchun <b>💰 30 kunlik foyda</b> tugmasini bosing.",
        ]
        if top_products:
            lines.extend(["", "🏆 <b>Tushum bo‘yicha top-3:</b>"])
            for index, product in enumerate(top_products, start=1):
                lines.append(
                    f"{index}. {escape(_short_text(str(product.get('title') or product.get('sku') or '—'), 55))} — "
                    f"{float(product.get('qty') or 0):.0f} dona, {_format_money(float(product.get('revenue') or 0))}"
                )
    else:
        lines = [
            f"📊 <b>{escape(title_ru)}</b>",
            f"🏪 Магазин: <code>{shop_id}</code>",
            "",
            f"🛒 Заказов: <b>{int(stats.get('orders') or 0)}</b> | 🧾 Позиций: <b>{int(stats.get('rows') or 0)}</b>",
            f"📦 Продано: <b>{float(stats.get('units') or 0):.0f} шт.</b>",
            f"❌ Отмен: <b>{int(stats.get('cancelled') or 0)}</b> | ↩️ Возвратов: <b>{float(stats.get('returns') or 0):.0f} шт.</b>",
            "",
            f"💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"🏷 Комиссия Uzum: <b>{_format_money(float(stats.get('commission') or 0))}</b> ({float(stats.get('commission_rate') or 0) * 100:.1f}%)",
            f"🚚 Логистика: <b>{_format_money(float(stats.get('logistics') or 0))}</b> ({float(stats.get('logistics_rate') or 0) * 100:.1f}%)",
            f"✅ К выплате: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
            f"🛍 Средний чек: <b>{_format_money(float(stats.get('average_order') or 0))}</b>",
            "",
            f"🔄 К предыдущему такому же периоду: выручка {revenue_change}, выплата {payout_change}",
            "",
            "ℹ️ <b>Это отчёт о продажах.</b> Себестоимость, налог и дополнительные расходы здесь не вычитаются.",
            "Чтобы увидеть чистый результат, нажмите <b>💰 Прибыль 30 дней</b>.",
        ]
        if top_products:
            lines.extend(["", "🏆 <b>Топ-3 по выручке:</b>"])
            for index, product in enumerate(top_products, start=1):
                lines.append(
                    f"{index}. {escape(_short_text(str(product.get('title') or product.get('sku') or '—'), 55))} — "
                    f"{float(product.get('qty') or 0):.0f} шт., {_format_money(float(product.get('revenue') or 0))}"
                )

    if not rows:
        lines.extend([
            "",
            "<i>Finance API пока не вернул продажи за выбранный период.</i>"
            if lang != "uz"
            else "<i>Finance API tanlangan davr uchun savdolarni hali qaytarmadi.</i>",
        ])
    return "\n".join(lines)


async def _send_premium_period_report(
    message: Message,
    *,
    title_ru: str,
    title_uz: str,
    date_from: int,
    date_to: int,
    comparison_shift_days: int,
    wait_ru: str,
    wait_uz: str,
) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    trial = subscription_access_level(telegram_id) == "trial"
    if trial:
        wait_text = "⌛ Bugungi savdolar yuklanmoqda..." if lang == "uz" else "⌛ Загружаю продажи за сегодня..."
    else:
        wait_text = wait_uz if lang == "uz" else wait_ru
    await answer_message(message, wait_text, reply_markup=sales_menu_for_message(message))
    try:
        rows, _, source_info = await _load_finance_range_flexible(
            client,
            shop_id,
            date_from,
            date_to,
        )
        stats = _build_noorza_today_stats(rows)
        today_from, today_to = _today_range_ms()
        if int(date_from) == int(today_from) and int(date_to) == int(today_to):
            _save_dashboard_sales_cache(telegram_id, shop_id, rows)
        if trial:
            # Trial demonstrates the core sales picture without exposing the
            # paid profit, comparison and top-product analytics.
            text = _format_noorza_today(shop_id, stats, rows)
            await answer_message(message, text, reply_markup=sales_menu_for_message(message))
            return

        shift_ms = max(1, int(comparison_shift_days)) * 24 * 60 * 60 * 1000
        previous_rows, _, _ = await _load_finance_range_flexible(
            client,
            shop_id,
            date_from - shift_ms,
            date_to - shift_ms,
        )
        previous_stats = _build_noorza_today_stats(previous_rows)
        text = _format_premium_period_report(
            title_ru,
            title_uz,
            shop_id,
            stats,
            rows,
            previous_stats,
            lang=lang,
        )
        if "Достигнут защитный лимит" in source_info:
            warning = (
                "\n\n⚠️ <i>Достигнут технический лимит строк. Уменьшите период или увеличьте FINANCE_REPORT_MAX_PAGES.</i>"
                if lang != "uz"
                else "\n\n⚠️ <i>Qatorlar texnik limitiga yetildi. Davrni qisqartiring yoki FINANCE_REPORT_MAX_PAGES ni oshiring.</i>"
            )
            text += warning
        await answer_message(message, text, reply_markup=sales_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


@dp.message(Command("today"))
async def today_sales(message: Message) -> None:
    date_from, date_to = _today_range_ms()
    await _send_premium_period_report(
        message,
        title_ru="Продажи за сегодня",
        title_uz="Bugungi savdolar",
        date_from=date_from,
        date_to=date_to,
        comparison_shift_days=1,
        wait_ru="⌛ Готовлю полный отчёт за сегодня...",
        wait_uz="⌛ Bugungi to‘liq hisobot tayyorlanmoqda...",
    )


def _format_noorza_period(title: str, shop_id: int, stats: dict[str, Any], rows: list[dict[str, Any]]) -> str:
    text = _format_noorza_today(shop_id, stats, rows)
    text = text.replace("💰 <b>Продажи за сегодня</b>", f"💰 <b>{escape(title)}</b>", 1)
    text = text.replace("💰 <b>Продажи Uzum FBO/FBS за сегодня</b>", f"💰 <b>{escape(title)}</b>", 1)
    if not rows:
        text = text.replace("за сегодня", "за выбранный период")
    return text


@dp.message(Command("yesterday"))
async def yesterday_sales(message: Message) -> None:
    date_from, date_to = _yesterday_range_ms()
    await _send_premium_period_report(
        message,
        title_ru="Продажи за вчера",
        title_uz="Kechagi savdolar",
        date_from=date_from,
        date_to=date_to,
        comparison_shift_days=1,
        wait_ru="⌛ Готовлю полный отчёт за вчера...",
        wait_uz="⌛ Kechagi to‘liq hisobot tayyorlanmoqda...",
    )


@dp.message(Command("week"))
@dp.message(Command("last7"))
async def week_sales(message: Message) -> None:
    date_from, date_to = _last_7_days_range_ms()
    await _send_premium_period_report(
        message,
        title_ru="Продажи за 7 дней",
        title_uz="7 kunlik savdolar",
        date_from=date_from,
        date_to=date_to,
        comparison_shift_days=7,
        wait_ru="⌛ Готовлю полный отчёт за 7 дней...",
        wait_uz="⌛ 7 kunlik to‘liq hisobot tayyorlanmoqda...",
    )


@dp.message(Command("balance"))
async def balance(message: Message) -> None:
    date_from, date_to = _days_range_ms(30)
    await _send_premium_period_report(
        message,
        title_ru="Продажи за 30 дней",
        title_uz="30 kunlik savdo",
        date_from=date_from,
        date_to=date_to,
        comparison_shift_days=30,
        wait_ru="⌛ Загружаю продажи за 30 дней...",
        wait_uz="⌛ 30 kunlik savdo yuklanmoqda...",
    )


LOSS_PRODUCT_FILTERS = ("ALL", "ARCHIVE", "DEFECTED")
LOSS_REPORT_MAX_PAGES = max(1, int(os.getenv("LOSS_REPORT_MAX_PAGES", "50") or "50"))


def _loss_qty(row: dict[str, Any], key: str) -> int:
    return max(0, int(_num_from_value(row.get(key)) or 0))


def _loss_row_key(row: dict[str, Any]) -> str:
    """Стабильный ключ SKU для удаления дублей между фильтрами Uzum."""
    for key in ("sku_id", "barcode", "seller_item_code"):
        value = row.get(key)
        if value not in (None, "", "—"):
            return f"{key}:{value}"
    return "fallback:" + "|".join(
        str(row.get(key) or "")
        for key in ("product_id", "product_title", "sku_full_title", "sku_title")
    )


def _short_text(value: Any, limit: int = 70) -> str:
    text = " ".join(str(value or "-").split())
    if len(text) <= limit:
        return text
    return text[: limit - 1] + "…"


def _split_long_message(text: str, limit: int = 3900) -> list[str]:
    parts: list[str] = []
    current = ""
    for block in text.split("\n\n"):
        candidate = block if not current else current + "\n\n" + block
        if len(candidate) <= limit:
            current = candidate
        else:
            if current:
                parts.append(current)
            current = block
    if current:
        parts.append(current)
    return parts


async def _send_compensation_register(message: Message, *, kind: str) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    if not await require_premium_subscription(message, telegram_id):
        return
    lang = get_user_language(telegram_id)
    uz = lang == "uz"
    label = (
        "yo‘qolgan tovarlar"
        if uz and kind == "loss"
        else "brak"
        if uz
        else "потерянные товары"
        if kind == "loss"
        else "брак"
    )
    await answer_message(message, 
        f"⌛ {label.capitalize()} hisoboti tayyorlanmoqda..."
        if uz
        else f"⌛ Готовлю простой Excel-отчёт: {label}...",
        reply_markup=stock_menu_for_message(message),
    )
    try:
        stock_rows, unavailable_filters = await _load_all_time_loss_rows(
            client,
            shop_id,
            force_refresh=True,
        )
        scan_status = _loss_report_scan_status(client, shop_id)
        if (
            kind == "loss"
            and not scan_status.get("missing_data_available")
        ):
            snapshot_rows = _loss_rows_from_snapshot(
                load_product_loss_snapshot(telegram_id, shop_id)
            )
            if snapshot_rows:
                stock_rows = snapshot_rows
                scan_status["missing_data_available"] = True
                scan_status["missing_source"] = "last_known_snapshot"
                scan_status["missing_data_stale"] = True
        rows, summary = prepare_compensation_rows(stock_rows, kind=kind)
        logging.info(
            "Compensation report prepared shop=%s kind=%s rows=%s units=%s "
            "known_total=%s missing_values=%s source=%s",
            shop_id,
            kind,
            int(summary.get("rows") or 0),
            int(summary.get("quantity") or 0),
            int(round(float(summary.get("known_total") or 0))),
            int(summary.get("missing_compensation") or 0),
            str(scan_status.get("missing_source") or "unavailable"),
        )
        if not rows:
            text = _empty_loss_report_text(
                kind=kind,
                shop_id=shop_id,
                lang=lang,
                status=scan_status,
                unavailable_filters=unavailable_filters,
            )
            await answer_message(message, text, reply_markup=stock_menu_for_message(message))
            return
        stamp = datetime.now(UZT).strftime("%Y%m%d_%H%M%S")
        prefix = "Poteriannye_tovary" if kind == "loss" else "Otchet_braki"
        public_name = f"{prefix}_{shop_id}_{stamp}.xlsx"
        with private_artifact_workspace(
            telegram_id=telegram_id,
            shop_id=shop_id,
            purpose=f"compensation_{kind}",
        ) as workspace:
            output = artifact_path(workspace, public_name)
            await asyncio.to_thread(
                build_compensation_workbook,
                rows,
                output,
                kind=kind,
                lang=lang,
            )
            validate_xlsx_file(output)
            enforce_private_file(output)
            caption = (
                f"✅ {label.capitalize()}: {summary['quantity']} dona. "
                "Birinchi qatorda ustun nomlari, oxirida jami."
                if uz
                else f"✅ {label.capitalize()}: {summary['quantity']} шт. "
                "В первой строке названия столбцов, внизу итог."
            )
            if kind == "loss":
                caption += loss_report_source_note(
                    lang,
                    scan_status.get("missing_source"),
                    stale=bool(scan_status.get("missing_data_stale")),
                )
            if unavailable_filters:
                caption += (
                    "\n⚠️ Ayrim Uzum filtrlari vaqtincha ishlamadi; hisobot to‘liq bo‘lmasligi mumkin."
                    if uz
                    else "\n⚠️ Часть фильтров Uzum временно недоступна; отчёт может быть неполным."
                )
            if scan_status.get("truncated_filters"):
                caption += (
                    "\n⚠️ Sahifalar limiti tugadi; hisobot to‘liq bo‘lmasligi mumkin."
                    if uz
                    else "\n⚠️ Достигнут лимит страниц; отчёт может быть неполным."
                )
            missing_values = int(summary.get("missing_compensation") or 0)
            if missing_values:
                caption += (
                    f"\n⚠️ {missing_values} qator bo‘yicha aniq narx yoki komissiya yo‘q; summa bo‘sh."
                    if uz
                    else f"\n⚠️ В {missing_values} строках нет точной цены или комиссии; сумма оставлена пустой."
                )
            await message.answer_document(
                FSInputFile(str(output), filename=public_name),
                caption=caption,
                reply_markup=stock_menu_for_message(message),
            )
    except Exception as error:
        await send_api_error(message, error)


@dp.message(Command("lost", "missing"))
@dp.message(F.text.in_({"🧭 Потерянные", "🧭 Yo‘qolganlar", "🧭 Потерянные товары", "🧭 Yo‘qolgan tovarlar"}))
async def lost_goods(message: Message) -> None:
    await _send_compensation_register(message, kind="loss")


@dp.message(Command("defects", "damage", "defect_report"))
@dp.message(F.text.in_({"🧪 Брак", "🧪 Brak"}))
async def defect_goods(message: Message) -> None:
    await _send_compensation_register(message, kind="damage")


@dp.message(Command("loss_documents", "claim_documents", "compensation_documents"))
@dp.message(F.text.in_({
    "📑 Претензии",
    "📑 Pretenziyalar",
    "📑 Документы по потерям",
    "📑 Yo‘qotish hujjatlari",
}))
async def loss_claim_documents(message: Message, state: FSMContext) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    if not await require_premium_subscription(message, telegram_id):
        return
    lang = get_user_language(telegram_id)
    seller_details = get_claim_profile(telegram_id)
    if not claim_profile_complete(seller_details):
        await answer_message(message, 
            (
                "🧾 Pretenziya uchun sotuvchi rekvizitlari hali to‘ldirilmagan. "
                "Ularni bir marta kiriting — hujjatlar avtomatik tayyorlanadi."
                if lang == "uz"
                else "🧾 Для претензии ещё не заполнены реквизиты продавца. "
                "Введите их один раз — дальше документы будут заполняться автоматически."
            ),
            reply_markup=settings_menu_for_message(message),
        )
        await start_claim_profile_flow(message, state, return_to_claims=True)
        return
    await answer_message(message, 
        "⌛ Yo‘qotish va brak bo‘yicha Excel reyestrlari hamda tayyor PDF pretenziyalar yaratilmoqda..."
        if lang == "uz"
        else "⌛ Готовлю простые Excel-реестры и готовые PDF-претензии по потерям и браку...",
        reply_markup=stock_menu_for_message(message),
 
... 581669 bytes omitted ...

            if trial
            else "⚙️ <b>Sozlamalar</b>\n\nXabarnomalar, do‘konlar, moliya va Uzum ulanishini shu yerda boshqaring."
        )
    else:
        text = (
            "⚙️ <b>Настройки демо-доступа</b>\n\nЗдесь можно настроить уведомления о продажах, магазины и подключение Uzum."
            if trial
            else "⚙️ <b>Настройки</b>\n\nУведомления, магазины, финансы и подключение Uzum собраны здесь."
        )
    await answer_message(message, text, reply_markup=settings_menu_for_message(message))


@dp.message(F.text == "⭐ Отзывы")
@dp.message(F.text == "⭐ Sharhlar")
async def button_reviews(message: Message) -> None:
    await reviews(message)


@dp.message(F.text == "📈 Сводка")
@dp.message(F.text == "📈 Сводка FBO/FBS")
async def button_dashboard(message: Message) -> None:
    await dashboard(message)


@dp.message(F.text == "📊 Сводка заказов")
@dp.message(F.text == "📊 Сводка FBS/DBS")
async def button_orders_summary(message: Message) -> None:
    await orders_summary(message)


@dp.message(F.text == "💰 Продажи Finance")
async def button_sales(message: Message) -> None:
    await sales(message)


@dp.message(F.text == "📦 Все товары")
async def button_products(message: Message) -> None:
    await products(message)


@dp.message(F.text == "📊 Все остатки")
async def button_stock(message: Message) -> None:
    await stock(message)


@dp.message(F.text == "🏬 Остатки FBO")
async def button_fbo_stock(message: Message) -> None:
    await fbo(message)


@dp.message(F.text == "🚚 Остатки FBS/DBS")
async def button_fbs_stock(message: Message) -> None:
    await fbs(message)


@dp.message(F.text == "🛒 Новые заказы")
@dp.message(F.text == "🛒 FBS/DBS заказы")
async def button_orders(message: Message) -> None:
    await orders(message)


@dp.message(F.text == "📊 Excel hisobot")
@dp.message(F.text == "📊 Excel отчёт")
@dp.message(F.text == "📊 Excel-отчёт")
@dp.message(F.text == "📄 Excel-отчёт")
@dp.message(F.text == "📊 To‘liq Excel")
@dp.message(F.text == "📊 Полный Excel")
@dp.message(F.text == "📊 30 kunlik Excel")
@dp.message(F.text == "📊 Excel за 30 дней")
async def button_excel_report(message: Message) -> None:
    await report_excel(message)


@dp.message(F.text == "📄 PDF-отчёт")
@dp.message(F.text == "📄 PDF hisobot")
@dp.message(F.text == "📄 To‘liq PDF")
@dp.message(F.text == "📄 Полный PDF")
@dp.message(F.text == "📄 30 kunlik PDF")
@dp.message(F.text == "📄 PDF за 30 дней")
async def button_pdf_report(message: Message) -> None:
    await seller_pdf_report_menu(message)


@dp.message(F.text == "⚙️ Статус")
async def button_status(message: Message) -> None:
    await status(message)


@dp.message(F.text == "🏪 Do‘konlar")
@dp.message(F.text == "🏪 Магазины")
async def button_shops(message: Message) -> None:
    await shops(message)


@dp.message(F.text == "🔔 Новые заказы")
@dp.message(F.text == "🔔 FBS/DBS новые заказы")
async def button_notify_status(message: Message) -> None:
    await notify_status(message)


@dp.message(F.text == "💸 Новые продажи")
@dp.message(F.text == "💸 Продажи Finance")
@dp.message(F.text == "💸 Уведомления о продажах")
@dp.message(F.text == "💸 Savdo xabarlari")
async def button_sales_notify_status(message: Message) -> None:
    if str(message.text or "") in {"💸 Уведомления о продажах", "💸 Savdo xabarlari"}:
        await sales_mode_screen(message)
    else:
        await sales_notify_status(message)


@dp.message(F.text == "📦 Изменение остатков")
@dp.message(F.text == "📦 Изменение FBO/FBS")
@dp.message(F.text == "📦 FBO/FBS движение")
@dp.message(F.text == "📦 FBO/FBS движение остатков")
async def button_stock_change_notify_status(message: Message) -> None:
    await stock_change_notify_status(message)


@dp.message(F.text == "📉 Низкие остатки")
@dp.message(F.text == "📉 Низкие остатки FBO/FBS")
async def button_lowstock_notify_status(message: Message) -> None:
    await lowstock_notify_status(message)


@dp.message(F.text == "❌ Нет в наличии")
async def button_outofstock_notify_status(message: Message) -> None:
    await outofstock_notify_status(message)


# --- PRO FEATURES: multi-shop, analytics, reports, reminders ---
def _shop_id_from_any(shop: Any) -> int | None:
    if isinstance(shop, dict):
        for key in ("shopId", "shop_id", "id", "value"):
            value = shop.get(key)
            try:
                if value not in (None, ""):
                    return int(value)
            except Exception as suppressed_error:
                logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
        for value in shop.values():
            if isinstance(value, dict):
                found = _shop_id_from_any(value)
                if found is not None:
                    return found
    else:
        for attr in ("shop_id", "shopId", "id"):
            value = getattr(shop, attr, None)
            try:
                if value not in (None, ""):
                    return int(value)
            except Exception as suppressed_error:
                logging.debug("Best-effort operation skipped error=%s", type(suppressed_error).__name__)
    return None


def _shop_name_from_any(shop: Any) -> str:
    if isinstance(shop, dict):
        value = pick(shop, "title", "name", "shopName", "storeName", "legalName", "displayName")
        if value not in (None, ""):
            return str(value)
        for v in shop.values():
            if isinstance(v, dict):
                nested = _shop_name_from_any(v)
                if nested != "":
                    return nested
    return ""


async def _user_shop_list(telegram_id: int, client: UzumClient | None = None) -> list[dict[str, Any]]:
    shops_raw = db.list_shops(telegram_id) or []
    if not shops_raw and client is not None:
        try:
            data = await client.get_shops()
            items = extract_items(data)
            encrypted = db.get_encrypted_token(telegram_id)
            if encrypted and items:
                db.save_connection(telegram_id, encrypted, items)
                ensure_api_connection_modes(telegram_id, items)
                _clear_verified_uzum_access(cipher.decrypt(encrypted), items)
                try:
                    activate_demo_after_connection(
                        telegram_id,
                        cipher.decrypt(encrypted),
                        items,
                    )
                except Exception:
                    logging.exception(
                        "Demo identifier refresh failed user=%s",
                        telegram_id,
                    )
            shops_raw = db.list_shops(telegram_id) or items
        except Exception:
            shops_raw = []

    result: list[dict[str, Any]] = []
    seen: set[int] = set()
    for item in shops_raw:
        sid = _shop_id_from_any(item)
        if sid is None or sid in seen:
            continue
        seen.add(sid)
        result.append({"shop_id": sid, "name": _shop_name_from_any(item), "raw": item})
    return result


def _stock_row_title(row: dict[str, Any]) -> str:
    value = pick(row, "productTitle", "product_title")
    if value in (None, ""):
        value = _deep_pick_value(row, ("productTitle", "productName"))
    if value in (None, ""):
        generic = pick(row, "title", "name")
        sku_value = pick(row, "skuTitle", "sku_title", "sku_full_title")
        if _distinct_sku_for_display(sku_value, generic):
            value = generic
    return " ".join(str(value or "—").split())


def _stock_row_sku(row: dict[str, Any]) -> str:
    value = pick(row, "sku", "skuId", "sku_id", "barcode", "offerId", "shopSku")
    if value in (None, ""):
        value = _deep_pick_value(row, ("sku", "skuId", "barcode", "offerId"))
    return str(value or "")


def _stock_row_total(row: dict[str, Any]) -> int:
    value = _num_from_value(pick(row, "total", "quantity", "available", "stock", "qty"))
    if value is None:
        value = _deep_pick_number(row, ("total", "quantity", "available", "stock", "qty"))
    return int(value or 0)


def _stock_row_price(row: dict[str, Any]) -> float:
    value = _num_from_value(pick(row, "sellPrice", "price", "purchasePrice", "oldPrice"))
    if value is None:
        value = _deep_pick_number(row, ("sellPrice", "price", "purchasePrice", "oldPrice"))
    return float(value or 0.0)


def _match_key(kind: str, value: Any) -> str | None:
    if isinstance(value, dict):
        value = pick(value, "id", "value", "title", "name", "code")
    if isinstance(value, (list, tuple, set, dict)):
        return None
    normalized = " ".join(str(value or "").strip().lower().split())
    if not normalized or normalized in {"-", "—", "none", "null", "0"}:
        return None
    return f"{kind}:{normalized}"


def _unique_stock_match_keys(stock_rows: list[dict[str, Any]]) -> list[set[str]]:
    """Only keep aliases that identify one SKU within the current shop.

    A product title can be shared by several size/color variants.  Matching a
    sale by that non-unique title would incorrectly give the same sale to every
    variant and inflate the forecast.
    """
    all_keys = [_stock_match_keys(row) for row in stock_rows]
    counts: dict[str, int] = {}
    for keys in all_keys:
        for key in keys:
            counts[key] = counts.get(key, 0) + 1
    return [{key for key in keys if counts.get(key) == 1} for keys in all_keys]


def _merge_noorza_stats(stats_list: list[dict[str, Any]]) -> dict[str, Any]:
    result = {
        "rows": 0.0,
        "orders": 0.0,
        "cancelled": 0.0,
        "returned_rows": 0.0,
        "units": 0.0,
        "returns": 0.0,
        "revenue": 0.0,
        "commission": 0.0,
        "logistics": 0.0,
        "payout_total": 0.0,
        "withdrawn": 0.0,
        "left_to_withdraw": 0.0,
        "statuses": {},
    }
    statuses: dict[str, int] = {}
    products: dict[str, dict[str, Any]] = {}
    for stats in stats_list:
        for key in ("rows", "orders", "cancelled", "returned_rows", "units", "returns", "revenue", "commission", "logistics", "payout_total", "withdrawn", "left_to_withdraw"):
            result[key] = float(result.get(key) or 0) + float(stats.get(key) or 0)
        for status, count in (stats.get("statuses") or {}).items():
            statuses[str(status)] = statuses.get(str(status), 0) + int(count or 0)
        for product in stats.get("top_products") or []:
            key = " ".join(str(product.get("title") or "—").casefold().split())
            entry = products.setdefault(key, {
                "title": product.get("title"),
                "qty": 0.0,
                "revenue": 0.0,
                "payout": 0.0,
            })
            for field in ("qty", "revenue", "payout"):
                entry[field] = float(entry.get(field) or 0) + float(product.get(field) or 0)
    result["statuses"] = statuses
    revenue = float(result.get("revenue") or 0)
    orders = float(result.get("orders") or 0)
    units = float(result.get("units") or 0)
    total_outcomes = float(result.get("rows") or 0) + float(result.get("cancelled") or 0) + float(result.get("returned_rows") or 0)
    result["average_order"] = revenue / max(1.0, orders)
    result["average_unit"] = revenue / max(1.0, units)
    result["commission_rate"] = float(result.get("commission") or 0) / revenue if revenue > 0 else 0.0
    result["logistics_rate"] = float(result.get("logistics") or 0) / revenue if revenue > 0 else 0.0
    result["cancellation_rate"] = float(result.get("cancelled") or 0) / max(1.0, total_outcomes)
    result["top_products"] = sorted(products.values(), key=lambda value: float(value.get("revenue") or 0), reverse=True)[:5]
    return result


def _format_all_shops_balance(days_title: str, shops_count: int, stats: dict[str, Any], per_shop: list[str]) -> str:
    text = (
        f"🌐 <b>Баланс по всем магазинам {escape(days_title)}</b>\n\n"
        f"🏪 Магазинов: <b>{shops_count}</b>\n"
        f"🛒 Заказов: <b>{int(stats.get('orders') or 0)}</b>\n"
        f"🧾 Позиций: <b>{int(stats['rows'])}</b>\n"
        f"📦 Товаров продано: <b>{float(stats['units']):.0f} шт.</b>\n"
        f"❌ Отмен: <b>{int(stats.get('cancelled') or 0)}</b>\n"
        f"↩️ Возвратов: <b>{float(stats['returns']):.0f} шт.</b>\n\n"
        f"💵 Выручка: <b>{_format_money(float(stats['revenue']))}</b>\n"
        f"🏷 Комиссия Uzum: <b>{_format_money(float(stats['commission']))}</b>\n"
        f"🚚 Логистика: <b>{_format_money(float(stats['logistics']))}</b>\n\n"
        f"✅ К выплате: <b>{_format_money(float(stats['payout_total']))}</b>\n"
        f"💳 Уже выведено: <b>{_format_money(float(stats['withdrawn']))}</b>\n"
        f"🧾 Остаток к выплате: <b>{_format_money(float(stats['left_to_withdraw']))}</b>"
    )
    if per_shop:
        text += "\n\n<b>🏪 По магазинам:</b>\n" + "\n".join(per_shop[:20])
    return text


async def _all_shops_finance_stats(
    telegram_id: int,
    client: UzumClient,
    date_from: int,
    date_to: int,
    *,
    respect_access_pause: bool = False,
) -> tuple[dict[str, Any], list[str], int]:
    lang = get_user_language(telegram_id)
    shops_list = await _user_shop_list(telegram_id, client)
    if not shops_list:
        default_shop = db.get_default_shop_id(telegram_id)
        if default_shop:
            shops_list = [{"shop_id": int(default_shop), "name": "", "raw": {}}]
    stats_list: list[dict[str, Any]] = []
    per_shop: list[str] = []
    access_blocked = 0
    for shop in shops_list:
        sid = int(shop["shop_id"])
        access_group = _access_group_for_client(client, sid, [telegram_id])
        if (
            respect_access_pause
            and _watcher_access_is_paused("Scheduled finance report", access_group)
        ):
            access_blocked += 1
            per_shop.append(
                f"• <code>{sid}</code>: kirish vaqtincha to‘xtatilgan"
                if lang == "uz"
                else f"• <code>{sid}</code>: доступ временно приостановлен"
            )
            continue
        try:
            rows, _, _ = await _load_finance_range_flexible(client, sid, date_from, date_to)
            stats = _build_noorza_today_stats(rows)
            stats_list.append(stats)
            if respect_access_pause:
                _watcher_access_resume("Scheduled finance report", access_group)
            name = f" — {escape(shop['name'])}" if shop.get("name") else ""
            if lang == "uz":
                per_shop.append(
                    f"• <code>{sid}</code>{name}: {_format_money(float(stats['revenue']))}, "
                    f"{float(stats['units']):.0f} dona, to‘lovga {_format_money(float(stats['payout_total']))}"
                )
            else:
                per_shop.append(
                    f"• <code>{sid}</code>{name}: {_format_money(float(stats['revenue']))}, "
                    f"{float(stats['units']):.0f} шт., к выплате {_format_money(float(stats['payout_total']))}"
                )
            await asyncio.sleep(0.2)
        except Exception as e:
            if respect_access_pause and (
                _uzum_access_error_kind(e) or _is_uzum_rate_limit_error(e)
            ):
                await _handle_watcher_api_failure(
                    "Scheduled finance report",
                    access_group,
                    e,
                )
                if _uzum_access_error_kind(e):
                    access_blocked += 1
            else:
                logging.exception("All shops balance: failed for shop=%s", sid)
            per_shop.append(
                f"• <code>{sid}</code>: "
                + (
                    "API vaqtincha mavjud emas"
                    if lang == "uz"
                    else "API временно недоступен"
                )
            )
    if respect_access_pause and shops_list and access_blocked >= len(shops_list):
        raise BackgroundUzumAccessPaused(
            "All connected shops are paused after Uzum access denial"
        )
    return _merge_noorza_stats(stats_list), per_shop, len(shops_list)


async def _all_shops_business_stats(
    telegram_id: int,
    client: UzumClient,
    date_from: int,
    date_to: int,
    *,
    days: int,
) -> tuple[dict[str, Any], list[dict[str, Any]], int]:
    """Build one honest profit view for every connected shop.

    Finance, product costs and marketplace expenses are isolated per shop.
    A failed shop remains visible in the result instead of silently lowering
    the aggregate.  Cost is read only from Uzum ``purchasePrice`` cache.
    """
    shops_list = await _user_shop_list(telegram_id, client)
    if not shops_list:
        default_shop = db.get_default_shop_id(telegram_id)
        if default_shop:
            shops_list = [{"shop_id": int(default_shop), "name": "", "raw": {}}]

    stats_list: list[dict[str, Any]] = []
    per_shop: list[dict[str, Any]] = []
    for shop in shops_list:
        sid = int(shop["shop_id"])
        result: dict[str, Any] = {
            "shop_id": sid,
            "name": str(shop.get("name") or ""),
            "error": None,
        }
        try:
            rows, _, _ = await _load_finance_range_flexible(
                client,
                sid,
                date_from,
                date_to,
            )
            stats = _build_noorza_today_stats(rows)
            stats_list.append(stats)

            cost_cache_stale = False
            try:
                cost_status = await sync_uzum_sku_financials(
                    client,
                    telegram_id,
                    sid,
                )
                cost_cache_stale = bool(cost_status.get("stale"))
            except Exception:
                cost_cache_stale = True
                logging.exception(
                    "All shops business: Uzum purchasePrice sync failed shop=%s",
                    sid,
                )

            settings = ensure_finance_settings(telegram_id, sid)
            costs = get_unit_cost_map(telegram_id, sid)
            products = _build_unit_rows_from_finance(
                rows,
                costs,
                tax_percent=float(settings.get("tax_percent") or 0),
            )
            cost_summary = _profit_summary_from_unit_rows(products, stats)
            expense_summary = await load_uzum_expense_summary(
                client,
                sid,
                date_from,
                date_to,
            )
            business = calculate_business_profit(
                cost_summary,
                stats,
                settings,
                days=days,
                uzum_expenses=expense_summary,
            )
            if cost_cache_stale:
                business["complete"] = False
            result.update(
                {
                    "stats": stats,
                    "cost_summary": cost_summary,
                    "business": business,
                    "cost_cache_stale": cost_cache_stale,
                }
            )
        except Exception as error:
            result["error"] = str(error)
            logging.exception("All shops business: failed for shop=%s", sid)
        per_shop.append(result)
        await asyncio.sleep(0.15)

    totals = _merge_noorza_stats(stats_list)
    successful = [row for row in per_shop if not row.get("error")]
    businesses = [dict(row.get("business") or {}) for row in successful]
    cost_summaries = [dict(row.get("cost_summary") or {}) for row in successful]
    total_revenue = float(totals.get("revenue") or 0)
    known_revenue = sum(float(row.get("known_revenue") or 0) for row in cost_summaries)
    coverage = known_revenue / total_revenue if total_revenue > 0 else 0.0
    totals.update(
        {
            "cost_total": sum(float(row.get("cost_total") or 0) for row in businesses),
            "known_profit": sum(float(row.get("known_profit") or 0) for row in businesses),
            "calculation_revenue": sum(
                float(row.get("calculation_revenue") or 0) for row in businesses
            ),
            "calculation_payout": sum(
                float(row.get("calculation_payout") or 0) for row in businesses
            ),
            "calculation_commission": sum(
                float(row.get("calculation_commission") or 0) for row in businesses
            ),
            "calculation_logistics": sum(
                float(row.get("calculation_logistics") or 0) for row in businesses
            ),
            "other_payout_deductions": sum(
                float(row.get("other_payout_deductions") or 0) for row in businesses
            ),
            "payout_adjustment": sum(
                float(row.get("payout_adjustment") or 0) for row in businesses
            ),
            "tax_expense": sum(float(row.get("tax_expense") or 0) for row in businesses),
            "uzum_expense_total": sum(
                float(row.get("uzum_expense_total") or 0) for row in businesses
            ),
            "uzum_expense_deductions": sum(
                float(row.get("uzum_expense_deductions") or 0) for row in businesses
            ),
            "uzum_expense_refunds": sum(
                float(row.get("uzum_expense_refunds") or 0) for row in businesses
            ),
            "external_expense_total": sum(
                float(row.get("advertising_expense") or 0)
                + float(row.get("storage_expense") or 0)
                + float(row.get("other_expense") or 0)
                for row in businesses
            ),
            "net_profit": sum(float(row.get("net_profit") or 0) for row in businesses),
            "coverage": max(0.0, min(1.0, coverage)),
            "missing_count": sum(
                int(row.get("missing_count") or 0) for row in businesses
            ),
            "expenses_available": bool(successful)
            and all(bool(row.get("uzum_expenses_available")) for row in businesses),
            "complete": len(successful) == len(shops_list)
            and bool(successful)
            and all(bool(row.get("complete")) for row in businesses),
            "successful_shops": len(successful),
            "failed_shops": max(0, len(shops_list) - len(successful)),
        }
    )
    return totals, per_shop, len(shops_list)


def _format_all_shops_business(
    telegram_id: int,
    *,
    days: int,
    shops_count: int,
    totals: dict[str, Any],
    per_shop: list[dict[str, Any]],
) -> str:
    lang = get_user_language(telegram_id)
    uz = normalize_lang(lang) == "uz"
    complete = bool(totals.get("complete"))
    coverage = float(totals.get("coverage") or 0)
    result_label = (
        "Sof foyda"
        if uz and complete
        else "Ma’lum ma’lumotlar bo‘yicha natija"
        if uz
        else "Чистая прибыль"
        if complete
        else "Результат по известным данным"
    )
    if uz:
        lines = [
            f"🌐 <b>Barcha do‘konlar — {days} kun</b>",
            f"🏪 Do‘konlar: <b>{shops_count}</b>",
            "",
            f"🛒 Buyurtma: <b>{int(totals.get('orders') or 0)}</b> | 📦 Sotildi: <b>{float(totals.get('units') or 0):.0f}</b>",
            f"❌ Bekor: <b>{int(totals.get('cancelled') or 0)}</b> | ↩️ Qaytarish: <b>{float(totals.get('returns') or 0):.0f}</b>",
            "",
            *_format_profit_bridge_lines(totals, lang=lang),
            f"📌 Tannarx qamrovi: <b>{coverage * 100:.1f}%</b>",
        ]
    else:
        lines = [
            f"🌐 <b>Все магазины — {days} дней</b>",
            f"🏪 Магазинов: <b>{shops_count}</b>",
            "",
            f"🛒 Заказов: <b>{int(totals.get('orders') or 0)}</b> | 📦 Продано: <b>{float(totals.get('units') or 0):.0f}</b>",
            f"❌ Отмен: <b>{int(totals.get('cancelled') or 0)}</b> | ↩️ Возвратов: <b>{float(totals.get('returns') or 0):.0f}</b>",
            "",
            *_format_profit_bridge_lines(totals, lang=lang),
            f"📌 Покрытие себестоимостью: <b>{coverage * 100:.1f}%</b>",
        ]

    if not complete:
        warning_parts: list[str] = []
        missing = int(totals.get("missing_count") or 0)
        if missing:
            warning_parts.append(
                f"Uzum purchasePrice bermagan SKU: {missing}"
                if uz
                else f"SKU без purchasePrice от Uzum: {missing}"
            )
        if not bool(totals.get("expenses_available")):
            warning_parts.append(
                "Uzum xarajatlari to‘liq olinmadi"
                if uz
                else "расходы Uzum загружены не полностью"
            )
        if int(totals.get("failed_shops") or 0):
            warning_parts.append(
                f"API xatosi bo‘lgan do‘konlar: {int(totals['failed_shops'])}"
                if uz
                else f"магазинов с ошибкой API: {int(totals['failed_shops'])}"
            )
        if warning_parts:
            lines.extend(["", "⚠️ " + "; ".join(warning_parts) + "."])

    lines.extend(["", "<b>🏪 Do‘konlar bo‘yicha:</b>" if uz else "<b>🏪 По магазинам:</b>"])
    for row in per_shop[:20]:
        sid = int(row.get("shop_id") or 0)
        name = escape(_short_text(str(row.get("name") or ""), 45))
        name_part = f" — {name}" if name else ""
        if row.get("error"):
            lines.append(
                f"• <code>{sid}</code>{name_part}: API xatosi"
                if uz
                else f"• <code>{sid}</code>{name_part}: ошибка API"
            )
            continue
        stats = dict(row.get("stats") or {})
        business = dict(row.get("business") or {})
        shop_complete = bool(business.get("complete"))
        shop_label = (
            "sof foyda"
            if uz and shop_complete
            else "ma’lum natija"
            if uz
            else "чистая прибыль"
            if shop_complete
            else "известный результат"
        )
        lines.append(
            f"• <code>{sid}</code>{name_part}: {_format_money(float(stats.get('revenue') or 0))}, "
            f"{shop_label} <b>{_format_money(float(business.get('net_profit') or 0))}</b>, "
            f"{float(business.get('coverage') or 0) * 100:.0f}%"
        )

    lines.extend(
        [
            "",
            (
                "ℹ️ Tannarx faqat Uzum purchasePrice’dan olinadi; yetishmagan qiymatlar taxmin qilinmaydi."
                if uz
                else "ℹ️ Себестоимость берётся только из Uzum purchasePrice; отсутствующие значения не подставляются."
            ),
        ]
    )
    return "\n".join(lines)


@dp.message(Command("balance_all", "all_balance", "allshops", "all_shops"))
async def balance_all_shops(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(message, 
            "Сначала подключите Uzum в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=main_menu_for_user(telegram_id),
        )
        return
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        "⌛ Barcha do‘konlar bo‘yicha savdo, tannarx va xarajatlar hisoblanmoqda..."
        if normalize_lang(lang) == "uz"
        else "⌛ Считаю продажи, себестоимость и расходы по всем магазинам...",
        reply_markup=menu_for_message(message),
    )
    try:
        date_from, date_to = _days_range_ms(30)
        totals, per_shop, shops_count = await _all_shops_business_stats(
            telegram_id,
            client,
            date_from,
            date_to,
            days=30,
        )
        await answer_message(message, 
            _format_all_shops_business(
                telegram_id,
                days=30,
                shops_count=shops_count,
                totals=totals,
                per_shop=per_shop,
            ),
            reply_markup=menu_for_message(message),
        )
    except Exception as e:
        await send_api_error(message, e)


def _finance_product_title(item: dict[str, Any]) -> str:
    """Prefer the product-card name over a variant/SKU title."""
    for field in ("productTitle", "productName"):
        value = _deep_pick_value(item, (field,))
        if isinstance(value, dict):
            value = pick(value, "title", "name", "value")
        text = " ".join(str(value or "").split())
        if text and text not in {"-", "—"}:
            return text
    return _finance_title(item)


def _finance_product_group_key(item: dict[str, Any], title: str) -> str:
    for field in ("productId", "product_id"):
        value = _deep_pick_value(item, (field,))
        if isinstance(value, dict):
            value = pick(value, "id", "value")
        normalized = " ".join(str(value or "").split())
        if normalized and normalized not in {"0", "-", "—"}:
            return f"product:{normalized.casefold()}"
    return f"title:{' '.join(str(title or '').casefold().split())}"


async def _top_products_for_shop(client: UzumClient, shop_id: int, days: int) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    date_from, date_to = _days_range_ms(days)
    rows, _ = await _load_finance_orders(client, shop_id, date_from_ms=date_from, date_to_ms=date_to, max_pages=5, page_size=100)
    groups: dict[str, dict[str, Any]] = {}
    for item in rows:
        status = _finance_status(item)
        if _is_cancelled_status(status) or _is_returned_status(status):
            continue
        title = _finance_product_title(item)
        key = _finance_product_group_key(item, title)
        variant = _finance_sku_title(item)
        entry = groups.setdefault(
            key,
            {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "payout": 0.0,
                "_variants": set(),
            },
        )
        if variant and variant not in {"-", "—"}:
            entry["_variants"].add(variant.casefold())
        gross = _finance_gross_revenue(item)
        commission = _finance_commission(item)
        logistics = _finance_logistics(item)
        payout_direct = _finance_payout_direct(item)
        payout = payout_direct if payout_direct is not None else max(0.0, gross - commission - logistics)
        entry["qty"] += _finance_qty(item)
        entry["revenue"] += gross
        entry["payout"] += max(0.0, payout)
    top: list[dict[str, Any]] = []
    for entry in groups.values():
        variants = entry.pop("_variants")
        entry["variant_count"] = max(1, len(variants))
        top.append(entry)
    top.sort(key=lambda x: float(x.get("revenue") or 0), reverse=True)
    return top, _build_noorza_today_stats(rows)


@dp.message(Command("top", "top_products"))
async def top_products(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    _, client, shop_id = req
    telegram_id = message.from_user.id if message.from_user else 0
    lang = get_user_language(telegram_id)
    days = TOP_PRODUCTS_DAYS
    await answer_message(message, f"⌛ {days} kunlik top tovarlarni hisoblayapman..." if lang == "uz" else f"⌛ Считаю топ товаров за {days} дней...", reply_markup=sales_menu_for_message(message))
    try:
        top, stats = await _top_products_for_shop(client, shop_id, days)
        if not top:
            text = f"🏆 <b>{days} kunlik top tovarlar</b>\n🏪 Do‘kon: <code>{shop_id}</code>\n\nSavdolar topilmadi." if lang == "uz" else f"🏆 <b>Топ товаров за {days} дней</b>\n🏪 Магазин: <code>{shop_id}</code>\n\nПродаж не найдено."
            await answer_message(message, text, reply_markup=sales_menu_for_message(message))
            return
        title = f"🏆 <b>{days} kunlik top tovarlar</b>" if lang == "uz" else f"🏆 <b>Топ товаров за {days} дней</b>"
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            f"🛍 Tovarlar: <b>{len(top)}</b>" if lang == "uz" else f"🛍 Товаров: <b>{len(top)}</b>",
            f"📦 Sotilgan: <b>{float(stats['units']):.0f} dona</b>" if lang == "uz" else f"📦 Всего продано: <b>{float(stats['units']):.0f} шт.</b>",
            f"💵 Tushum: <b>{_format_money(float(stats['revenue']))}</b>" if lang == "uz" else f"💵 Выручка: <b>{_format_money(float(stats['revenue']))}</b>",
        ]
        items: list[str] = []
        for idx, item in enumerate(top, start=1):
            title_item = escape(_short_text(item.get("title"), 110))
            variant_count = max(1, int(item.get("variant_count") or 1))
            variants_line = (
                f"\n🎨 Variantlar: <b>{variant_count}</b>"
                if lang == "uz" and variant_count > 1
                else f"\n🎨 Вариантов: <b>{variant_count}</b>"
                if lang != "uz" and variant_count > 1
                else ""
            )
            if lang == "uz":
                items.append(
                    f"{idx}. <b>{title_item}</b>{variants_line}\n"
                    f"🔢 Soni: <b>{float(item.get('qty') or 0):.0f} dona</b> | "
                    f"💵 Tushum: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
                    f"✅ To‘lovga: <b>{_format_money(float(item.get('payout') or 0))}</b>"
                )
            else:
                items.append(
                    f"{idx}. <b>{title_item}</b>{variants_line}\n"
                    f"🔢 Продано: <b>{float(item.get('qty') or 0):.0f} шт.</b> | "
                    f"💵 Выручка: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
                    f"✅ К выплате: <b>{_format_money(float(item.get('payout') or 0))}</b>"
                )
        await send_paginated_list(message, kind="top", title=title, summary=summary, items=items, section="sales", reply_markup=sales_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


@dp.message(Command("deadstock", "no_sales", "stuck"))
async def dead_stock(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    _, client, shop_id = req
    telegram_id = message.from_user.id if message.from_user else 0
    lang = get_user_language(telegram_id)
    days = DEAD_STOCK_DAYS
    await answer_message(message, f"⌛ {days} kun sotilmagan tovarlarni qidiryapman..." if lang == "uz" else f"⌛ Ищу товары с остатком, но без продаж за {days} дней...", reply_markup=sales_menu_for_message(message))
    try:
        date_from, date_to = _days_range_ms(days)
        sales_rows, _ = await _load_finance_orders(client, shop_id, date_from_ms=date_from, date_to_ms=date_to, max_pages=5, page_size=100)
        sold_keys: set[str] = set()
        for item in sales_rows:
            if not _is_cancelled_status(_finance_status(item)):
                sold_keys.update(_sale_match_keys(item))
        stock_rows = await load_sku_rows(client, shop_id, max_pages=50)
        candidates: list[dict[str, Any]] = []
        for row in stock_rows:
            if not stock_sale_eligible(row):
                continue
            total = int(stock_sellable_quantity(row))
            if total <= 0:
                continue
            keys = _stock_match_keys(row)
            if keys and not keys.intersection(sold_keys):
                price = _stock_row_price(row)
                candidates.append({"row": row, "total": total, "price": price, "value": total * price})
        candidates.sort(key=lambda x: float(x.get("value") or 0), reverse=True)
        if not candidates:
            text = f"🐢 <b>{days} kun sotilmagan tovarlar</b>\n🏪 Do‘kon: <code>{shop_id}</code>\n\nQoldiqda turib sotilmayotgan tovarlar topilmadi." if lang == "uz" else f"🐢 <b>Товары без продаж за {days} дней</b>\n🏪 Магазин: <code>{shop_id}</code>\n\nНе нашёл товаров с остатком и нулевыми продажами."
            await answer_message(message, text, reply_markup=sales_menu_for_message(message))
            return
        total_value = sum(float(x.get("value") or 0) for x in candidates)
        title = f"🐢 <b>{days} kun sotilmagan tovarlar</b>" if lang == "uz" else f"🐢 <b>Товары без продаж за {days} дней</b>"
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            f"📦 Pozitsiyalar: <b>{len(candidates)}</b>" if lang == "uz" else f"📦 Позиций: <b>{len(candidates)}</b>",
            f"💰 Taxminan muzlagan summa: <b>{_format_money(total_value)}</b>" if lang == "uz" else f"💰 Примерно заморожено: <b>{_format_money(total_value)}</b>",
        ]
        items: list[str] = []
        for idx, item in enumerate(candidates, start=1):
            row = item["row"]
            title_item = escape(_short_text(_stock_row_title(row), 85))
            sku = escape(_short_text(_stock_row_sku(row), 60))
            sku_line = f"\n🔖 SKU: <code>{sku}</code>" if sku else ""
            if lang == "uz":
                items.append(f"{idx}. <b>{title_item}</b>{sku_line}\n📦 Sotuvga mavjud: <b>{int(item['total'])} dona</b> | 💵 Narx: {_format_money(float(item['price']))} | 💰 Summa: <b>{_format_money(float(item['value']))}</b>")
            else:
                items.append(f"{idx}. <b>{title_item}</b>{sku_line}\n📦 Доступный остаток: <b>{int(item['total'])} шт.</b> | 💵 Цена: {_format_money(float(item['price']))} | 💰 Сумма: <b>{_format_money(float(item['value']))}</b>")
        await send_paginated_list(message, kind="dead", title=title, summary=summary, items=items, section="sales", reply_markup=sales_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


def build_replenishment_plan(
    stock_rows: list[dict[str, Any]],
    sales_rows: list[dict[str, Any]],
    settings: dict[str, Any],
    *,
    now: datetime | None = None,
) -> list[dict[str, Any]]:
    """Build a seller-facing replenishment plan from 7/14/30-day velocity."""
    now_local = now or datetime.now(UZT)
    if now_local.tzinfo is None:
        now_local = now_local.replace(tzinfo=UZT)
    else:
        now_local = now_local.astimezone(UZT)

    velocity: dict[str, dict[int, float]] = {}
    for item in sales_rows:
        status = _finance_status(item)
        if _is_cancelled_status(status) or _is_returned_status(status):
            continue
        qty = max(0.0, float(_finance_qty(item)))
        if qty <= 0:
            continue
        dt = _finance_datetime_for_report(item)
        if dt is not None:
            dt_local = dt.replace(tzinfo=UZT) if dt.tzinfo is None else dt.astimezone(UZT)
            age_days = max(0.0, (now_local - dt_local).total_seconds() / 86400.0)
        else:
            age_days = None
        windows = (7, 14, 30) if age_days is None else tuple(day for day in (7, 14, 30) if age_days <= day)
        for key in _sale_match_keys(item):
            bucket = velocity.setdefault(key, {7: 0.0, 14: 0.0, 30: 0.0})
            for day in windows:
                bucket[day] += qty

    unique_keys_by_row = _unique_stock_match_keys(stock_rows)

    threshold = max(0, int(settings.get("low_stock_threshold") or LOW_STOCK_THRESHOLD))
    lead_days = max(0, int(settings.get("lead_time_days") or 0))
    safety_days = max(0, int(settings.get("safety_days") or 0))
    target_days = max(1, int(settings.get("target_cover_days") or 30))
    plan: list[dict[str, Any]] = []

    for row, keys in zip(stock_rows, unique_keys_by_row):
        if not stock_sale_eligible(row):
            continue
        total = max(0, int(stock_sellable_quantity(row)))
        quantities = {
            day: max([velocity.get(key, {}).get(day, 0.0) for key in keys] or [0.0])
            for day in (7, 14, 30)
        }
        avg_7 = quantities[7] / 7.0
        avg_14 = quantities[14] / 14.0
        avg_30 = quantities[30] / 30.0
        available = [(avg_7, 0.5), (avg_14, 0.3), (avg_30, 0.2)]
        positive = [(value, weight) for value, weight in available if value > 0]
        finance_avg_daily = (
            sum(value * weight for value, weight in positive) / sum(weight for _, weight in positive)
            if positive
            else 0.0
        )
        api_avg_daily = max(0.0, float(_num_from_value(row.get("avg_daily_sales_api")) or 0.0))
        if finance_avg_daily > 0:
            avg_daily = finance_avg_daily
            forecast_source = "finance_30d"
        elif api_avg_daily > 0:
            # Official Product API fallback.  It prevents a false "no sales"
            # forecast when Finance API uses a different SKU representation.
            avg_daily = api_avg_daily
            forecast_source = "uzum_avgdsales"
        else:
            avg_daily = 0.0
            forecast_source = "no_sales"
        days_left = (float(total) / avg_daily) if avg_daily > 0 else None
        reorder_in_days = (
            max(0.0, float(days_left) - lead_days - safety_days)
            if days_left is not None
            else None
        )
        stockout_date = now_local + timedelta(days=days_left) if days_left is not None else None
        reorder_date = now_local + timedelta(days=reorder_in_days) if reorder_in_days is not None else None
        target_units = math.ceil(avg_daily * (target_days + lead_days + safety_days)) if avg_daily > 0 else total
        recommended_qty = max(0, target_units - total)
        if avg_daily <= 0 and total <= threshold:
            recommended_qty = 0
        price = max(0.0, _stock_row_price(row))
        risk_days = max(0.0, float(lead_days + safety_days) - float(days_left or 0)) if avg_daily > 0 else 0.0
        if total <= 0 and avg_daily > 0:
            risk_days = max(risk_days, min(7.0, float(target_days)))
        risk_value = avg_daily * risk_days * price
        trend_percent = (
            (avg_7 / avg_30 - 1.0) * 100.0
            if forecast_source == "finance_30d" and avg_7 > 0 and avg_30 > 0
            else None
        )
        urgent = bool(
            total <= 0
            or (days_left is not None and days_left <= lead_days + safety_days)
            or total <= threshold
        )
        if recommended_qty <= 0 and not urgent:
            continue
        plan.append({
            "row": row,
            "title": _stock_row_title(row),
            "sku": _stock_row_sku(row),
            "total": total,
            "sold_7": quantities[7],
            "sold_14": quantities[14],
            "sold_30": quantities[30],
            "avg_daily": avg_daily,
            "finance_avg_daily": finance_avg_daily,
            "api_avg_daily": api_avg_daily,
            "forecast_source": forecast_source,
            "days_left": days_left,
            "stockout_date": stockout_date,
            "reorder_date": reorder_date,
            "recommended_qty": recommended_qty,
            "risk_value": risk_value,
            "trend_percent": trend_percent,
            "urgent": urgent,
            "price": price,
        })

    plan.sort(key=lambda item: (
        0 if item.get("urgent") else 1,
        -float(item.get("risk_value") or 0),
        float(item.get("days_left") if item.get("days_left") is not None else 999999),
    ))
    return plan


def _split_replenishment_plan(
    plan: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Separate real supply actions from low-stock rows without demand."""
    actionable = [
        item
        for item in plan
        if float(item.get("avg_daily") or 0.0) > 0
        and int(item.get("recommended_qty") or 0) > 0
    ]
    no_demand = [
        item
        for item in plan
        if float(item.get("avg_daily") or 0.0) <= 0
    ]
    return actionable, no_demand


@dp.message(Command("smart_lowstock", "forecast_stock", "supply_plan", "replenishment"))
async def smart_lowstock(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    _, client, shop_id = req
    telegram_id = message.from_user.id if message.from_user else 0
    lang = get_user_language(telegram_id)
    await answer_message(message, "⌛ Qoldiq necha kunga yetishini hisoblayapman..." if lang == "uz" else "⌛ Считаю, на сколько дней хватит остатков...", reply_markup=stock_menu_for_message(message))
    try:
        date_from, date_to = _days_range_ms(30)
        sales_rows, _, _ = await _load_finance_range_flexible(client, shop_id, date_from, date_to)
        stock_rows = await load_sku_rows(client, shop_id, max_pages=50)
        settings = ensure_product_settings(telegram_id)
        raw_plan = build_replenishment_plan(stock_rows, sales_rows, settings)
        alerts, no_demand = _split_replenishment_plan(raw_plan)
        lead_days = int(settings.get("lead_time_days") or 0)
        safety_days = int(settings.get("safety_days") or 0)
        target_days = int(settings.get("target_cover_days") or 30)
        urgent_count = sum(
            1
            for item in alerts
            if int(item.get("total") or 0) <= 0
            or (
                item.get("days_left") is not None
                and float(item.get("days_left") or 0) <= lead_days + safety_days
            )
        )
        finance_count = sum(1 for item in alerts if item.get("forecast_source") == "finance_30d")
        api_average_count = sum(1 for item in alerts if item.get("forecast_source") == "uzum_avgdsales")

        if not alerts:
            no_demand_note = (
                f"\n\nℹ️ Past qoldiqli, ammo savdosiz SKU: <b>{len(no_demand)}</b>. "
                "Ularga yetkazib berish tavsiya qilinmaydi."
                if lang == "uz" and no_demand
                else f"\n\nℹ️ SKU с низким остатком, но без спроса: <b>{len(no_demand)}</b>. "
                "Поставлять их сейчас не нужно."
                if no_demand
                else ""
            )
            text = (
                f"✅ <b>Yetkazib berish hozir kerak emas</b>\n"
                f"🏪 Do‘kon: <code>{shop_id}</code>\n\n"
                "Bot savdo tezligi va joriy qoldiq bo‘yicha yetkazib berish zaruratini topmadi."
                f"{no_demand_note}"
                if lang == "uz"
                else f"✅ <b>Поставка сейчас не требуется</b>\n"
                f"🏪 Магазин: <code>{shop_id}</code>\n\n"
                "По скорости продаж и текущему остатку товаров для пополнения не найдено."
                f"{no_demand_note}"
            )
            await answer_message(message, text, reply_markup=stock_menu_for_message(message))
            return

        title = "🚚 <b>Yetkazib berish rejasi</b>" if lang == "uz" else "🚚 <b>План поставки</b>"
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            (
                f"🔴 Hozir buyurtma berish: <b>{urgent_count}</b> | "
                f"Jami yetkazish: <b>{len(alerts)}</b> SKU"
                if lang == "uz"
                else f"🔴 Заказать сейчас: <b>{urgent_count}</b> | "
                f"Всего к поставке: <b>{len(alerts)}</b> SKU"
            ),
            (
                f"Hisob: yetkazish {lead_days} kun + xavfsizlik {safety_days} kun; "
                f"yetkazilgandan keyin {target_days} kunlik zaxira."
                if lang == "uz"
                else f"Расчёт: доставка {lead_days} дн. + страховка {safety_days} дн.; "
                f"после поставки — запас на {target_days} дн."
            ),
            (
                f"Manba: Finance bo‘yicha {finance_count}, Uzum o‘rtacha tezligi bo‘yicha {api_average_count}."
                if lang == "uz"
                else f"Источник скорости: Finance — {finance_count}, средняя Uzum — {api_average_count}."
            ),
            (
                f"ℹ️ Savdosiz past qoldiq: {len(no_demand)} SKU — yetkazishga kiritilmadi."
                if lang == "uz" and no_demand
                else f"ℹ️ Без спроса: {len(no_demand)} SKU — в поставку не включены."
                if no_demand
                else ""
            ),
        ]
        items: list[str] = []
        for idx, item in enumerate(alerts, start=1):
            title_item = escape(_short_text(item.get("title"), 85))
            sku = escape(_short_text(item.get("sku"), 60))
            days_left = item.get("days_left")
            stockout = item.get("stockout_date")
            reorder = item.get("reorder_date")
            stockout_text = stockout.strftime("%d.%m.%Y") if isinstance(stockout, datetime) else "—"
            reorder_now = (
                not isinstance(reorder, datetime)
                or reorder.date() <= datetime.now(UZT).date()
            )
            reorder_text = (
                ("hozir" if lang == "uz" else "сейчас")
                if reorder_now
                else reorder.strftime("%d.%m.%Y")
            )
            trend = item.get("trend_percent")
            trend_line = ""
            if trend is not None and abs(float(trend)) >= 5:
                if lang == "uz":
                    trend_line = f"\n📈 So‘nggi trend: <b>{float(trend):+.0f}%</b>"
                else:
                    direction = "рост" if float(trend) > 0 else "снижение"
                    trend_line = f"\n📈 Тренд спроса: <b>{direction} {abs(float(trend)):.0f}%</b>"
            row = item.get("row") if isinstance(item.get("row"), dict) else {}
            fbo = max(0, int(_num_from_value(row.get("fbo")) or 0))
            fbs = max(0, int(_num_from_value(row.get("fbs")) or 0))
            source = item.get("forecast_source")
            risk_value = float(item.get("risk_value") or 0)
            risk_line = ""
            if risk_value > 0:
                risk_line = (
                    f"\n💸 Sotuv xavfi: <b>{_format_money(risk_value)}</b>"
                    if lang == "uz"
                    else f"\n💸 Возможная упущенная выручка: <b>{_format_money(risk_value)}</b>"
                )
            if lang == "uz":
                days_text = f"taxminan {float(days_left):.1f} kun"
                sku_line = f"\n🔖 SKU: <code>{sku}</code>" if sku else ""
                status_text = (
                    "🔴 Qoldiq tugagan"
                    if int(item.get("total") or 0) <= 0
                    else "🔴 Hozir buyurtma bering"
                    if float(days_left or 0) <= lead_days + safety_days
                    else "🟡 Yetkazib berishni rejalashtiring"
                )
                speed_text = (
                    f"{float(item['avg_daily']):.2f} dona/kun (Uzum o‘rtachasi)"
                    if source == "uzum_avgdsales"
                    else f"{float(item['avg_daily']):.2f} dona/kun; 7 kunda {float(item.get('sold_7') or 0):.0f}, 30 kunda {float(item.get('sold_30') or 0):.0f}"
                )
                items.append(
                    f"{idx}. {status_text}\n<b>{title_item}</b>{sku_line}\n"
                    f"📦 Hozir: <b>{int(item['total'])} dona</b> (Uzum {fbo} + FBS {fbs})\n"
                    f"🛒 Savdo tezligi: <b>{speed_text}</b>\n"
                    f"⏳ {days_text} yetadi — <b>{stockout_text}</b> gacha\n"
                    f"✅ Amal: <b>{int(item['recommended_qty'])} dona</b> {reorder_text} buyurtma qiling"
                    f"{trend_line}{risk_line}"
                )
            else:
                days_text = f"примерно на {float(days_left):.1f} дн."
                sku_line = f"\n🔖 SKU: <code>{sku}</code>" if sku else ""
                status_text = (
                    "🔴 Товар уже закончился"
                    if int(item.get("total") or 0) <= 0
                    else "🔴 Заказать сейчас"
                    if float(days_left or 0) <= lead_days + safety_days
                    else "🟡 Запланировать поставку"
                )
                speed_text = (
                    f"{float(item['avg_daily']):.2f} шт./день (средняя Uzum)"
                    if source == "uzum_avgdsales"
                    else f"{float(item['avg_daily']):.2f} шт./день; продано 7 дн.: {float(item.get('sold_7') or 0):.0f}, 30 дн.: {float(item.get('sold_30') or 0):.0f}"
                )
                items.append(
                    f"{idx}. {status_text}\n<b>{title_item}</b>{sku_line}\n"
                    f"📦 Сейчас: <b>{int(item['total'])} шт.</b> (Uzum {fbo} + FBS {fbs})\n"
                    f"🛒 Скорость продаж: <b>{speed_text}</b>\n"
                    f"⏳ Хватит {days_text} — до <b>{stockout_text}</b>\n"
                    f"✅ Действие: заказать <b>{int(item['recommended_qty'])} шт.</b> — <b>{reorder_text}</b>"
                    f"{trend_line}{risk_line}"
                )
        await send_paginated_list(message, kind="forecast", title=title, summary=summary, items=items, section="stock", reply_markup=stock_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


def _finance_rows_in_window(
    rows: list[dict[str, Any]],
    start: datetime,
    end: datetime,
    *,
    issued: bool = False,
) -> list[dict[str, Any]]:
    start_naive = start.astimezone(UZT).replace(tzinfo=None) if start.tzinfo else start
    end_naive = end.astimezone(UZT).replace(tzinfo=None) if end.tzinfo else end
    result: list[dict[str, Any]] = []
    for item in rows:
        value = _finance_issued_datetime(item) if issued else _finance_order_datetime(item)
        if value is not None and start_naive <= value < end_naive:
            result.append(item)
    return result


def _expense_report_parts(summary: dict[str, Any]) -> dict[str, Any]:
    additional = 0.0
    refunds = 0.0
    ledger_deductions = 0.0
    ledger_refunds = 0.0
    categories: dict[str, float] = {}
    names: dict[str, float] = {}
    for item in summary.get("rows") or []:
        signed = float(item.get("signed_amount") or 0)
        category = str(item.get("category") or "other")
        categories[category] = categories.get(category, 0.0) + signed
        name = " ".join(str(item.get("name") or category or "Uzum").split())
        names[name] = names.get(name, 0.0) + signed
        if signed >= 0:
            ledger_deductions += signed
            if bool(item.get("included_in_profit")):
                additional += signed
        else:
            ledger_refunds += abs(signed)
            if bool(item.get("included_in_profit")):
                refunds += abs(signed)
    return {
        "additional_expenses": additional,
        "refunds": refunds,
        "ledger_deductions": ledger_deductions,
        "ledger_refunds": ledger_refunds,
        "expense_categories": categories,
        "expense_names": names,
    }


async def _daily_fbs_scheme_index(
    client: UzumClient,
    shop_id: int,
    start: datetime,
    end: datetime,
) -> dict[str, dict[str, Any]]:
    """Best-effort exact FBS/DBS mapping without per-order API spam."""
    result: dict[str, dict[str, Any]] = {}
    max_pages = max(1, min(20, int(os.getenv("DAILY_FBS_SCHEME_MAX_PAGES", "6") or "6")))
    for status in ("COMPLETED", "CANCELED", "RETURNED"):
        try:
            for page in range(max_pages):
                data = await client.get_fbs_orders(
                    shop_id,
                    status=status,
                    page=page,
                    size=50,
                    date_from=int(start.timestamp() * 1000),
                    date_to=int(end.timestamp() * 1000),
                )
                items = [item for item in _extract_list_any(data) if isinstance(item, dict)]
                for item in items:
                    order_id = str(
                        _deep_pick_value(item, ("orderId", "id", "orderNumber")) or ""
                    ).strip()
                    if order_id:
                        result[order_id] = item
                if len(items) < 50:
                    break
                await asyncio.sleep(0.04)
        except Exception as error:
            access_kind = _uzum_access_error_kind(error)
            if access_kind in {"token_inactive", "shop_unavailable"}:
                raise
            if access_kind:
                _log_watcher_api_failure(
                    "Daily FBS/DBS scheme mapping",
                    error,
                    shop_id=shop_id,
                    telegram_ids=[],
                )
                return result
            logging.info(
                "Daily FBS/DBS scheme mapping unavailable shop=%s status=%s: %s",
                shop_id,
                status,
                str(error)[:160],
            )
    return result


def _market_daily_shop_payload(
    rows: list[dict[str, Any]],
    *,
    start: datetime,
    end: datetime,
    costs: dict[str, dict[str, Any]],
    settings: dict[str, Any],
    expense_summary: dict[str, Any],
    shop_id: int,
    shop_name: str = "",
) -> dict[str, Any]:
    accepted_rows = _finance_rows_in_window(rows, start, end)
    issued_rows = _finance_rows_in_window(rows, start, end, issued=True)
    previous_issued_rows = _finance_rows_in_window(
        rows,
        start - timedelta(days=1),
        start,
        issued=True,
    )
    tax_percent = float(settings.get("tax_percent") or 0)
    accepted_stats = _build_noorza_today_stats(accepted_rows)
    issued_stats = _build_noorza_today_stats(issued_rows)
    previous_issued_stats = _build_noorza_today_stats(previous_issued_rows)
    products = _build_unit_rows_from_finance(
        accepted_rows,
        costs,
        tax_percent=tax_percent,
    )
    for product in products:
        product["shop_id"] = int(shop_id)
        product["shop_name"] = str(shop_name or "")
    profit = _profit_summary_from_unit_rows(products, accepted_stats)

    cancellation_orders: set[str] = set()
    cancellation_units = 0.0
    cancellation_value = 0.0
    cancellation_reasons: dict[str, int] = {}
    for item in accepted_rows:
        cancelled_qty = _finance_cancelled_qty(item)
        if cancelled_qty <= 0 and not _has_cancel_event_status(_finance_status(item)):
            continue
        cancellation_orders.add(_finance_order_key_for_stats(item))
        cancellation_units += cancelled_qty
        cancellation_value += _finance_cancelled_revenue(item, cancelled_qty)
        reason = _finance_cancel_reason(item) or "UZUM_REASON_NOT_PROVIDED"
        cancellation_reasons[reason] = cancellation_reasons.get(reason, 0) + 1

    order_schemes: dict[str, str] = {}
    for item in accepted_rows:
        if _finance_qty(item) <= 0:
            continue
        order_id = _finance_order_key_for_stats(item)
        scheme = _finance_scheme(item)
        current = order_schemes.get(order_id, "—")
        if current == "—" or scheme != "—":
            order_schemes[order_id] = scheme
    schemes = {"FBO": 0, "FBS": 0, "DBS": 0, "UNKNOWN": 0}
    for scheme in order_schemes.values():
        key = scheme if scheme in {"FBO", "FBS", "DBS"} else "UNKNOWN"
        schemes[key] += 1

    expense_parts = _expense_report_parts(expense_summary)
    business = calculate_business_profit(
        profit,
        accepted_stats,
        settings,
        days=1,
        uzum_expenses=expense_summary,
    )
    external = float(business.get("external_expense_total") or 0)
    known_net = sum(
        float(item.get("net_profit") or 0)
        for item in products
        if item.get("net_profit") is not None
    )
    result = float(business.get("net_profit") or 0)
    revenue = float(accepted_stats.get("revenue") or 0)
    coverage = float(profit.get("coverage") or 0)
    complete = bool(
        (coverage >= 0.999 or revenue <= 0)
        and expense_summary.get("available")
    )
    return {
        "shop_id": int(shop_id),
        "shop_name": str(shop_name or ""),
        "accepted": accepted_stats,
        "issued": issued_stats,
        "previous_issued": previous_issued_stats,
        "products": products,
        "profit": profit,
        "business": business,
        "tax_percent": tax_percent,
        "known_net_product_profit": known_net,
        "result": result,
        "cost_coverage": coverage,
        "complete": complete,
        "cancellations": len({value for value in cancellation_orders if value not in {"", "-", "—"}}),
        "cancellation_units": cancellation_units,
        "cancellation_value": cancellation_value,
        "cancellation_reasons": cancellation_reasons,
        "schemes": schemes,
        "external_expenses": external,
        "expenses_available": bool(expense_summary.get("available")),
        **expense_parts,
    }


async def _collect_market_daily_report(
    telegram_id: int,
    client: UzumClient,
    report_date: date,
    *,
    respect_access_pause: bool = False,
) -> dict[str, Any]:
    start = datetime(report_date.year, report_date.month, report_date.day, tzinfo=UZT)
    end = start + timedelta(days=1)
    # Issued orders can have been accepted earlier.  The lookback keeps those
    # rows available before the exact `dateIssued` filter is applied locally.
    query_start = start - timedelta(days=60)
    shops = await _user_shop_list(telegram_id, client)
    if not shops:
        default_shop = db.get_default_shop_id(telegram_id)
        if default_shop:
            shops = [{"shop_id": int(default_shop), "name": "", "raw": {}}]
    per_shop: list[dict[str, Any]] = []
    errors: list[str] = []
    access_blocked = 0
    for shop in shops:
        shop_id = int(shop["shop_id"])
        access_group = _access_group_for_client(
            client,
            shop_id,
            [telegram_id],
        )
        if (
            respect_access_pause
            and _watcher_access_is_paused(
                "Scheduled daily report",
                access_group,
            )
        ):
            access_blocked += 1
            errors.append(f"{shop_id}: access paused")
            continue
        try:
            rows, _, _ = await _load_finance_range_flexible(
                client,
                shop_id,
                int(query_start.timestamp() * 1000),
                int(end.timestamp() * 1000),
            )
            scheme_index = await _daily_fbs_scheme_index(client, shop_id, start, end)
            if scheme_index:
                rows = [
                    {
                        **item,
                        "_fbs_order_detail": scheme_index.get(_finance_order_id(item)),
                    }
                    if _finance_order_id(item) in scheme_index
                    else item
                    for item in rows
                ]
            try:
                await sync_uzum_sku_financials(client, telegram_id, shop_id)
            except Exception as error:
                # Historical Finance purchasePrice remains usable.  The exact
                # coverage below will reveal any SKU that still lacks a cost.
                if _uzum_access_error_kind(error):
                    if respect_access_pause:
                        raise
                    _log_watcher_api_failure(
                        "Daily report catalog sync",
                        error,
                        shop_id=shop_id,
                        telegram_ids=[telegram_id],
                    )
                else:
                    logging.exception(
                        "Daily report cost fallback sync failed shop=%s",
                        shop_id,
                    )
            costs = get_unit_cost_map(telegram_id, shop_id)
            settings = ensure_finance_settings(telegram_id, shop_id)
            expenses = await load_uzum_expense_summary(
                client,
                shop_id,
                int(start.timestamp() * 1000),
                int(end.timestamp() * 1000),
            )
            per_shop.append(
                _market_daily_shop_payload(
                    rows,
                    start=start,
                    end=end,
                    costs=costs,
                    settings=settings,
                    expense_summary=expenses,
                    shop_id=shop_id,
                    shop_name=str(shop.get("name") or ""),
                )
            )
            if respect_access_pause:
                _watcher_access_resume(
                    "Scheduled daily report",
                    access_group,
                )
        except Exception as error:
            errors.append(f"{shop_id}: {str(error)[:160]}")
            if _uzum_access_error_kind(error) or _is_uzum_rate_limit_error(error):
                if respect_access_pause:
                    await _handle_watcher_api_failure(
                        "Scheduled daily report",
                        access_group,
                        error,
                    )
                    if _uzum_access_error_kind(error):
                        access_blocked += 1
                else:
                    _log_watcher_api_failure(
                        "Daily finance report",
                        error,
                        shop_id=shop_id,
                        telegram_ids=[telegram_id],
                    )
            else:
                logging.exception("Daily finance report failed shop=%s", shop_id)
        await asyncio.sleep(0.15)

    if respect_access_pause and shops and access_blocked >= len(shops):
        raise BackgroundUzumAccessPaused(
            "Daily report skipped because every connected shop is paused"
        )

    accepted = _merge_noorza_stats([dict(item.get("accepted") or {}) for item in per_shop])
    issued = _merge_noorza_stats([dict(item.get("issued") or {}) for item in per_shop])
    previous_issued = _merge_noorza_stats(
        [dict(item.get("previous_issued") or {}) for item in per_shop]
    )
    products = [product for item in per_shop for product in item.get("products") or []]
    products.sort(key=lambda item: float(item.get("revenue") or 0), reverse=True)
    total_revenue = float(accepted.get("revenue") or 0)
    known_revenue = sum(float((item.get("profit") or {}).get("known_revenue") or 0) for item in per_shop)
    coverage = known_revenue / total_revenue if total_revenue > 0 else 0.0
    schemes = {"FBO": 0, "FBS": 0, "DBS": 0, "UNKNOWN": 0}
    reasons: dict[str, int] = {}
    categories: dict[str, float] = {}
    expense_names: dict[str, float] = {}
    for item in per_shop:
        for key in schemes:
            schemes[key] += int((item.get("schemes") or {}).get(key) or 0)
        for key, count in (item.get("cancellation_reasons") or {}).items():
            reasons[str(key)] = reasons.get(str(key), 0) + int(count or 0)
        for key, amount in (item.get("expense_categories") or {}).items():
            categories[str(key)] = categories.get(str(key), 0.0) + float(amount or 0)
        for key, amount in (item.get("expense_names") or {}).items():
            expense_names[str(key)] = expense_names.get(str(key), 0.0) + float(amount or 0)
    complete = bool(per_shop) and not errors and all(bool(item.get("complete")) for item in per_shop)
    business_fields = (
        "calculation_revenue",
        "calculation_payout",
        "calculation_commission",
        "calculation_logistics",
        "other_payout_deductions",
        "payout_adjustment",
        "cost_total",
        "known_profit",
        "tax_expense",
        "uzum_expense_deductions",
        "uzum_expense_refunds",
        "uzum_expense_total",
        "external_expense_total",
        "net_profit",
    )
    aggregate_business = {
        field: sum(
            float((item.get("business") or {}).get(field) or 0)
            for item in per_shop
        )
        for field in business_fields
    }
    aggregate_business.update(
        {
            "complete": complete,
            "coverage": max(0.0, min(1.0, coverage)),
            "missing_count": sum(
                int((item.get("business") or {}).get("missing_count") or 0)
                for item in per_shop
            ),
            "uzum_expenses_available": bool(per_shop)
            and all(
                bool((item.get("business") or {}).get("uzum_expenses_available"))
                for item in per_shop
            ),
        }
    )
    return {
        "date": report_date,
        "shop_id": per_shop[0]["shop_id"] if len(per_shop) == 1 else None,
        "shop_label": (
            str(per_shop[0].get("shop_name") or per_shop[0]["shop_id"])
            if len(per_shop) == 1
            else f"{len(per_shop)} shops"
        ),
        "shops_count": len(shops),
        "successful_shops": len(per_shop),
        "accepted": accepted,
        "issued": issued,
        "previous_issued": previous_issued,
        "products": products,
        "per_shop": per_shop,
        "cost_coverage": max(0.0, min(1.0, coverage)),
        "complete": complete,
        "business": aggregate_business,
        "result": sum(float(item.get("result") or 0) for item in per_shop),
        "known_net_product_profit": sum(float(item.get("known_net_product_profit") or 0) for item in per_shop),
        "additional_expenses": sum(float(item.get("additional_expenses") or 0) for item in per_shop),
        "refunds": sum(float(item.get("refunds") or 0) for item in per_shop),
        "external_expenses": sum(float(item.get("external_expenses") or 0) for item in per_shop),
        "ledger_deductions": sum(float(item.get("ledger_deductions") or 0) for item in per_shop),
        "ledger_refunds": sum(float(item.get("ledger_refunds") or 0) for item in per_shop),
        "cancellations": sum(int(item.get("cancellations") or 0) for item in per_shop),
        "cancellation_units": sum(float(item.get("cancellation_units") or 0) for item in per_shop),
        "cancellation_value": sum(float(item.get("cancellation_value") or 0) for item in per_shop),
        "cancellation_reasons": reasons,
        "schemes": schemes,
        "expense_categories": categories,
        "expense_names": expense_names,
        "errors": errors,
    }


def _format_market_daily_report(payload: dict[str, Any], *, lang: str) -> str:
    uz = normalize_lang(lang) == "uz"
    accepted = dict(payload.get("accepted") or {})
    issued = dict(payload.get("issued") or {})
    previous_issued = dict(payload.get("previous_issued") or {})
    complete = bool(payload.get("complete"))
    business = dict(payload.get("business") or {})
    if uz:
        lines = [
            "🟣 <b>Seller.pro.uz · kunlik hisobot</b>",
            f"📅 <b>{payload.get('date').strftime('%d.%m.%Y')}</b> · 🏪 {int(payload.get('shops_count') or 0)} ta do‘kon",
            "",
            f"📥 <b>Qabul qilingan buyurtmalar: {int(accepted.get('orders') or 0)}</b>",
            f"🛍 Sotilgan tovarlar: <b>{float(accepted.get('units') or 0):.0f} dona</b>",
            "",
            *_format_profit_bridge_lines(business, lang=lang),
            "",
            f"📤 <b>Olib ketilgan buyurtmalar: {int(issued.get('orders') or 0)}</b> <i>(ma’lumot uchun)</i>",
            f"🛍 Sotilgan tovarlar: <b>{float(issued.get('units') or 0):.0f} dona</b>",
            f"💰 Daromad: <b>{_format_money(float(issued.get('revenue') or 0))}</b>",
            f"💳 Chiqarishga: <b>{_format_money(float(issued.get('payout_total') or 0))}</b>",
            "",
            f"❌ Bekor qilingan buyurtmalar: <b>{int(payload.get('cancellations') or 0)}</b>",
            f"💸 Bekor qilingan summa: <b>{_format_money(float(payload.get('cancellation_value') or 0))}</b>",
        ]
    else:
        lines = [
            "🟣 <b>Seller.pro.uz · дневной отчёт</b>",
            f"📅 <b>{payload.get('date').strftime('%d.%m.%Y')}</b> · 🏪 магазинов: {int(payload.get('shops_count') or 0)}",
            "",
            f"📥 <b>Принято заказов: {int(accepted.get('orders') or 0)}</b>",
            f"🛍 Продано товаров: <b>{float(accepted.get('units') or 0):.0f} шт.</b>",
            "",
            *_format_profit_bridge_lines(business, lang=lang),
            "",
            f"📤 <b>Выдано заказов: {int(issued.get('orders') or 0)}</b> <i>(справочно, второй раз в прибыль не входит)</i>",
            f"🛍 Выдано товаров: <b>{float(issued.get('units') or 0):.0f} шт.</b>",
            f"💰 Выручка: <b>{_format_money(float(issued.get('revenue') or 0))}</b>",
            f"💳 К выплате: <b>{_format_money(float(issued.get('payout_total') or 0))}</b>",
            "",
            f"❌ Отменено заказов: <b>{int(payload.get('cancellations') or 0)}</b>",
            f"💸 Сумма отмен: <b>{_format_money(float(payload.get('cancellation_value') or 0))}</b>",
        ]

    report_date = payload.get("date")
    previous_date = report_date - timedelta(days=1)
    today = datetime.now(UZT).date()
    current_payout = float(issued.get("payout_total") or 0)
    previous_payout = float(previous_issued.get("payout_total") or 0)
    if report_date == today:
        if uz:
            lines.extend([
                "",
                f"💵 Kecha chiqarilgan buyurtmalar bo‘yicha taxminiy to‘lov: <b>{_format_money(previous_payout)}</b> · {int(previous_issued.get('orders') or 0)} ta buyurtma",
                f"💵 Bugun chiqarilgan buyurtmalar bo‘yicha taxminiy to‘lov: <b>{_format_money(current_payout)}</b> · {int(issued.get('orders') or 0)} ta buyurtma",
            ])
        else:
            lines.extend([
                "",
                f"💵 Вчера ориентировочно к выплате по выданным заказам: <b>{_format_money(previous_payout)}</b> · заказов: {int(previous_issued.get('orders') or 0)}",
                f"💵 Сегодня ориентировочно к выплате по выданным заказам: <b>{_format_money(current_payout)}</b> · заказов: {int(issued.get('orders') or 0)}",
            ])
    else:
        if uz:
            lines.extend([
                "",
                f"💵 {previous_date.strftime('%d.%m.%Y')} uchun taxminiy to‘lov: <b>{_format_money(previous_payout)}</b> · {int(previous_issued.get('orders') or 0)} ta buyurtma",
                f"💵 {report_date.strftime('%d.%m.%Y')} uchun taxminiy to‘lov: <b>{_format_money(current_payout)}</b> · {int(issued.get('orders') or 0)} ta buyurtma",
            ])
        else:
            lines.extend([
                "",
                f"💵 Ориентировочно к выплате за {previous_date.strftime('%d.%m.%Y')}: <b>{_format_money(previous_payout)}</b> · заказов: {int(previous_issued.get('orders') or 0)}",
                f"💵 Ориентировочно к выплате за {report_date.strftime('%d.%m.%Y')}: <b>{_format_money(current_payout)}</b> · заказов: {int(issued.get('orders') or 0)}",
            ])

    reasons = sorted(
        (payload.get("cancellation_reasons") or {}).items(),
        key=lambda pair: int(pair[1] or 0),
        reverse=True,
    )
    if reasons:
        lines.append("💬 <b>Sabablar:</b>" if uz else "💬 <b>Причины:</b>")
        for raw, count in reasons[:5]:
            reason_item = {"cancelReason": "" if raw == "UZUM_REASON_NOT_PROVIDED" else raw}
            label = _format_cancel_reason(reason_item, lang=lang)
            lines.append(f"• {escape(label)}: <b>{int(count or 0)}</b>")

    schemes = dict(payload.get("schemes") or {})
    lines.extend([
        "",
        "🚚 <b>FBO / FBS bo‘yicha:</b>" if uz else "🚚 <b>По схемам FBO / FBS:</b>",
        f"• FBO: <b>{int(schemes.get('FBO') or 0)}</b> · FBS: <b>{int(schemes.get('FBS') or 0)}</b> · DBS: <b>{int(schemes.get('DBS') or 0)}</b>",
    ])
    if int(schemes.get("UNKNOWN") or 0):
        lines.append(
            f"• Uzum sxemani bermadi: <b>{int(schemes['UNKNOWN'])}</b>"
            if uz
            else f"• Uzum не передал схему: <b>{int(schemes['UNKNOWN'])}</b>"
        )

    lines.extend([
        "",
        f"➖ Kecha yechib olindi: <b>{_format_money(float(payload.get('ledger_deductions') or 0))}</b>" if uz else f"➖ Списано за день: <b>{_format_money(float(payload.get('ledger_deductions') or 0))}</b>",
    ])
    expense_names = sorted(
        (payload.get("expense_names") or {}).items(),
        key=lambda pair: abs(float(pair[1] or 0)),
        reverse=True,
    )
    for name, amount in expense_names[:8]:
        amount_value = float(amount or 0)
        if amount_value > 0:
            lines.append(f"  ➤ {escape(_short_text(name, 55))}: {_format_money(amount_value)}")
    lines.append(
        f"➕ Kecha qaytarildi: <b>{_format_money(float(payload.get('ledger_refunds') or 0))}</b>"
        if uz
        else f"➕ Возвращено за день: <b>{_format_money(float(payload.get('ledger_refunds') or 0))}</b>"
    )
    for name, amount in expense_names[:8]:
        amount_value = float(amount or 0)
        if amount_value < 0:
            lines.append(f"  ➤ {escape(_short_text(name, 55))}: {_format_money(abs(amount_value))}")
    lines.append(
        f"📌 Tannarx qamrovi: <b>{float(payload.get('cost_coverage') or 0) * 100:.1f}%</b>"
        if uz
        else f"📌 Покрытие себестоимостью: <b>{float(payload.get('cost_coverage') or 0) * 100:.1f}%</b>"
    )
    if not complete:
        lines.append(
            "⚠️ Bu yakuniy sof foyda emas: ayrim purchasePrice/xarajat ma’lumotlari yetishmaydi."
            if uz
            else "⚠️ Это не окончательная чистая прибыль: не хватает части purchasePrice/расходов."
        )
    if payload.get("errors"):
        lines.append(
            f"⚠️ API xatosi bo‘lgan do‘konlar: {len(payload['errors'])}."
            if uz
            else f"⚠️ Магазинов с ошибкой API: {len(payload['errors'])}."
        )
    return "\n".join(lines)


async def _build_morning_report_text(
    telegram_id: int,
    client: UzumClient,
    *,
    respect_access_pause: bool = False,
) -> str:
    report_date = (datetime.now(UZT) - timedelta(days=1)).date()
    payload = await _collect_market_daily_report(
        telegram_id,
        client,
        report_date,
        respect_access_pause=respect_access_pause,
    )
    return _format_market_daily_report(payload, lang=get_user_language(telegram_id))


@dp.message(Command("morning_report", "daily_report"))
async def morning_report(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    lang = get_user_language(telegram_id)
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(message, 
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if lang == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=menu_for_message(message),
        )
        return
    await answer_message(message, 
        "⌛ Kechagi hisobot tayyorlanmoqda..."
        if lang == "uz"
        else "⌛ Готовлю отчёт за вчера...",
        reply_markup=menu_for_message(message),
    )
    try:
        await answer_message(message, await _build_morning_report_text(telegram_id, client), reply_markup=menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


def _requested_daily_report_date(text: str, *, now: datetime | None = None) -> date:
    today = (now or datetime.now(UZT)).astimezone(UZT).date()
    argument = parse_args(text or "").strip().lower()
    if not argument or argument in {"today", "bugun", "сегодня"}:
        return today
    if argument in {"yesterday", "kecha", "вчера"}:
        return today - timedelta(days=1)
    selected: date | None = None
    for date_format in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            selected = datetime.strptime(argument, date_format).date()
            break
        except ValueError:
            continue
    if selected is None:
        raise ValueError("Напишите дату в формате ДД.ММ.ГГГГ, например 21.07.2026.")
    if selected > today:
        raise ValueError("Нельзя сформировать отчёт за будущую дату.")
    if selected < today - timedelta(days=60):
        raise ValueError("Доступен период не старше 60 дней.")
    return selected


def _daily_report_date_markup(lang: str) -> InlineKeyboardMarkup:
    uz = normalize_lang(lang) == "uz"
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Bugun" if uz else "Сегодня", callback_data="dailyreport:today"),
                InlineKeyboardButton(text="Kecha" if uz else "Вчера", callback_data="dailyreport:yesterday"),
            ],
            [InlineKeyboardButton(text="📅 Boshqa sana" if uz else "📅 Другая дата", callback_data="dailyreport:custom")],
            [InlineKeyboardButton(text="⬅️ Hisobotlar" if uz else "⬅️ К отчётам", callback_data="dailyreport:back")],
        ]
    )


async def _send_daily_finance_report(
    message: Message,
    *,
    telegram_id: int,
    client: UzumClient,
    report_date: date,
    lang: str,
) -> None:
    await answer_message(message, 
        f"⌛ {report_date.strftime('%d.%m.%Y')} uchun hisobot tayyorlanmoqda..."
        if lang == "uz"
        else f"⌛ Готовлю отчёт за {report_date.strftime('%d.%m.%Y')}...",
        reply_markup=report_menu_for_user(telegram_id),
    )
    try:
        payload = await _collect_market_daily_report(telegram_id, client, report_date)
        await answer_message(message, 
            _format_market_daily_report(payload, lang=lang),
            reply_markup=report_menu_for_user(telegram_id),
        )
        stamp = report_date.strftime("%Y-%m-%d")
        shop_id = int(payload.get("shop_id") or 0)
        with private_artifact_workspace(
            telegram_id=telegram_id,
            shop_id=shop_id,
            purpose="daily_report",
        ) as workspace:
            xlsx_target = artifact_path(
                workspace,
                f"SellerPro_daily_{stamp}.xlsx",
            )
            pdf_target = artifact_path(
                workspace,
                f"SellerPro_daily_{stamp}.pdf",
            )
            xlsx = await asyncio.to_thread(
                build_daily_finance_workbook,
                payload,
                xlsx_target,
                lang=lang,
            )
            pdf = await asyncio.to_thread(
                build_daily_finance_pdf,
                payload,
                pdf_target,
                lang=lang,
            )
            validate_xlsx_file(xlsx)
            validate_pdf_file(pdf)
            enforce_private_file(xlsx)
            enforce_private_file(pdf)
            await message.answer_document(
                FSInputFile(str(pdf), filename=f"SellerPro_daily_{stamp}.pdf"),
                caption=(
                    f"📄 Kunlik hisobot · {report_date.strftime('%d.%m.%Y')}"
                    if lang == "uz"
                    else f"📄 Дневной отчёт · {report_date.strftime('%d.%m.%Y')}"
                ),
                reply_markup=report_menu_for_user(telegram_id),
            )
            await message.answer_document(
                FSInputFile(str(xlsx), filename=f"SellerPro_daily_{stamp}.xlsx"),
                caption=(
                    "📊 Excel: xulosa, tovarlar va Uzum xarajatlari"
                    if lang == "uz"
                    else "📊 Excel: сводка, товары и расходы Uzum"
                ),
                reply_markup=report_menu_for_user(telegram_id),
            )
    except Exception as error:
        await send_api_error(message, error)


@dp.message(F.text.in_({
    "📋 Дневной отчёт",
    "📋 Kunlik hisobot",
    "📊 Отчёт по товарам",
    "📊 Tovarlar hisoboti",
    "📅 Отчёт за день",
    "📅 Kunlik hisobot",
}))
async def daily_finance_report_menu(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    await state.clear()
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(message, 
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if get_user_language(telegram_id) == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=report_menu_for_message(message),
        )
        return
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        (
            "📅 <b>Kunlik hisobot</b>\n\nSana tanlang. Bot chatdagi xulosa, tushunarli PDF va uch varaqli Excel yuboradi."
            if lang == "uz"
            else "📅 <b>Отчёт за день</b>\n\nВыберите дату. Бот отправит сводку в чат, понятный PDF и Excel с тремя листами: сводка, товары и расходы Uzum."
        ),
        reply_markup=_daily_report_date_markup(lang),
    )


@dp.message(Command("daily_file", "market_report", "daily_finance_report", "seller_daily"))
async def daily_finance_report_command(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(message, 
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if get_user_language(telegram_id) == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=report_menu_for_user(telegram_id),
        )
        return
    lang = get_user_language(telegram_id)
    try:
        report_date = _requested_daily_report_date(str(message.text or ""))
    except ValueError as error:
        await answer_message(message, 
            "Sanani shunday yozing: <code>/daily_file 21.07.2026</code>."
            if lang == "uz"
            else f"{escape(str(error))}\nПример: <code>/daily_file 21.07.2026</code>.",
            reply_markup=report_menu_for_user(telegram_id),
        )
        return
    await _send_daily_finance_report(
        message,
        telegram_id=telegram_id,
        client=client,
        report_date=report_date,
        lang=lang,
    )


@dp.callback_query(F.data.startswith("dailyreport:"))
async def daily_finance_report_callback(callback: CallbackQuery, state: FSMContext) -> None:
    telegram_id = int(callback.from_user.id)
    lang = get_user_language(telegram_id)
    action = str(callback.data or "").partition(":")[2]
    if callback.message is None:
        await callback.answer()
        return
    if action == "back":
        await state.clear()
        await answer_message(callback.message, 
            _reports_section_text(lang),
            reply_markup=report_menu_for_user(telegram_id),
        )
        await callback.answer()
        return
    if not await require_active_subscription(callback.message, telegram_id):
        await callback.answer()
        return
    if action == "custom":
        await state.set_state(DailyReportStates.waiting_for_date)
        await answer_message(callback.message, 
            "Sanani KK.OO.YYYY formatida yuboring. Masalan: "
            "<code>21.07.2026</code>\nBekor qilish uchun pastdagi tugmani bosing."
            if lang == "uz"
            else "Отправьте дату в формате ДД.ММ.ГГГГ. Например: "
            "<code>21.07.2026</code>\nДля отмены нажмите кнопку ниже.",
            reply_markup=cancel_input_menu_for_user(telegram_id),
        )
        await callback.answer()
        return
    if action not in {"today", "yesterday"}:
        await callback.answer("Noto‘g‘ri sana" if lang == "uz" else "Неизвестная дата", show_alert=True)
        return
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await answer_message(callback.message, 
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if lang == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=report_menu_for_user(telegram_id),
        )
        await callback.answer()
        return
    report_date = datetime.now(UZT).date() - (timedelta(days=1) if action == "yesterday" else timedelta())
    await callback.answer("Boshladim" if lang == "uz" else "Начал подготовку")
    await _send_daily_finance_report(
        callback.message,
        telegram_id=telegram_id,
        client=client,
        report_date=report_date,
        lang=lang,
    )


@dp.message(DailyReportStates.waiting_for_date)
async def daily_finance_report_custom_date(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    raw = str(message.text or "").strip()
    if raw in {"❌ Отмена", "❌ Bekor qilish"}:
        await cancel(message, state)
        return
    try:
        report_date = _requested_daily_report_date(f"/daily_file {raw}")
    except ValueError:
        await answer_message(message, 
            "Sanani KK.OO.YYYY formatida yuboring. Masalan: "
            "<code>21.07.2026</code>\nBekor qilish uchun pastdagi tugmani bosing."
            if lang == "uz"
            else "Введите дату в формате ДД.ММ.ГГГГ. Например: "
            "<code>21.07.2026</code>\nДля отмены нажмите кнопку ниже.",
            reply_markup=cancel_input_menu_for_user(telegram_id),
        )
        return
    if not await require_active_subscription(message, telegram_id):
        await state.clear()
        return
    client = get_uzum_for_user(telegram_id)
    if client is None:
        await state.clear()
        await answer_message(message, 
            "Avval <b>☰ Yana → ⚙️ Sozlamalar → 🔐 Uzum ulanishi</b> "
            "bo‘limida API-kalitni ulang."
            if lang == "uz"
            else "Сначала подключите API-ключ в разделе "
            "<b>☰ Ещё → ⚙️ Настройки → 🔐 Подключение Uzum</b>.",
            reply_markup=report_menu_for_user(telegram_id),
        )
        return
    await state.clear()
    await _send_daily_finance_report(
        message,
        telegram_id=telegram_id,
        client=client,
        report_date=report_date,
        lang=lang,
    )


@dp.message(Command("extend1", "extend_month"))
async def admin_extend_1_month(message: Message) -> None:
    admin_id = upsert_from_message(message)
    if not has_admin_permission(admin_id, "subscriptions.manage"):
        return
    arg = parse_args(message.text or "").split()
    if not arg or not arg[0].isdigit():
        await answer_message(message, "Напишите так: <code>/extend1 TELEGRAM_ID</code>", reply_markup=menu_for_message(message))
        return
    target = int(arg[0])
    new_until = extend_subscription_days(target, 30)
    await answer_message(message, f"✅ Продлено на 1 месяц для <code>{target}</code>. До: <b>{_fmt_dt(new_until)}</b>", reply_markup=menu_for_message(message))


@dp.message(Command("extend3"))
async def admin_extend_3_months(message: Message) -> None:
    admin_id = upsert_from_message(message)
    if not has_admin_permission(admin_id, "subscriptions.manage"):
        return
    arg = parse_args(message.text or "").split()
    if not arg or not arg[0].isdigit():
        await answer_message(message, "Напишите так: <code>/extend3 TELEGRAM_ID</code>", reply_markup=menu_for_message(message))
        return
    target = int(arg[0])
    new_until = extend_subscription_days(target, 90)
    await answer_message(message, f"✅ Продлено на 3 месяца для <code>{target}</code>. До: <b>{_fmt_dt(new_until)}</b>", reply_markup=menu_for_message(message))


@dp.message(Command("extend6"))
async def admin_extend_6_months(message: Message) -> None:
    admin_id = upsert_from_message(message)
    if not has_admin_permission(admin_id, "subscriptions.manage"):
        return
    arg = parse_args(message.text or "").split()
    if not arg or not arg[0].isdigit():
        await answer_message(message, "Напишите так: <code>/extend6 TELEGRAM_ID</code>", reply_markup=menu_for_message(message))
        return
    target = int(arg[0])
    new_until = extend_subscription_days(target, 180)
    await answer_message(message, f"✅ Продлено на 6 месяцев для <code>{target}</code>. До: <b>{_fmt_dt(new_until)}</b>", reply_markup=menu_for_message(message))


# --- Юнит-экономика ---


async def _unit_economy_for_shop(client: UzumClient, telegram_id: int, shop_id: int, days: int = 30) -> tuple[list[dict[str, Any]], dict[str, Any], int]:
    date_from, date_to = _days_range_ms(days)
    rows, _, _ = await _load_finance_range_flexible(
        client,
        shop_id,
        date_from,
        date_to,
    )
    cost_status = await sync_uzum_sku_financials(client, telegram_id, shop_id)
    costs = get_unit_cost_map(telegram_id, shop_id)
    finance_settings = ensure_finance_settings(telegram_id, shop_id)
    top = _build_unit_rows_from_finance(
        rows,
        costs,
        tax_percent=float(finance_settings.get("tax_percent") or 0),
    )
    return top, _build_noorza_today_stats(rows), int(cost_status.get("with_cost") or 0)


def _format_unit_economy(shop_id: int, days: int, rows: list[dict[str, Any]], stats: dict[str, Any], saved_costs: int, lang: str = "ru") -> str:
    lang = normalize_lang(lang)
    if lang == "uz":
        if not rows:
            return (
                f"🧾 <b>Unit iqtisodiyot</b>\n🏪 Do‘kon: <code>{shop_id}</code>\n\n"
                "Savdolar topilmadi. Avval 30 kunlik savdolar bo‘yicha ma’lumot bo‘lishi kerak."
            )
        total_known_profit = sum(float(x.get("profit") or 0) for x in rows if x.get("profit") is not None)
        known_items = sum(1 for x in rows if x.get("profit") is not None)
        lines = [
            f"🧾 <b>Unit iqtisodiyot — {days} kun</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            f"📦 Sotilgan: <b>{float(stats.get('units') or 0):.0f} dona</b>",
            f"💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"✅ To‘lovga: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
            f"🔄 Uzum bergan tannarxlar: <b>{saved_costs}</b>",
        ]
        if known_items:
            lines.append(f"💰 Taxminiy sof foyda: <b>{_format_money(total_known_profit)}</b>")
        lines.append("\n<b>Top tovarlar:</b>")
        for idx, item in enumerate(rows[:10], start=1):
            title_raw = str(item.get("title") or "—")
            sku = escape(_short_text(_distinct_sku_for_display(title_raw, item.get("sku")), 55))
            title = escape(_short_text(title_raw, 70))
            sku_line = f"\n   🔖 Variant / SKU: <code>{sku}</code>" if sku else ""
            cost = item.get("cost_per_unit")
            if cost is None:
                hint = "\n   ⚠️ Uzum bu SKU uchun tannarx bermagan"
            else:
                profit = float(item.get("profit") or 0)
                margin = float(item.get("margin") or 0)
                hint = f"\n   🧾 Tannarx: <b>{_format_money(float(cost))}</b> | 💰 Foyda: <b>{_format_money(profit)}</b> | 📈 Marja: <b>{margin:.1f}%</b>"
            lines.append(
                f"{idx}. <b>{title}</b>{sku_line}\n"
                f"   🔢 Soni: <b>{float(item.get('qty') or 0):.0f} dona</b> | "
                f"💵 Tushum: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
                f"✅ To‘lovga: <b>{_format_money(float(item.get('payout') or 0))}</b>" + hint
            )
        lines.append("\nTannarx faqat Uzum ma’lumotidan olinadi.")
        return "\n\n".join(lines)

    if not rows:
        return (
            f"🧾 <b>Юнит-экономика</b>\n🏪 Магазин: <code>{shop_id}</code>\n\n"
            "Продаж не найдено. Сначала должны быть продажи за выбранный период."
        )
    total_known_profit = sum(float(x.get("profit") or 0) for x in rows if x.get("profit") is not None)
    known_items = sum(1 for x in rows if x.get("profit") is not None)
    lines = [
        f"🧾 <b>Юнит-экономика за {days} дней</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        f"📦 Продано: <b>{float(stats.get('units') or 0):.0f} шт.</b>",
        f"💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
        f"✅ К выплате: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
        f"🔄 Себестоимостей получено от Uzum: <b>{saved_costs}</b>",
    ]
    if known_items:
        lines.append(f"💰 Примерная чистая прибыль: <b>{_format_money(total_known_profit)}</b>")
    lines.append("\n<b>Топ товаров:</b>")
    for idx, item in enumerate(rows[:10], start=1):
        title_raw = str(item.get("title") or "—")
        sku = escape(_short_text(_distinct_sku_for_display(title_raw, item.get("sku")), 55))
        title = escape(_short_text(title_raw, 70))
        sku_line = f"\n   🔖 Вариант / SKU: <code>{sku}</code>" if sku else ""
        cost = item.get("cost_per_unit")
        if cost is None:
            hint = "\n   ⚠️ Uzum не передал себестоимость для этого SKU"
        else:
            profit = float(item.get("profit") or 0)
            margin = float(item.get("margin") or 0)
            hint = f"\n   🧾 Себестоимость: <b>{_format_money(float(cost))}</b> | 💰 Прибыль: <b>{_format_money(profit)}</b> | 📈 Маржа: <b>{margin:.1f}%</b>"
        lines.append(
            f"{idx}. <b>{title}</b>{sku_line}\n"
            f"   🔢 Кол-во: <b>{float(item.get('qty') or 0):.0f} шт.</b> | "
            f"💵 Выручка: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
            f"✅ К выплате: <b>{_format_money(float(item.get('payout') or 0))}</b>" + hint
        )
    lines.append("\nСебестоимость берётся только из данных Uzum.")
    return "\n\n".join(lines)


@dp.message(Command("unit", "unit_economy"))
async def unit_economy(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    req = await require_connection(message)
    if req is None:
        return
    _, client, shop_id = req
    lang = get_user_language(telegram_id)
    await answer_message(message, "⌛ Hisoblayapman..." if lang == "uz" else "⌛ Считаю юнит-экономику...", reply_markup=sales_menu_for_message(message))
    try:
        rows, stats, saved_costs = await _unit_economy_for_shop(client, telegram_id, shop_id, days=30)
        if not rows:
            text = f"🧾 <b>Unit iqtisodiyot</b>\n🏪 Do‘kon: <code>{shop_id}</code>\n\nSavdolar topilmadi." if lang == "uz" else f"🧾 <b>Юнит-экономика</b>\n🏪 Магазин: <code>{shop_id}</code>\n\nПродаж не найдено."
            await answer_message(message, text, reply_markup=sales_menu_for_message(message))
            return
        unit_summary = _profit_summary_from_unit_rows(rows, stats)
        total_known_profit = float(unit_summary.get("net_profit_after_tax") or 0)
        known_items = int(unit_summary.get("known_count") or 0)
        coverage = float(unit_summary.get("coverage") or 0)
        title = "🧾 <b>Unit iqtisodiyot — 30 kun</b>" if lang == "uz" else "🧾 <b>Юнит-экономика за 30 дней</b>"
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            f"📦 Sotilgan: <b>{float(stats.get('units') or 0):.0f} dona</b> | 💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>" if lang == "uz" else f"📦 Продано: <b>{float(stats.get('units') or 0):.0f} шт.</b> | 💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"🔄 Uzum tannarxlari: <b>{saved_costs}</b>" if lang == "uz" else f"🔄 Себестоимостей из Uzum: <b>{saved_costs}</b>",
            f"📌 Tannarx qamrovi: <b>{coverage * 100:.1f}%</b>" if lang == "uz" else f"📌 Покрытие себестоимостью: <b>{coverage * 100:.1f}%</b>",
        ]
        if known_items:
            summary.append(
                f"💰 Soliqdan keyingi tovar foydasi: <b>{_format_money(total_known_profit)}</b>"
                if lang == "uz"
                else f"💰 Прибыль товаров после налога: <b>{_format_money(total_known_profit)}</b>"
            )
        date_from, date_to = _days_range_ms(30)
        profit_caption = (
            f"💰 Soliqdan keyingi tovar foydasi: <b>{_format_money(total_known_profit)}</b>"
            if lang == "uz" and known_items
            else "⚠️ Uzum tannarx bermagan, foydani hisoblab bo‘lmaydi."
            if lang == "uz"
            else f"💰 Прибыль товаров после налога: <b>{_format_money(total_known_profit)}</b>"
            if known_items
            else "⚠️ Uzum не передал себестоимость, прибыль рассчитать нельзя."
        )
        caption = (
            f"{title}\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"📦 Sotilgan: <b>{float(stats.get('units') or 0):.0f} dona</b> | "
            f"💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>\n"
            f"{profit_caption}\n"
            f"📌 Tannarx qamrovi: <b>{coverage * 100:.1f}%</b>\n"
            "📎 Barcha tovarlar bo‘yicha hisob PDF faylda."
            if lang == "uz"
            else f"{title}\n"
            f"🏪 Магазин: <code>{shop_id}</code>\n"
            f"📦 Продано: <b>{float(stats.get('units') or 0):.0f} шт.</b> | "
            f"💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>\n"
            f"{profit_caption}\n"
            f"📌 Покрытие себестоимостью: <b>{coverage * 100:.1f}%</b>\n"
            "📎 Расчёт по всем товарам находится в PDF."
        )
        sent = await _send_detail_pdf_document(
            message,
            kind="unit",
            payload={
                "shop_id": shop_id,
                "generated_at": datetime.now(UZT).replace(tzinfo=None),
                "period_label": _pdf_report_period_label(date_from, date_to),
                "summary": {
                    "units": float(stats.get("units") or 0),
                    "revenue": float(stats.get("revenue") or 0),
                    "payout": float(stats.get("payout_total") or 0),
                    "net_profit": total_known_profit,
                    "coverage": coverage,
                    "missing_count": int(unit_summary.get("missing_count") or 0),
                    "known_count": known_items,
                    "known_revenue": float(unit_summary.get("known_revenue") or 0),
                },
                "rows": rows,
            },
            lang=lang,
            caption=caption,
            reply_markup=sales_menu_for_message(message),
        )
        if sent:
            return
        await answer_message(message, 
            (
                "⚠️ PDF faylini yaratib bo‘lmadi. Ma’lumotlarni chatda ko‘rsataman."
                if lang == "uz"
                else "⚠️ Не удалось сформировать PDF. Показываю данные в чате."
            ),
            reply_markup=sales_menu_for_message(message),
        )
        items: list[str] = []
        for idx, item in enumerate(rows, start=1):
            title_raw = str(item.get("title") or "—")
            sku = escape(
                _short_text(
                    _distinct_sku_for_display(title_raw, item.get("sku")),
                    55,
                )
            )
            title_item = escape(_short_text(title_raw, 70))
            sku_line = (
                f"\n🔖 Variant / SKU: <code>{sku}</code>"
                if sku and lang == "uz"
                else f"\n🔖 Вариант / SKU: <code>{sku}</code>"
                if sku
                else ""
            )
            cost = item.get("cost_per_unit")
            if cost is None:
                hint = (
                    "\n⚠️ Uzum bu SKU uchun tannarx bermagan"
                    if lang == "uz"
                    else "\n⚠️ Uzum не передал себестоимость для этого SKU"
                )
            else:
                profit = float(item.get("net_profit") or 0)
                margin = float(item.get("net_margin") or 0)
                roi = item.get("roi")
                roi_text = "—" if roi is None else f"{float(roi):.1f}%"
                hint = (
                    f"\n🧾 Tannarx: <b>{_format_money(float(cost))}</b> | "
                    f"💰 Soliqdan keyingi foyda: <b>{_format_money(profit)}</b> | "
                    f"📈 Marja: <b>{margin:.1f}%</b> | ROI: <b>{roi_text}</b>"
                    if lang == "uz"
                    else f"\n🧾 Себестоимость: <b>{_format_money(float(cost))}</b> | "
                    f"💰 Прибыль после налога: <b>{_format_money(profit)}</b> | "
                    f"📈 Маржа: <b>{margin:.1f}%</b> | ROI: <b>{roi_text}</b>"
                )
            if lang == "uz":
                items.append(
                    f"{idx}. <b>{title_item}</b>{sku_line}\n"
                    f"🔢 Soni: <b>{float(item.get('qty') or 0):.0f} dona</b> | "
                    f"💵 Tushum: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
                    f"✅ To‘lovga: <b>{_format_money(float(item.get('payout') or 0))}</b>"
                    f"{hint}"
                )
            else:
                items.append(
                    f"{idx}. <b>{title_item}</b>{sku_line}\n"
                    f"🔢 Кол-во: <b>{float(item.get('qty') or 0):.0f} шт.</b> | "
                    f"💵 Выручка: <b>{_format_money(float(item.get('revenue') or 0))}</b> | "
                    f"✅ К выплате: <b>{_format_money(float(item.get('payout') or 0))}</b>"
                    f"{hint}"
                )
        await send_paginated_list(message, kind="unit", title=title, summary=summary, items=items, section="sales", reply_markup=sales_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


async def show_uzum_cost_status(message: Message, *, force: bool = True) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        "⌛ Uzum tannarxlarini yangilayapman..."
        if lang == "uz"
        else "⌛ Обновляю себестоимость из Uzum...",
        reply_markup=finance_menu_for_message(message),
    )
    try:
        status = await sync_uzum_sku_financials(
            client,
            telegram_id,
            shop_id,
            force=force,
        )
        total = int(status.get("total") or 0)
        with_cost = int(status.get("with_cost") or 0)
        missing = int(status.get("missing_cost") or 0)
        coverage = with_cost / total * 100.0 if total else 0.0
        updated = _fmt_dt(status.get("fetched_at"))
        stale_note = (
            "\n⚠️ Uzum vaqtincha javob bermadi; oxirgi saqlangan ma’lumot ko‘rsatildi."
            if lang == "uz" and status.get("stale")
            else "\n⚠️ Uzum временно не ответил; показаны последние сохранённые данные."
            if status.get("stale")
            else ""
        )
        if lang == "uz":
            text_value = (
                "🔄 <b>Uzum tannarxi</b>\n\n"
                f"🏪 Do‘kon: <code>{shop_id}</code>\n"
                f"📦 SKU jami: <b>{total}</b>\n"
                f"✅ Tannarx bor: <b>{with_cost}</b>\n"
                f"⚠️ Uzum tannarx bermagan: <b>{missing}</b>\n"
                f"📊 Qamrov: <b>{coverage:.1f}%</b>\n"
                f"🕒 Yangilandi: <b>{updated}</b>\n\n"
                "Tannarx faqat Uzum API dagi <code>purchasePrice</code> maydonidan olinadi. "
                "Excel va qo‘lda kiritilgan narxlar foyda hisobida ishlatilmaydi."
                f"{stale_note}"
            )
        else:
            text_value = (
                "🔄 <b>Себестоимость из Uzum</b>\n\n"
                f"🏪 Магазин: <code>{shop_id}</code>\n"
                f"📦 Всего SKU: <b>{total}</b>\n"
                f"✅ С себестоимостью: <b>{with_cost}</b>\n"
                f"⚠️ Uzum не передал цену: <b>{missing}</b>\n"
                f"📊 Покрытие: <b>{coverage:.1f}%</b>\n"
                f"🕒 Обновлено: <b>{updated}</b>\n\n"
                "Источник — только документированное поле Uzum <code>purchasePrice</code>. "
                "Excel и ручные значения в расчёте прибыли не используются."
                f"{stale_note}"
            )
        await answer_message(message, text_value, reply_markup=finance_menu_for_message(message))
    except Exception as error:
        await send_api_error(message, error)


@dp.message(Command("cost", "setcost", "set_cost"))
async def set_cost_command(message: Message) -> None:
    await show_uzum_cost_status(message)
    return


@dp.message(Command("costs"))
async def costs_command(message: Message) -> None:
    await show_uzum_cost_status(message)
    return


@dp.message(Command("delcost", "delete_cost"))
async def delete_cost_command(message: Message) -> None:
    await show_uzum_cost_status(message)
    return


@dp.message(Command("cost_template", "costs_template", "template_costs"))
async def cost_template_command(message: Message, state: FSMContext | None = None) -> None:
    if state is not None:
        await state.clear()
    await show_uzum_cost_status(message)
    return


@dp.message(Command("import_costs", "upload_costs"))
async def import_costs_command(message: Message, state: FSMContext) -> None:
    await state.clear()
    await show_uzum_cost_status(message)
    return


def _profit_summary_from_unit_rows(rows: list[dict[str, Any]], stats: dict[str, Any]) -> dict[str, Any]:
    known_rows = [r for r in rows if float(r.get("known_cost_qty") or (r.get("qty") if r.get("cost_per_unit") is not None else 0) or 0) > 0]
    cost_total = sum(float(r.get("cost_total") or 0) for r in known_rows)
    known_profit = sum(float(r.get("profit") or 0) for r in known_rows)
    known_net_profit = sum(float(r.get("net_profit") if r.get("net_profit") is not None else r.get("profit") or 0) for r in known_rows)
    known_revenue = sum(
        float(r.get("known_revenue") if r.get("known_revenue") is not None else r.get("revenue") or 0)
        for r in known_rows
    )
    known_payout = sum(
        float(r.get("known_payout") if r.get("known_payout") is not None else r.get("payout") or 0)
        for r in known_rows
    )
    known_commission = sum(float(r.get("known_commission") or 0) for r in known_rows)
    known_logistics = sum(float(r.get("known_logistics") or 0) for r in known_rows)
    missing = [r for r in rows if not bool(r.get("cost_complete", r.get("cost_per_unit") is not None))]
    missing_count = sum(
        int(r.get("missing_variant_count") or 1)
        for r in missing
    )
    known_count = sum(
        int(
            r.get("known_variant_count")
            if r.get("known_variant_count") is not None
            else 1
        )
        for r in known_rows
    )
    total_count = sum(max(1, int(r.get("variant_count") or 1)) for r in rows)
    total_revenue = float(stats.get("revenue") or 0)
    margin = (known_profit / known_revenue * 100.0) if known_revenue > 0 else 0.0
    coverage = known_revenue / total_revenue if total_revenue > 0 else 0.0
    return {
        "cost_total": cost_total,
        "profit": known_profit,
        "net_profit_after_tax": known_net_profit,
        "margin": margin,
        "coverage": max(0.0, min(1.0, coverage)),
        "missing_count": missing_count,
        "known_count": known_count,
        "total_count": total_count,
        "total_revenue": total_revenue,
        "known_revenue": known_revenue,
        "known_payout": known_payout,
        "known_commission": known_commission,
        "known_logistics": known_logistics,
        "missing": missing,
    }


def calculate_business_profit(
    cost_summary: dict[str, Any],
    stats: dict[str, Any],
    settings: dict[str, Any],
    *,
    days: int = 30,
    uzum_expenses: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Apply tax, actual Uzum expenses and external seller expenses.

    The result deliberately keeps cost coverage visible: if some SKUs have no
    cost, net profit is an incomplete estimate and must not be presented as an
    accounting fact.
    """
    period_ratio = max(0.0, float(days)) / 30.0
    revenue = float(stats.get("revenue") or 0)
    tax_percent = max(0.0, min(100.0, float(settings.get("tax_percent") or 0)))
    coverage = max(0.0, min(1.0, float(cost_summary.get("coverage") or 0)))
    missing_count = int(cost_summary.get("missing_count") or 0)
    cost_data_complete = coverage >= 0.999 or (revenue <= 0 and missing_count == 0)
    # When purchasePrice is incomplete, presenting tax for all revenue against
    # profit from only known-cost rows mixes two different bases.  Keep the
    # visible result internally consistent and expose the full-period tax
    # separately for audit.
    known_revenue = float(cost_summary.get("known_revenue") or 0)
    tax_basis_revenue = revenue if cost_data_complete else known_revenue
    calculation_payout = (
        float(stats.get("payout_total") or 0)
        if cost_data_complete
        else float(cost_summary.get("known_payout") or 0)
    )
    calculation_commission = (
        float(stats.get("commission") or 0)
        if cost_data_complete
        else float(cost_summary.get("known_commission") or 0)
    )
    calculation_logistics = (
        float(stats.get("logistics") or 0)
        if cost_data_complete
        else float(cost_summary.get("known_logistics") or 0)
    )
    payout_residual = (
        tax_basis_revenue
        - calculation_payout
        - calculation_commission
        - calculation_logistics
    )
    other_payout_deductions = max(0.0, payout_residual)
    payout_adjustment = max(0.0, -payout_residual)
    tax_expense = tax_basis_revenue * tax_percent / 100.0
    full_period_tax_expense = revenue * tax_percent / 100.0
    advertising = max(0.0, float(settings.get("advertising_monthly") or 0)) * period_ratio
    # Paid storage is loaded from the booked Uzum expense ledger below.  Keep
    # the legacy value only for transparency and never deduct it a second time.
    legacy_storage = max(0.0, float(settings.get("storage_monthly") or 0)) * period_ratio
    storage = 0.0
    other = max(0.0, float(settings.get("other_monthly") or 0)) * period_ratio
    expense_summary = dict(uzum_expenses or {})
    uzum_expenses_available = bool(expense_summary.get("available", uzum_expenses is None))
    signed_expense_total = float(expense_summary.get("total") or 0)
    uzum_expense_deductions = float(
        expense_summary.get("deductions")
        if expense_summary.get("deductions") is not None
        else max(0.0, signed_expense_total)
    )
    uzum_expense_refunds = float(
        expense_summary.get("refunds")
        if expense_summary.get("refunds") is not None
        else max(0.0, -signed_expense_total)
    )
    uzum_expense_total = uzum_expense_deductions - uzum_expense_refunds
    cost_total = float(cost_summary.get("cost_total") or 0)
    known_profit = calculation_payout - cost_total
    external_expense_total = advertising + storage + other
    net_profit = (
        known_profit
        - tax_expense
        - uzum_expense_deductions
        + uzum_expense_refunds
        - external_expense_total
    )
    return {
        "days": int(days),
        "revenue": revenue,
        "commission": float(stats.get("commission") or 0),
        "logistics": float(stats.get("logistics") or 0),
        "payout_total": float(stats.get("payout_total") or 0),
        "calculation_revenue": tax_basis_revenue,
        "calculation_payout": calculation_payout,
        "calculation_commission": calculation_commission,
        "calculation_logistics": calculation_logistics,
        "other_payout_deductions": other_payout_deductions,
        "payout_adjustment": payout_adjustment,
        "cost_total": cost_total,
        "known_profit": known_profit,
        "tax_expense": tax_expense,
        "tax_percent": tax_percent,
        "full_period_tax_expense": full_period_tax_expense,
        "tax_basis_revenue": tax_basis_revenue,
        "uzum_expense_total": uzum_expense_total,
        "uzum_expense_deductions": uzum_expense_deductions,
        "uzum_expense_refunds": uzum_expense_refunds,
        "uzum_storage_expense": float(expense_summary.get("storage") or 0),
        "uzum_advertising_expense": float(expense_summary.get("advertising") or 0),
        "uzum_penalty_expense": float(expense_summary.get("penalty") or 0),
        "uzum_other_expense": float(expense_summary.get("other") or 0),
        "uzum_order_charge_already_in_payout": float(
            expense_summary.get("order_charge") or 0
        ),
        "uzum_expenses_available": uzum_expenses_available,
        "advertising_expense": advertising,
        "storage_expense": storage,
        "legacy_storage_expense_ignored": legacy_storage,
        "other_expense": other,
        "external_expense_total": external_expense_total,
        "operating_expenses": (
            tax_expense + uzum_expense_total + advertising + storage + other
        ),
        "net_profit": net_profit,
        "net_margin": (net_profit / revenue * 100.0) if revenue > 0 else 0.0,
        "coverage": coverage,
        "complete": cost_data_complete and uzum_expenses_available,
        "missing_count": missing_count,
    }


def _format_profit_bridge_lines(
    business: dict[str, Any],
    *,
    lang: str = "ru",
) -> list[str]:
    """Return one reconciled, human-readable path from revenue to result."""
    uz = normalize_lang(lang) == "uz"
    complete = bool(business.get("complete"))
    result_label = (
        "Sof foyda"
        if uz and complete
        else "Ma’lum ma’lumotlar bo‘yicha natija"
        if uz
        else "Чистая прибыль"
        if complete
        else "Результат по известным данным"
    )
    lines = [
        "🧮 <b>Natija qanday hisoblandi</b>" if uz else "🧮 <b>Как получился результат</b>",
        f"1. Tushum: <b>{_format_money(float(business.get('calculation_revenue') or 0))}</b>"
        if uz
        else f"1. Выручка: <b>{_format_money(float(business.get('calculation_revenue') or 0))}</b>",
        f"2. − Uzum komissiyasi: <b>{_format_money(float(business.get('calculation_commission') or 0))}</b>"
        if uz
        else f"2. − Комиссия Uzum: <b>{_format_money(float(business.get('calculation_commission') or 0))}</b>",
        f"3. − Logistika: <b>{_format_money(float(business.get('calculation_logistics') or 0))}</b>"
        if uz
        else f"3. − Логистика: <b>{_format_money(float(business.get('calculation_logistics') or 0))}</b>",
    ]
    other_payout = float(business.get("other_payout_deductions") or 0)
    payout_adjustment = float(business.get("payout_adjustment") or 0)
    lines.append(
        f"4. − To‘lov ichidagi boshqa ushlanmalar: <b>{_format_money(other_payout)}</b>"
        if uz
        else f"4. − Другие удержания внутри выплаты: <b>{_format_money(other_payout)}</b>"
    )
    if payout_adjustment > 0.5:
        lines.append(
            f"4a. + Uzum to‘lov tuzatishi: <b>{_format_money(payout_adjustment)}</b>"
            if uz
            else f"4а. + Корректировка выплаты Uzum: <b>{_format_money(payout_adjustment)}</b>"
        )
    uzum_breakdown_values = (
        float(business.get("uzum_storage_expense") or 0),
        float(business.get("uzum_advertising_expense") or 0),
        float(business.get("uzum_penalty_expense") or 0),
        float(business.get("uzum_other_expense") or 0),
    )
    uzum_breakdown = (
        f"   ↳ saqlash: {_format_money(uzum_breakdown_values[0])} · reklama: {_format_money(uzum_breakdown_values[1])} · "
        f"jarima: {_format_money(uzum_breakdown_values[2])} · boshqa: {_format_money(uzum_breakdown_values[3])}"
        if uz
        else f"   ↳ хранение: {_format_money(uzum_breakdown_values[0])} · реклама: {_format_money(uzum_breakdown_values[1])} · "
        f"штрафы: {_format_money(uzum_breakdown_values[2])} · прочее: {_format_money(uzum_breakdown_values[3])}"
    )
    lines.extend(
        [
            f"= To‘lovga: <b>{_format_money(float(business.get('calculation_payout') or 0))}</b>"
            if uz
            else f"= К выплате: <b>{_format_money(float(business.get('calculation_payout') or 0))}</b>",
            f"5. − Tannarx: <b>{_format_money(float(business.get('cost_total') or 0))}</b>"
            if uz
            else f"5. − Себестоимость: <b>{_format_money(float(business.get('cost_total') or 0))}</b>",
            f"= Soliqdan oldingi foyda: <b>{_format_money(float(business.get('known_profit') or 0))}</b>"
            if uz
            else f"= Прибыль до налога: <b>{_format_money(float(business.get('known_profit') or 0))}</b>",
            f"6. − Soliq ({float(business.get('tax_percent') or 0):g}%): <b>{_format_money(float(business.get('tax_expense') or 0))}</b>"
            if uz
            else f"6. − Налог ({float(business.get('tax_percent') or 0):g}%): <b>{_format_money(float(business.get('tax_expense') or 0))}</b>",
            f"7. − Uzum qo‘shimcha xarajatlari: <b>{_format_money(float(business.get('uzum_expense_deductions') or 0))}</b>"
            if uz
            else f"7. − Доп. расходы Uzum: <b>{_format_money(float(business.get('uzum_expense_deductions') or 0))}</b>",
            *([uzum_breakdown] if any(abs(value) > 0.001 for value in uzum_breakdown_values) else []),
            f"8. + Uzum qaytargan mablag‘: <b>{_format_money(float(business.get('uzum_expense_refunds') or 0))}</b>"
            if uz
            else f"8. + Возвраты от Uzum: <b>{_format_money(float(business.get('uzum_expense_refunds') or 0))}</b>",
            f"9. − Tashqi xarajatlar: <b>{_format_money(float(business.get('external_expense_total') or 0))}</b>"
            if uz
            else f"9. − Внешние расходы: <b>{_format_money(float(business.get('external_expense_total') or 0))}</b>",
            f"<b>= {result_label}: {_format_money(float(business.get('net_profit') or 0))}</b>",
        ]
    )
    lines.append(
        "<i>Komissiya va logistika «to‘lovga» summasida allaqachon hisobga olingan va ikkinchi marta ayrilmaydi.</i>"
        if uz
        else "<i>Комиссия и логистика уже учтены в «к выплате» и второй раз не вычитаются.</i>"
    )
    if not complete:
        lines.append(
            "⚠️ Hisob faqat tannarxi ma’lum bo‘lgan savdolar bo‘yicha."
            if uz
            else "⚠️ Расчёт относится только к продажам с известной себестоимостью."
        )
    return lines


def _format_profit_report(shop_id: int, rows: list[dict[str, Any]], stats: dict[str, Any], lang: str = "ru") -> str:
    summary = _profit_summary_from_unit_rows(rows, stats)
    top_profit = sorted([r for r in rows if r.get("cost_per_unit") is not None], key=lambda r: float(r.get("profit") or 0), reverse=True)[:10]
    if lang == "uz":
        lines = [
            "💰 <b>30 kunlik foyda</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            "",
            f"💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"🏷 Uzum komissiyasi: <b>{_format_money(float(stats.get('commission') or 0))}</b>",
            f"🚚 Logistika: <b>{_format_money(float(stats.get('logistics') or 0))}</b>",
            f"📦 Tannarx: <b>{_format_money(float(summary['cost_total']))}</b>",
            "",
            f"✅ To‘lovga: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
            f"💰 Hisobiy foyda: <b>{_format_money(float(summary['profit']))}</b>",
            f"📈 Marja: <b>{float(summary['margin']):.1f}%</b>",
            f"📌 Tannarx bilan qamrov: <b>{float(summary['coverage']) * 100:.1f}%</b>",
        ]
        if summary["missing_count"]:
            lines.append(f"\n⚠️ Uzum tannarx bermagan SKU: <b>{summary['missing_count']}</b>")
            lines.append("Tannarx manbasi: faqat Uzum purchasePrice.")
        if top_profit:
            lines.append("\n🏆 <b>Foyda bo‘yicha top tovarlar:</b>")
            for idx, r in enumerate(top_profit, start=1):
                lines.append(f"{idx}. {escape(_short_text(str(r.get('title') or '—'), 55))} — <b>{_format_money(float(r.get('profit') or 0))}</b>")
        return "\n".join(lines)
    lines = [
        "💰 <b>Прибыль за 30 дней</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        "",
        f"💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
        f"🏷 Комиссия Uzum: <b>{_format_money(float(stats.get('commission') or 0))}</b>",
        f"🚚 Логистика: <b>{_format_money(float(stats.get('logistics') or 0))}</b>",
        f"📦 Себестоимость: <b>{_format_money(float(summary['cost_total']))}</b>",
        "",
        f"✅ К выплате: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
        f"💰 Расчётная прибыль: <b>{_format_money(float(summary['profit']))}</b>",
        f"📈 Маржа: <b>{float(summary['margin']):.1f}%</b>",
        f"📌 Покрытие себестоимостью: <b>{float(summary['coverage']) * 100:.1f}%</b>",
    ]
    if summary["missing_count"]:
        lines.append(f"\n⚠️ Uzum не передал себестоимость: <b>{summary['missing_count']}</b> SKU")
        lines.append("Источник себестоимости: только Uzum purchasePrice.")
    if top_profit:
        lines.append("\n🏆 <b>Топ товаров по прибыли:</b>")
        for idx, r in enumerate(top_profit, start=1):
            lines.append(f"{idx}. {escape(_short_text(str(r.get('title') or '—'), 55))} — <b>{_format_money(float(r.get('profit') or 0))}</b>")
    return "\n".join(lines)


@dp.message(Command("profit", "unit_profit", "profit_report"))
async def profit_report(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    await answer_message(message, "⌛ Foydani hisoblayapman..." if lang == "uz" else "⌛ Считаю прибыль...", reply_markup=sales_menu_for_message(message))
    try:
        rows, stats, _ = await _unit_economy_for_shop(client, telegram_id, shop_id, days=30)
        summary_stats = _profit_summary_from_unit_rows(rows, stats)
        finance_settings = ensure_finance_settings(telegram_id, shop_id)
        expense_from, expense_to = _days_range_ms(30)
        uzum_expenses = await load_uzum_expense_summary(
            client,
            shop_id,
            expense_from,
            expense_to,
        )
        business_profit = calculate_business_profit(
            summary_stats,
            stats,
            finance_settings,
            days=30,
            uzum_expenses=uzum_expenses,
        )
        known = sorted(
            [r for r in rows if r.get("cost_per_unit") is not None],
            key=lambda r: float(r.get("net_profit") or 0),
            reverse=True,
        )
        complete_profit = bool(business_profit.get("complete"))
        result_label = (
            "Sof foyda"
            if lang == "uz" and complete_profit
            else "Ma’lum ma’lumotlar bo‘yicha natija"
            if lang == "uz"
            else "Чистая прибыль"
            if complete_profit
            else "Результат по известным данным"
        )
        coverage = float(summary_stats.get("coverage") or 0)
        short_caption = (
            "💰 <b>30 kunlik foyda</b>\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"💵 Tushum: <b>{_format_money(float(business_profit.get('calculation_revenue') or 0))}</b>\n"
            f"✅ To‘lovga: <b>{_format_money(float(business_profit.get('calculation_payout') or 0))}</b>\n"
            f"💰 {result_label}: <b>{_format_money(float(business_profit.get('net_profit') or 0))}</b>\n"
            f"📌 Tannarx qamrovi: <b>{coverage * 100:.1f}%</b>\n"
            "📎 Batafsil hisob va barcha tovarlar PDF faylda."
            if lang == "uz"
            else "💰 <b>Прибыль за 30 дней</b>\n"
            f"🏪 Магазин: <code>{shop_id}</code>\n"
            f"💵 Выручка: <b>{_format_money(float(business_profit.get('calculation_revenue') or 0))}</b>\n"
            f"✅ К выплате: <b>{_format_money(float(business_profit.get('calculation_payout') or 0))}</b>\n"
            f"💰 {result_label}: <b>{_format_money(float(business_profit.get('net_profit') or 0))}</b>\n"
            f"📌 Покрытие себестоимостью: <b>{coverage * 100:.1f}%</b>\n"
            "📎 Подробный расчёт и все товары находятся в PDF."
        )
        sent = await _send_detail_pdf_document(
            message,
            kind="profit",
            payload={
                "shop_id": shop_id,
                "generated_at": datetime.now(UZT).replace(tzinfo=None),
                "period_label": _pdf_report_period_label(
                    expense_from,
                    expense_to,
                ),
                "summary": {
                    "units": float(stats.get("units") or 0),
                    "revenue": float(
                        business_profit.get("calculation_revenue") or 0
                    ),
                    "payout": float(
                        business_profit.get("calculation_payout") or 0
                    ),
                    "net_profit": float(
                        business_profit.get("net_profit") or 0
                    ),
                    "coverage": coverage,
                    "missing_count": int(
                        summary_stats.get("missing_count") or 0
                    ),
                    "known_count": int(
                        summary_stats.get("known_count") or 0
                    ),
                    "known_revenue": float(
                        summary_stats.get("known_revenue") or 0
                    ),
                },
                "business_profit": business_profit,
                "rows": rows,
            },
            lang=lang,
            caption=short_caption,
            reply_markup=sales_menu_for_message(message),
        )
        if sent:
            return
        await answer_message(
            message,
            (
                "⚠️ PDF faylini yaratib bo‘lmadi. Ma’lumotlarni chatda ko‘rsataman."
                if lang == "uz"
                else "⚠️ Не удалось сформировать PDF. Показываю данные в чате."
            ),
            reply_markup=sales_menu_for_message(message),
        )
        title = (
            "💰 <b>30 kunlik sof foyda</b>" if complete_profit else "💰 <b>Ma’lum tannarx bo‘yicha hisob</b>"
        ) if lang == "uz" else (
            "💰 <b>Чистая прибыль за 30 дней</b>" if complete_profit else "💰 <b>Расчёт по известной себестоимости</b>"
        )
        summary = [
            f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
            "",
            *_format_profit_bridge_lines(business_profit, lang=lang),
            f"📌 Tannarx qamrovi: <b>{float(summary_stats['coverage']) * 100:.1f}%</b>"
            if lang == "uz"
            else f"📌 Покрытие себестоимостью: <b>{float(summary_stats['coverage']) * 100:.1f}%</b>",
            (
                "ℹ️ Tovar foydasi soliqdan keyin, lekin umumiy Uzum va tashqi xarajatlarni taqsimlamasdan ko‘rsatiladi."
                if lang == "uz"
                else "ℹ️ Прибыль товара показана после налога, но без распределения общих расходов Uzum и внешних расходов."
            ),
        ]
        if summary_stats["missing_count"]:
            summary.append(f"⚠️ Uzum tannarx bermagan SKU: <b>{summary_stats['missing_count']}</b>" if lang == "uz" else f"⚠️ Uzum не передал себестоимость: <b>{summary_stats['missing_count']}</b> SKU")
            summary.append(
                "ℹ️ Natija yakuniy sof foyda emas: Uzum barcha SKU tannarxini bermagan."
                if lang == "uz"
                else "ℹ️ Это не окончательная чистая прибыль: Uzum передал себестоимость не для всех SKU."
            )
        if not business_profit.get("uzum_expenses_available"):
            summary.append(
                "⚠️ Uzum xarajatlari vaqtincha olinmadi; sof foyda to‘liq emas."
                if lang == "uz"
                else "⚠️ Расходы Uzum временно недоступны; чистая прибыль неполная."
            )
        summary.append(
            "⚙️ Xarajatlarni o‘zgartirish: "
            "<b>☰ Yana → 🧮 Moliya → 🧮 Xarajat va soliq</b>"
            if lang == "uz"
            else "⚙️ Изменить налоги и расходы: "
            "<b>☰ Ещё → 🧮 Финансы → 🧮 Расходы и налоги</b>"
        )
        profitable = [item for item in known if float(item.get("net_profit") or 0) >= 0][:5]
        loss_making = sorted(
            [item for item in known if float(item.get("net_profit") or 0) < 0],
            key=lambda item: float(item.get("net_profit") or 0),
        )[:5]
        display_rows = profitable + loss_making
        if display_rows:
            summary.append(
                "Quyida eng foydali 5 ta va zarar keltiruvchi 5 tagacha tovar."
                if lang == "uz"
                else "Ниже — до 5 самых прибыльных и до 5 убыточных товаров."
            )
        items: list[str] = []
        for idx, r in enumerate(display_rows, start=1):
            title_raw = str(r.get("title") or "—")
            title_item = escape(_short_text(title_raw, 70))
            sku = escape(_short_text(_distinct_sku_for_display(title_raw, r.get("sku")), 55))
            sku_line = (
                f"\n🔖 Variant / SKU: <code>{sku}</code>"
                if sku and lang == "uz"
                else f"\n🔖 Вариант / SKU: <code>{sku}</code>"
                if sku
                else ""
            )
            net_profit = float(r.get("net_profit") or 0)
            roi = r.get("roi")
            roi_text = "—" if roi is None else f"{float(roi):.1f}%"
            if lang == "uz":
                items.append(
                    f"{idx}. <b>{title_item}</b>{sku_line}\n"
                    f"Tushum: {_format_money(float(r.get('revenue') or 0))} · To‘lovga: {_format_money(float(r.get('payout') or 0))}\n"
                    f"Tannarx: {_format_money(float(r.get('cost_total') or 0))} · Soliq: {_format_money(float(r.get('tax_expense') or 0))}\n"
                    f"💰 Tovar foydasi: <b>{_format_money(net_profit)}</b> · ROI: <b>{roi_text}</b>"
                )
            else:
                items.append(
                    f"{idx}. <b>{title_item}</b>{sku_line}\n"
                    f"Выручка: {_format_money(float(r.get('revenue') or 0))} · К выплате: {_format_money(float(r.get('payout') or 0))}\n"
                    f"Себестоимость: {_format_money(float(r.get('cost_total') or 0))} · Налог: {_format_money(float(r.get('tax_expense') or 0))}\n"
                    f"💰 Прибыль товара: <b>{_format_money(net_profit)}</b> · ROI: <b>{roi_text}</b>"
                )
        if not items:
            items = ["Uzum tannarx bergan savdolar hali yo‘q." if lang == "uz" else "Пока нет продаж, для которых Uzum передал себестоимость."]
        await send_paginated_list(message, kind="profit", title=title, summary=summary, items=items, section="sales", reply_markup=sales_menu_for_message(message))
    except Exception as e:
        await send_api_error(message, e)


@dp.message(F.text == "💰 Foyda")
@dp.message(F.text == "💰 Прибыль")
@dp.message(F.text == "💰 30 kunlik foyda")
@dp.message(F.text == "💰 Прибыль 30 дней")
async def button_profit_report_near_unit(message: Message) -> None:
    await profit_report(message)


@dp.message(F.text == "📥 Tannarx Excel")
@dp.message(F.text == "📥 Себестоимость Excel")
@dp.message(F.text == "🔄 Uzum tannarxi")
@dp.message(F.text == "🔄 Себестоимость Uzum")
async def button_costs_excel_near_unit(message: Message, state: FSMContext) -> None:
    await state.clear()
    await show_uzum_cost_status(message)


@dp.message(F.text == "🧾 Unit iqtisodiyot")
@dp.message(F.text == "🧾 Юнит-экономика")
async def button_unit_economy(message: Message) -> None:
    await unit_economy(message)

@dp.message(F.text == "🌐 Barcha do‘konlar")
@dp.message(F.text == "🌐 Все магазины")
async def button_all_shops(message: Message) -> None:
    await balance_all_shops(message)


@dp.message(F.text == "🏆 Top tovarlar")
@dp.message(F.text == "🏆 Топ товаров")
async def button_top_products(message: Message) -> None:
    await top_products(message)


@dp.message(F.text == "🐢 Sotilmayapti")
@dp.message(F.text == "🐢 Не продаётся")
async def button_dead_stock(message: Message) -> None:
    await dead_stock(message)


@dp.message(F.text == "🌙 Ertalabki hisobot")
@dp.message(F.text == "🌙 Утренний отчёт")
@dp.message(F.text == "🌙 Qisqa hisobot")
@dp.message(F.text == "🌙 Краткий отчёт")
@dp.message(F.text == "🌙 Kechagi xulosa")
@dp.message(F.text == "🌙 Сводка за вчера")
@dp.message(F.text == "🌙 Kechagi hisobot")
@dp.message(F.text == "🌙 Отчёт за вчера")
async def button_morning_report(message: Message) -> None:
    await morning_report(message)


@dp.message(F.text == "⚠️ Qoldiq prognozi")
@dp.message(F.text == "⚠️ Прогноз остатков")
async def button_smart_lowstock(message: Message) -> None:
    await smart_lowstock(message)


_daily_report_sent: set[tuple[int, str]] = set()


@schema_once
def init_daily_report_delivery_table() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS daily_report_delivery (
                telegram_id INTEGER NOT NULL,
                report_date TEXT NOT NULL,
                sent_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, report_date)
            )
            """
        )
        conn.commit()


def daily_report_was_sent(telegram_id: int, report_date: str) -> bool:
    init_daily_report_delivery_table()
    with db.connect() as conn:
        row = conn.execute(
            "SELECT 1 FROM daily_report_delivery WHERE telegram_id = ? AND report_date = ?",
            (int(telegram_id), str(report_date)),
        ).fetchone()
    return row is not None


def mark_daily_report_sent(telegram_id: int, report_date: str) -> None:
    init_daily_report_delivery_table()
    with db.connect() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO daily_report_delivery (telegram_id, report_date, sent_at)
            VALUES (?, ?, ?)
            """,
            (int(telegram_id), str(report_date), _dt_to_db(_utc_now()) or ""),
        )
        conn.execute(
            "DELETE FROM daily_report_delivery WHERE report_date < ?",
            ((datetime.now(UZT) - timedelta(days=60)).strftime("%Y-%m-%d"),),
        )
        conn.commit()


init_daily_report_delivery_table()


def _connected_users_basic() -> list[dict[str, Any]]:
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT telegram_id, uzum_token_encrypted, default_shop_id
            FROM users
            WHERE uzum_token_encrypted IS NOT NULL
            """
        ).fetchall()
    return [
        dict(row)
        for row in rows
        if has_active_subscription(int(row["telegram_id"]))
        and telegram_delivery_allowed(int(row["telegram_id"]))
    ]


async def _build_scheduled_period_text(
    telegram_id: int,
    client: UzumClient,
    *,
    days: int,
    kind: str,
    respect_access_pause: bool = False,
) -> str:
    lang = get_user_language(telegram_id)
    now = datetime.now(UZT)
    date_to = int(now.timestamp() * 1000)
    date_from = int((now - timedelta(days=days)).timestamp() * 1000)
    shift = days * 24 * 60 * 60 * 1000
    stats, per_shop, shops_count = await _all_shops_finance_stats(
        telegram_id,
        client,
        date_from,
        date_to,
        respect_access_pause=respect_access_pause,
    )
    previous, _, _ = await _all_shops_finance_stats(
        telegram_id,
        client,
        date_from - shift,
        date_to - shift,
        respect_access_pause=respect_access_pause,
    )
    revenue_change = _format_change(
        _percent_change(float(stats.get("revenue") or 0), float(previous.get("revenue") or 0)),
        lang=lang,
    )
    payout_change = _format_change(
        _percent_change(float(stats.get("payout_total") or 0), float(previous.get("payout_total") or 0)),
        lang=lang,
    )
    top = list(stats.get("top_products") or [])[:3]
    if lang == "uz":
        title = "📅 <b>Haftalik boshqaruv hisoboti</b>" if kind == "weekly" else "🗓 <b>Oylik boshqaruv hisoboti</b>"
        lines = [
            title,
            f"Davr: <b>{days} kun</b> | Do‘konlar: <b>{shops_count}</b>",
            "",
            f"🛒 Buyurtma: <b>{int(stats.get('orders') or 0)}</b> | 📦 Sotildi: <b>{float(stats.get('units') or 0):.0f}</b>",
            f"❌ Bekor: <b>{int(stats.get('cancelled') or 0)}</b> | ↩️ Qaytarish: <b>{float(stats.get('returns') or 0):.0f}</b>",
            f"💵 Tushum: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
            f"✅ To‘lovga: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
            f"🔄 Oldingi davrga: tushum {revenue_change}, to‘lov {payout_change}",
        ]
        if per_shop:
            lines.extend(["", "<b>Do‘konlar bo‘yicha:</b>", *per_shop[:10]])
        if top:
            lines.extend(["", "🏆 <b>Top-3:</b>"])
            lines.extend(
                f"{index}. {escape(_short_text(str(item.get('title') or '—'), 55))} — {_format_money(float(item.get('revenue') or 0))}"
                for index, item in enumerate(top, start=1)
            )
        lines.extend(
            ["", "💼 Keyingi qadamlar: <b>📍 Bugun → 🚨 Hozir muhim</b>"]
        )
        return "\n".join(lines)

    title = "📅 <b>Еженедельный управленческий отчёт</b>" if kind == "weekly" else "🗓 <b>Ежемесячный управленческий отчёт</b>"
    lines = [
        title,
        f"Период: <b>{days} дней</b> | Магазинов: <b>{shops_count}</b>",
        "",
        f"🛒 Заказов: <b>{int(stats.get('orders') or 0)}</b> | 📦 Продано: <b>{float(stats.get('units') or 0):.0f}</b>",
        f"❌ Отмен: <b>{int(stats.get('cancelled') or 0)}</b> | ↩️ Возвратов: <b>{float(stats.get('returns') or 0):.0f}</b>",
        f"💵 Выручка: <b>{_format_money(float(stats.get('revenue') or 0))}</b>",
        f"✅ К выплате: <b>{_format_money(float(stats.get('payout_total') or 0))}</b>",
        f"🔄 К предыдущему периоду: выручка {revenue_change}, выплата {payout_change}",
    ]
    if per_shop:
        lines.extend(["", "<b>По магазинам:</b>", *per_shop[:10]])
    if top:
        lines.extend(["", "🏆 <b>Топ-3:</b>"])
        lines.extend(
            f"{index}. {escape(_short_text(str(item.get('title') or '—'), 55))} — {_format_money(float(item.get('revenue') or 0))}"
            for index, item in enumerate(top, start=1)
        )
    lines.extend(
        ["", "💼 Следующие действия: <b>📍 Сегодня → 🚨 Важно сейчас</b>"]
    )
    return "\n".join(lines)


async def daily_report_loop() -> None:
    await asyncio.sleep(90)
    logging.info("Personal scheduled reports loop started")
    while True:
        try:
            now = datetime.now(UZT)
            for row in _connected_users_basic():
                telegram_id = int(row["telegram_id"])
                access_level = subscription_access_level(telegram_id)
                premium = access_level in {"admin", "paid"}
                settings = ensure_product_settings(telegram_id)
                due: list[tuple[str, str, int]] = []
                if int(settings.get("daily_enabled") or 0) and now.hour >= int(settings.get("daily_hour") or 0):
                    due.append(("daily", now.strftime("%Y-%m-%d"), 1))
                if (
                    premium
                    and int(settings.get("weekly_enabled") or 0)
                    and now.weekday() == int(settings.get("weekly_weekday") or 0)
                    and now.hour >= int(settings.get("weekly_hour") or 0)
                ):
                    iso = now.isocalendar()
                    due.append(("weekly", f"{iso.year}-W{iso.week:02d}", 7))
                if (
                    premium
                    and int(settings.get("monthly_enabled") or 0)
                    and now.day == int(settings.get("monthly_day") or 1)
                    and now.hour >= int(settings.get("monthly_hour") or 0)
                ):
                    due.append(("monthly", now.strftime("%Y-%m"), 30))
                if not due:
                    continue
                try:
                    token = cipher.decrypt(row["uzum_token_encrypted"])
                    client = UzumClient(
                        token,
                        UZUM_API_BASE_URL,
                        language=get_user_language(telegram_id),
                    )
                except Exception:
                    logging.exception("Scheduled report: token failed user=%s", telegram_id)
                    continue
                for kind, period_key, days in due:
                    if scheduled_report_was_sent(telegram_id, kind, period_key):
                        continue
                    try:
                        text = (
                            await _build_morning_report_text(
                                telegram_id,
                                client,
                                respect_access_pause=True,
                            )
                            if kind == "daily"
                            else await _build_scheduled_period_text(
                                telegram_id,
                                client,
                                days=days,
                                kind=kind,
                                respect_access_pause=True,
                            )
                        )
                        await send_bot_message(telegram_id, text, reply_markup=main_menu_for_user(telegram_id))
                        mark_scheduled_report_sent(telegram_id, kind, period_key)
                        if kind == "daily":
                            mark_daily_report_sent(telegram_id, period_key)
                        await asyncio.sleep(0.5)
                    except TelegramForbiddenError as error:
                        mark_telegram_delivery_blocked(telegram_id, error)
                        logging.warning(
                            "Scheduled reports paused user=%s kind=%s reason=bot_blocked",
                            telegram_id,
                            kind,
                        )
                        break
                    except BackgroundUzumAccessPaused:
                        logging.info(
                            "Scheduled report skipped user=%s kind=%s reason=uzum_access_paused",
                            telegram_id,
                            kind,
                        )
                        break
                    except Exception:
                        logging.exception("Scheduled report failed user=%s kind=%s", telegram_id, kind)
        except Exception:
            logging.exception("Scheduled report loop error")
        await asyncio.sleep(600)


async def subscription_reminder_loop() -> None:
    await asyncio.sleep(120)
    logging.info(
        "Subscription draft loop started. Enabled: %s. Admin digest hour UZT: %s. Windows: %s",
        SUBSCRIPTION_REMINDERS,
        SUBSCRIPTION_ADMIN_DIGEST_HOUR_UZT,
        SUBSCRIPTION_REMINDER_DAYS,
    )
    while True:
        try:
            if SUBSCRIPTION_REMINDERS:
                now_uzt = datetime.now(UZT)
                today_key = now_uzt.strftime("%Y-%m-%d")
                last_digest_day = _subscription_automation_state_get("last_admin_digest_day")
                if now_uzt.hour >= SUBSCRIPTION_ADMIN_DIGEST_HOUR_UZT and last_digest_day != today_key:
                    summary = refresh_subscription_reminder_queue()
                    rows = list_pending_subscription_reminders(500)
                    digest = build_subscription_action_digest(rows, int(summary.get("created") or 0))
                    sent_to_admin = False
                    for admin_id in sorted(all_admin_ids()):
                        try:
                            await send_bot_message(
                                admin_id,
                                digest,
                                reply_markup=subscription_queue_markup(rows) or ADMIN_PANEL_MENU_RU,
                            )
                            sent_to_admin = True
                            await asyncio.sleep(0.2)
                        except Exception:
                            logging.exception("Subscription action digest failed for admin=%s", admin_id)
                    if sent_to_admin:
                        _subscription_automation_state_set("last_admin_digest_day", today_key)
                    elif not all_admin_ids():
                        logging.error("Subscription action digest skipped: no admin roles configured")
        except Exception:
            logging.exception("Subscription draft loop error")
        await asyncio.sleep(3600)


def _demo_notice_candidates() -> list[dict[str, Any]]:
    init_subscription_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT
                s.telegram_id,
                s.trial_started_at,
                s.trial_until,
                s.subscription_until,
                s.blocked,
                n.connected_notice_sent_at,
                n.day_before_notice_sent_at,
                n.expired_notice_sent_at
            FROM subscriptions AS s
            JOIN trial_redemptions AS r
              ON r.telegram_id = s.telegram_id
            JOIN users AS u
              ON u.telegram_id = s.telegram_id
            LEFT JOIN trial_notice_state AS n
              ON n.telegram_id = s.telegram_id
            WHERE u.uzum_token_encrypted IS NOT NULL
              AND s.trial_started_at IS NOT NULL
              AND s.trial_until IS NOT NULL
            ORDER BY s.telegram_id
            """
        ).fetchall()
    return [dict(row) for row in rows]


async def trial_lifecycle_once(now: datetime | None = None) -> dict[str, int]:
    """Send the one 24-hour warning and the one service expiry message."""
    now = (now or _utc_now()).astimezone(timezone.utc)
    summary = {"day_before": 0, "expired": 0, "skipped": 0}
    for row in _demo_notice_candidates():
        telegram_id = int(row["telegram_id"])
        if (
            is_admin(telegram_id)
            or int(row.get("blocked") or 0) == 1
            or not telegram_delivery_allowed(telegram_id)
        ):
            summary["skipped"] += 1
            continue
        paid_until = _dt_from_db(row.get("subscription_until"))
        if paid_until and paid_until > now:
            summary["skipped"] += 1
            continue
        trial_until = _dt_from_db(row.get("trial_until"))
        if trial_until is None:
            summary["skipped"] += 1
            continue

        lang = get_user_language(telegram_id)
        notice: str | None = None
        if trial_until <= now:
            if not row.get("expired_notice_sent_at"):
                notice = "expired"
                text = (
                    "⛔ <b>Bepul demo-kirish tugadi</b>\n\n"
                    "Uzum ulanishi, do‘konlar va barcha sozlamalar saqlangan. "
                    "API-kalitni qayta ulash shart emas.\n\n"
                    "To‘liq kirish uchun tarifni tanlang 👇"
                    if lang == "uz"
                    else "⛔ <b>Бесплатный демо-доступ закончился</b>\n\n"
                    "Подключение Uzum, магазины и все настройки сохранены. "
                    "Повторно подключать API-ключ не нужно.\n\n"
                    "Для полного доступа выберите тариф 👇"
                )
                markup: Any = payment_plan_markup(lang, feedback=True)
        elif trial_until - now <= timedelta(hours=24):
            if not row.get("day_before_notice_sent_at"):
                notice = "day_before"
                text = (
                    "⏳ <b>Bepul demo-kirish tugashiga 24 soatdan kam qoldi</b>\n\n"
                    f"Qoldi: <b>{demo_remaining_text(telegram_id, lang)}</b>.\n"
                    "Ulanish va sozlamalar saqlanadi. Uzluksiz ishlash uchun tarifni tanlang."
                    if lang == "uz"
                    else "⏳ <b>До конца бесплатного демо-доступа меньше 24 часов</b>\n\n"
                    f"Осталось: <b>{demo_remaining_text(telegram_id, lang)}</b>.\n"
                    "Подключение и настройки сохранятся. Выберите тариф, чтобы работа не прерывалась."
                )
                markup = demo_capabilities_markup(lang)

        if notice is None:
            continue
        try:
            await send_bot_message(
                telegram_id,
                text,
                reply_markup=markup,
            )
            mark_trial_notice_sent(telegram_id, notice)
            summary[notice] += 1
        except TelegramForbiddenError as error:
            mark_telegram_delivery_blocked(telegram_id, error)
            summary["skipped"] += 1
        except Exception:
            logging.exception(
                "Demo lifecycle notice failed user=%s notice=%s",
                telegram_id,
                notice,
            )
        await asyncio.sleep(0.1)
    return summary


async def trial_lifecycle_loop() -> None:
    await asyncio.sleep(45)
    logging.info("Demo lifecycle loop started: one 24h warning + one expiry notice")
    while True:
        try:
            await trial_lifecycle_once()
        except Exception:
            logging.exception("Demo lifecycle loop error")
        await asyncio.sleep(3600)


# --- OPTIMIZED WATCHERS: защита от 429 Too Many Requests ---
# Если один и тот же Uzum API-токен / магазин подключён у нескольких Telegram-пользователей
# (например, владелец и жена), старые watcher-функции делали одинаковый запрос для каждого пользователя.
# Ниже мы переопределяем check_*_once: один запрос на связку token+shop, потом рассылка всем пользователям группы.
def connected_watch_groups(
    *setting_fields: str,
    access_feature: str = "premium",
) -> list[dict[str, Any]]:
    groups: dict[str, dict[str, Any]] = {}
    for row in connected_users_for_order_watch(access_feature):
        telegram_id = int(row["telegram_id"])
        if setting_fields and not any(
            product_setting_enabled(telegram_id, field)
            for field in setting_fields
        ):
            continue
        shop_id = int(row.get("shop_id") or row["default_shop_id"])
        shop_title = str(row.get("shop_title") or "").strip()
        encrypted_token = row["uzum_token_encrypted"]
        # Fernet шифрует один и тот же токен каждый раз по-разному, поэтому
        # группировка по зашифрованной строке не убирала дубли. Сравниваем только
        # безопасные отпечатки расшифрованных токенов и сам токен нигде не сохраняем.
        try:
            raw_token = cipher.decrypt(encrypted_token)
            token_fingerprint = hashlib.sha256(raw_token.encode("utf-8")).hexdigest()
        except Exception:
            token_fingerprint = hashlib.sha256(str(encrypted_token).encode("utf-8")).hexdigest()
        lang = get_user_language(telegram_id)
        # Product titles are localized by Uzum through Accept-Language.  Keep
        # Russian and Uzbek watcher fetches separate so a shared API token can
        # never leak a Russian cached title into an Uzbek notification/report.
        key = hashlib.sha1(
            f"{shop_id}:{token_fingerprint}:{lang}".encode("utf-8")
        ).hexdigest()
        if key not in groups:
            groups[key] = {
                "watch_key": key,
                "shop_id": shop_id,
                "shop_title": shop_title,
                "lang": lang,
                "token_fingerprint": token_fingerprint,
                "uzum_token_encrypted": encrypted_token,
                "telegram_ids": [],
                "shop_titles_by_user": {},
            }
        if telegram_id not in groups[key]["telegram_ids"]:
            groups[key]["telegram_ids"].append(telegram_id)
        if shop_title:
            groups[key]["shop_titles_by_user"][telegram_id] = shop_title
    return list(groups.values())


def _uzum_client_for_group(token: str, group: dict[str, Any]) -> UzumClient:
    return UzumClient(
        token,
        UZUM_API_BASE_URL,
        language=normalize_lang(str(group.get("lang") or "ru")),
    )


def _access_group_for_client(
    client: UzumClient,
    shop_id: int,
    telegram_ids: Iterable[int],
) -> dict[str, Any]:
    """Build the safe identity used by background access circuit breakers."""
    headers = getattr(client, "headers", {}) or {}
    token = str(headers.get("Authorization") or "")
    token_fingerprint = hashlib.sha256(token.encode("utf-8")).hexdigest()
    lang = normalize_lang(
        str(
            headers.get("Accept-Language")
            or getattr(client, "language", "ru")
            or "ru"
        )
    )
    return {
        "watch_key": hashlib.sha1(
            f"{int(shop_id)}:{token_fingerprint}:{lang}".encode("utf-8")
        ).hexdigest(),
        "shop_id": int(shop_id),
        "lang": lang,
        "token_fingerprint": token_fingerprint,
        "telegram_ids": sorted({int(value) for value in telegram_ids}),
    }


_WATCH_STOCK_CACHE: dict[str, tuple[float, list[dict[str, Any]]]] = {}
_WATCH_STOCK_CACHE_LOCKS: dict[str, tuple[Any, asyncio.Lock]] = {}


def _watch_group_key(group: dict[str, Any]) -> str:
    stored = str(group.get("watch_key") or "")
    if stored:
        return stored
    return hashlib.sha1(
        f"{group.get('shop_id')}:{group.get('uzum_token_encrypted')}:{group.get('lang', 'ru')}".encode("utf-8")
    ).hexdigest()


def _watch_stock_cache_key(client: UzumClient, shop_id: int) -> str:
    headers = getattr(client, "headers", {}) or {}
    token = str(headers.get("Authorization") or "")
    token_fingerprint = hashlib.sha1(token.encode("utf-8")).hexdigest() if token else str(id(client))
    language = str(
        headers.get("Accept-Language")
        or getattr(client, "language", "ru")
        or "ru"
    ).lower()
    return f"{int(shop_id)}:{token_fingerprint}:{language}"


def _watch_stock_cache_lock(cache_key: str) -> asyncio.Lock:
    loop = asyncio.get_running_loop()
    stored = _WATCH_STOCK_CACHE_LOCKS.get(cache_key)
    if stored is None or stored[0] is not loop:
        lock = asyncio.Lock()
        _WATCH_STOCK_CACHE_LOCKS[cache_key] = (loop, lock)
        return lock
    return stored[1]


async def _load_watch_stock_rows(
    client: UzumClient,
    shop_id: int,
) -> list[dict[str, Any]]:
    cache_key = _watch_stock_cache_key(client, shop_id)
    now = time.monotonic()
    cached = _WATCH_STOCK_CACHE.get(cache_key)
    if cached and now - cached[0] < WATCH_STOCK_CACHE_SECONDS:
        return cached[1]

    async with _watch_stock_cache_lock(cache_key):
        now = time.monotonic()
        cached = _WATCH_STOCK_CACHE.get(cache_key)
        if cached and now - cached[0] < WATCH_STOCK_CACHE_SECONDS:
            return cached[1]
        rows = await load_sku_rows(client, shop_id, max_pages=50)
        _WATCH_STOCK_CACHE[cache_key] = (time.monotonic(), rows)
        if len(_WATCH_STOCK_CACHE) > 100:
            stale_before = time.monotonic() - WATCH_STOCK_CACHE_SECONDS * 3
            for key, (saved_at, _) in list(_WATCH_STOCK_CACHE.items()):
                if saved_at < stale_before:
                    _WATCH_STOCK_CACHE.pop(key, None)
                    _WATCH_STOCK_CACHE_LOCKS.pop(key, None)
        logging.info(
            "Watcher stock snapshot refreshed shop=%s skus=%s cache=%ss",
            shop_id,
            len(rows),
            WATCH_STOCK_CACHE_SECONDS,
        )
        return rows


async def check_new_orders_once() -> None:
    watcher_name = "Order watcher"
    for group in connected_watch_groups("notify_orders"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        encrypted_token = group["uzum_token_encrypted"]
        telegram_ids = [int(x) for x in group["telegram_ids"]]

        try:
            token = cipher.decrypt(encrypted_token)
            client = _uzum_client_for_group(token, group)
            items: list[dict[str, Any]] = []
            response_keys: set[str] = set()
            for page in range(FBS_ORDER_WATCH_PAGES):
                data = await client.get_fbs_orders(
                    shop_id,
                    status="CREATED",
                    page=page,
                    size=FBS_ORDER_WATCH_PAGE_SIZE,
                )
                page_items = [
                    item
                    for item in extract_items(data)
                    if isinstance(item, dict)
                ]
                for item in page_items:
                    key = order_key(item)
                    if key in response_keys:
                        continue
                    response_keys.add(key)
                    items.append(item)
                if len(page_items) < FBS_ORDER_WATCH_PAGE_SIZE:
                    break
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        def order_event_time(item: dict[str, Any]) -> datetime | None:
            value = pick(
                item,
                "createdAt",
                "dateCreated",
                "createdDate",
                "orderDate",
                "date",
                default=None,
            )
            parsed = _datetime_for_report(value)
            if parsed is None:
                return None
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=UZT)
            return parsed.astimezone(timezone.utc)

        for telegram_id in telegram_ids:
            initialized, new_items = durable_fbs_snapshot(
                db.connect,
                telegram_id=telegram_id,
                shop_id=shop_id,
                items=items,
                key_for=order_key,
                event_time_for=order_event_time,
                initial_lookback_seconds=FBS_INITIAL_LOOKBACK_MINUTES * 60,
            )
            if not initialized:
                logging.info(
                    "Order watcher durable baseline user=%s shop=%s "
                    "orders=%s recovered_recent=%s lookback_minutes=%s",
                    telegram_id,
                    shop_id,
                    len(items),
                    len(new_items),
                    FBS_INITIAL_LOOKBACK_MINUTES,
                )
            if new_items:
                logging.info(
                    "Order watcher queued durable events user=%s shop=%s new=%s",
                    telegram_id,
                    shop_id,
                    len(new_items),
                )
        await _deliver_pending_notifications()
        await asyncio.sleep(0.5)


# --- Уведомления об отменах через Finance API ---
# Отмена в Uzum чаще всего не появляется как новый заказ, а меняет статус уже существующей
# финансовой строки на CANCELED / PARTIALLY_CANCELED. Поэтому обычный watcher новых продаж
# может её не прислать. Этот блок отслеживает именно изменение статуса.
CANCEL_NOTIFICATIONS = os.getenv("CANCEL_NOTIFICATIONS", "1").strip().lower() in {"1", "true", "yes", "on", "да"}
_sale_status_by_user: dict[int, dict[str, str]] = {}


# Переопределяем watcher продаж: теперь он присылает и новые продажи, и новые отмены.


@dp.message(Command("cancel_notify_status", "cancellations_notify_status"))
async def cancel_notify_status(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    req = await require_connection(message)
    if req is None:
        return
    _, _, shop_id = req
    lang = get_user_language(telegram_id)
    enabled = product_setting_enabled(telegram_id, "notify_cancellations")
    if normalize_lang(lang) == "uz":
        text = (
            "❌ <b>Bekor qilingan buyurtmalar xabarnomasi</b>\n\n"
            f"Holat: {'✅ yoqilgan' if enabled else '❌ o‘chirilgan'}\n"
            f"Do‘kon: <code>{shop_id}</code>\n"
            f"Tekshiruv: har <b>{max(60, SALE_CHECK_INTERVAL_SECONDS)}</b> soniyada\n\n"
            "Bot yangi bekor qilingan buyurtmalarni Finance API orqali kuzatadi."
        )
    else:
        text = (
            "❌ <b>Уведомления об отменах</b>\n\n"
            f"Статус: {'✅ включены' if enabled else '❌ выключены'}\n"
            f"Магазин: <code>{shop_id}</code>\n"
            f"Проверка каждые: <b>{max(60, SALE_CHECK_INTERVAL_SECONDS)}</b> сек.\n\n"
            "Бот отслеживает новые отмены через Finance API."
        )
    await answer_message(message, text, reply_markup=main_menu_for_user(telegram_id))


# --- Персональные уведомления, расписание, расходы и поставка ---
AUTOMATION_BOOL_FIELDS = {
    "notify_orders",
    "notify_sales",
    "notify_low_stock",
    "notify_out_of_stock",
    "notify_cancellations",
    "notify_reviews",
    "notify_stock_change",
    "notify_losses",
    "notify_defects",
    "notify_fbo_acceptance",
    "notify_supply_reminders",
    "notify_return_pickup",
    "daily_enabled",
    "weekly_enabled",
    "monthly_enabled",
}

PRODUCT_NUMERIC_LIMITS: dict[str, tuple[float, float]] = {
    "daily_hour": (0, 23),
    "weekly_weekday": (1, 7),
    "weekly_hour": (0, 23),
    "monthly_day": (1, 28),
    "monthly_hour": (0, 23),
    "low_stock_threshold": (0, 100000),
    "lead_time_days": (0, 90),
    "safety_days": (0, 90),
    "target_cover_days": (1, 365),
}

FINANCE_NUMERIC_LIMITS: dict[str, tuple[float, float]] = {
    "tax_percent": (0, 100),
    "advertising_monthly": (0, 10_000_000_000),
    "other_monthly": (0, 10_000_000_000),
}


def _toggle_icon(value: Any) -> str:
    return "✅" if bool(int(value or 0)) else "▫️"


def _weekday_name(value: Any, lang: str) -> str:
    index = max(0, min(6, int(value or 0)))
    ru = ("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
    uz = ("Du", "Se", "Ch", "Pa", "Ju", "Sh", "Ya")
    return (uz if normalize_lang(lang) == "uz" else ru)[index]


def _sales_mode_label(settings: dict[str, Any], lang: str, *, compact: bool = False) -> str:
    mode = _sales_notification_mode_from_settings(settings)
    uz = normalize_lang(lang) == "uz"
    labels = {
        "instant": ("⚡ Сразу", "⚡ Darhol"),
        "hourly": ("🕐 Сводка раз в час", "🕐 Har soatda hisobot"),
        "off": ("🔕 Выключены", "🔕 O‘chirilgan"),
    }
    ru_text, uz_text = labels[mode]
    text = uz_text if uz else ru_text
    if compact and mode == "hourly":
        return "🕐 За час" if not uz else "🕐 Har soat"
    return text


NOTIFICATION_SECTION_FIELDS: dict[str, tuple[str, ...]] = {
    "sales": ("notify_cancellations", "notify_orders"),
    "stock": (
        "notify_low_stock",
        "notify_out_of_stock",
        "notify_stock_change",
        "notify_losses",
        "notify_defects",
        "notify_fbo_acceptance",
        "notify_supply_reminders",
        "notify_return_pickup",
    ),
    "reports": ("daily_enabled", "weekly_enabled", "monthly_enabled"),
}


def _enabled_count(settings: dict[str, Any], fields: Iterable[str]) -> tuple[int, int]:
    field_list = list(fields)
    enabled = sum(1 for field in field_list if bool(int(settings.get(field) or 0)))
    return enabled, len(field_list)


def notification_hub_text(telegram_id: int) -> str:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    shop_count = len(connected_shop_ids_for_user(telegram_id))
    stock_on, stock_total = _enabled_count(row, NOTIFICATION_SECTION_FIELDS["stock"])
    reports_on, reports_total = _enabled_count(row, NOTIFICATION_SECTION_FIELDS["reports"])
    if lang == "uz":
        return (
            "🔔 <b>Xabarnomalar</b>\n\n"
            f"💸 Savdo: <b>{_sales_mode_label(row, lang)}</b>\n"
            f"📦 Ombor va yetkazish: <b>{stock_on}/{stock_total} yoqilgan</b>\n"
            f"📅 Avtohisobotlar: <b>{reports_on}/{reports_total} yoqilgan</b>\n"
            f"⭐ Sharhlar: {_toggle_icon(row.get('notify_reviews'))}\n\n"
            f"🏪 Tezkor xabarnomalar barcha ulangan do‘konlarda ishlaydi: <b>{shop_count}</b>\n\n"
            "Sozlash uchun kerakli guruhni tanlang."
        )
    return (
        "🔔 <b>Уведомления</b>\n\n"
        f"💸 Продажи: <b>{_sales_mode_label(row, lang)}</b>\n"
        f"📦 Склад и поставки: <b>{stock_on}/{stock_total} включено</b>\n"
        f"📅 Автоотчёты: <b>{reports_on}/{reports_total} включено</b>\n"
        f"⭐ Отзывы: {_toggle_icon(row.get('notify_reviews'))}\n\n"
        f"🏪 Оперативные уведомления работают для всех подключённых магазинов: <b>{shop_count}</b>\n\n"
        "Выберите группу — увидите только относящиеся к ней настройки."
    )


def notification_hub_markup(telegram_id: int) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    uz = lang == "uz"
    stock_on, stock_total = _enabled_count(row, NOTIFICATION_SECTION_FIELDS["stock"])
    reports_on, reports_total = _enabled_count(row, NOTIFICATION_SECTION_FIELDS["reports"])
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text=(f"💸 Savdo · {_sales_mode_label(row, lang, compact=True)}" if uz else f"💸 Продажи · {_sales_mode_label(row, lang, compact=True)}"),
            callback_data="notifyhub:sales",
        )],
        [
            InlineKeyboardButton(
                text=(f"📦 Ombor · {stock_on}/{stock_total}" if uz else f"📦 Склад · {stock_on}/{stock_total}"),
                callback_data="notifyhub:stock",
            ),
            InlineKeyboardButton(
                text=(f"📅 Hisobot · {reports_on}/{reports_total}" if uz else f"📅 Отчёты · {reports_on}/{reports_total}"),
                callback_data="notifyhub:reports",
            ),
        ],
        [InlineKeyboardButton(
            text=f"{_toggle_icon(row.get('notify_reviews'))} {'Sharhlar' if uz else 'Отзывы'}",
            callback_data="notifytoggle:main:notify_reviews",
        )],
    ])


def notification_section_text(telegram_id: int, section: str) -> str:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    uz = lang == "uz"
    if section == "sales":
        if uz:
            return (
                "💸 <b>Savdo va buyurtmalar</b>\n\n"
                f"Savdo xabarlari: <b>{_sales_mode_label(row, lang)}</b>\n"
                f"Bekor qilishlar: {_toggle_icon(row.get('notify_cancellations'))}\n"
                f"Yangi FBS buyurtmalar: {_toggle_icon(row.get('notify_orders'))}\n\n"
                "Kichik do‘kon uchun «Darhol», ko‘p savdo bo‘lsa «Har soat» rejimini tanlang."
            )
        return (
            "💸 <b>Продажи и заказы</b>\n\n"
            f"Продажи: <b>{_sales_mode_label(row, lang)}</b>\n"
            f"Отмены: {_toggle_icon(row.get('notify_cancellations'))}\n"
            f"Новые FBS-заказы: {_toggle_icon(row.get('notify_orders'))}\n\n"
            "Для небольшого магазина выберите «Сразу», для большого — «Сводка раз в час»."
        )
    if section == "stock":
        if uz:
            return (
                "📦 <b>Ombor va yetkazish</b>\n\n"
                f"Kam qoldiq: {_toggle_icon(row.get('notify_low_stock'))} (≤ {int(row.get('low_stock_threshold') or 0)})\n"
                f"Tovar tugashi: {_toggle_icon(row.get('notify_out_of_stock'))}\n"
                f"Qoldiq o‘zgarishi: {_toggle_icon(row.get('notify_stock_change'))}\n"
                f"Yo‘qotish: {_toggle_icon(row.get('notify_losses'))}\n"
                f"Yaroqsiz tovar: {_toggle_icon(row.get('notify_defects'))}\n"
                f"FBO qabuli va farqlar PDF: {_toggle_icon(row.get('notify_fbo_acceptance'))}\n"
                f"Yetkazish vaqti eslatmasi: {_toggle_icon(row.get('notify_supply_reminders'))}\n"
                f"Qaytarmani olib ketish eslatmasi: {_toggle_icon(row.get('notify_return_pickup'))}"
            )
        return (
            "📦 <b>Склад и поставки</b>\n\n"
            f"Низкий остаток: {_toggle_icon(row.get('notify_low_stock'))} (≤ {int(row.get('low_stock_threshold') or 0)})\n"
            f"Товар закончился: {_toggle_icon(row.get('notify_out_of_stock'))}\n"
            f"Изменение остатка: {_toggle_icon(row.get('notify_stock_change'))}\n"
            f"Потери: {_toggle_icon(row.get('notify_losses'))}\n"
            f"Брак: {_toggle_icon(row.get('notify_defects'))}\n"
            f"Приёмка FBO и PDF с расхождениями: {_toggle_icon(row.get('notify_fbo_acceptance'))}\n"
            f"Срок поставки: {_toggle_icon(row.get('notify_supply_reminders'))}\n"
            f"Забрать возврат: {_toggle_icon(row.get('notify_return_pickup'))}"
        )
    if uz:
        return (
            "📅 <b>Avtohisobotlar</b>\n\n"
            f"Kunlik: {_toggle_icon(row.get('daily_enabled'))} {int(row.get('daily_hour') or 0):02d}:00\n"
            f"Haftalik: {_toggle_icon(row.get('weekly_enabled'))} {_weekday_name(row.get('weekly_weekday'), lang)} {int(row.get('weekly_hour') or 0):02d}:00\n"
            f"Oylik: {_toggle_icon(row.get('monthly_enabled'))} {int(row.get('monthly_day') or 1)}-kun {int(row.get('monthly_hour') or 0):02d}:00\n\n"
            "Vaqt zonasi: Asia/Tashkent."
        )
    return (
        "📅 <b>Автоматические отчёты</b>\n\n"
        f"Ежедневный: {_toggle_icon(row.get('daily_enabled'))} {int(row.get('daily_hour') or 0):02d}:00\n"
        f"Еженедельный: {_toggle_icon(row.get('weekly_enabled'))} {_weekday_name(row.get('weekly_weekday'), lang)} {int(row.get('weekly_hour') or 0):02d}:00\n"
        f"Ежемесячный: {_toggle_icon(row.get('monthly_enabled'))} {int(row.get('monthly_day') or 1)} числа в {int(row.get('monthly_hour') or 0):02d}:00\n\n"
        "Часовой пояс: Asia/Tashkent."
    )


def notification_section_markup(telegram_id: int, section: str) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    uz = lang == "uz"

    def toggle(field: str, ru: str, uz_text: str) -> InlineKeyboardButton:
        return InlineKeyboardButton(
            text=f"{_toggle_icon(row.get(field))} {uz_text if uz else ru}",
            callback_data=f"notifytoggle:{section}:{field}",
        )

    back = InlineKeyboardButton(
        text="⬅️ Xabarnomalar" if uz else "⬅️ Все уведомления",
        callback_data="notifyhub:main",
    )
    if section == "sales":
        rows = [
            [InlineKeyboardButton(
                text=f"💸 {_sales_mode_label(row, lang, compact=True)}",
                callback_data="salesmode:menu:sales",
            )],
            [
                toggle("notify_cancellations", "Отмены", "Bekor qilish"),
                toggle("notify_orders", "FBS-заказы", "FBS buyurtma"),
            ],
            [back],
        ]
    elif section == "stock":
        rows = [
            [
                toggle("notify_low_stock", "Низкий остаток", "Kam qoldiq"),
                toggle("notify_out_of_stock", "Закончился", "Tugadi"),
            ],
            [toggle("notify_stock_change", "Изменение остатка", "Qoldiq o‘zgarishi")],
            [toggle("notify_losses", "Потери", "Yo‘qotish"), toggle("notify_defects", "Брак", "Yaroqsiz")],
            [toggle("notify_fbo_acceptance", "Приёмка FBO", "FBO qabuli")],
            [
                toggle("notify_supply_reminders", "Срок поставки", "Yetkazish vaqti"),
                toggle("notify_return_pickup", "Забрать возврат", "Qaytarma"),
            ],
            [InlineKeyboardButton(
                text=("📉 Qoldiq chegarasi" if uz else "📉 Порог низкого остатка"),
                callback_data="notifyedit:stock:low_stock_threshold",
            )],
            [back],
        ]
    else:
        rows = [
            [toggle("daily_enabled", "Ежедневный", "Kunlik")],
            [toggle("weekly_enabled", "Еженедельный", "Haftalik")],
            [toggle("monthly_enabled", "Ежемесячный", "Oylik")],
            [InlineKeyboardButton(text=("🕘 Kunlik vaqt" if uz else "🕘 Время ежедневного"), callback_data="notifyedit:reports:daily_hour")],
            [
                InlineKeyboardButton(text=("📅 Hafta kuni" if uz else "📅 День недели"), callback_data="notifyedit:reports:weekly_weekday"),
                InlineKeyboardButton(text=("🕘 Hafta vaqti" if uz else "🕘 Время недельного"), callback_data="notifyedit:reports:weekly_hour"),
            ],
            [
                InlineKeyboardButton(text=("🗓 Oy kuni" if uz else "🗓 День месяца"), callback_data="notifyedit:reports:monthly_day"),
                InlineKeyboardButton(text=("🕘 Oy vaqti" if uz else "🕘 Время месячного"), callback_data="notifyedit:reports:monthly_hour"),
            ],
            [back],
        ]
    return InlineKeyboardMarkup(inline_keyboard=rows)


def automation_settings_text(telegram_id: int) -> str:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    if lang == "uz":
        return (
            "⚙️ <b>Shaxsiy avtomatlashtirish</b>\n\n"
            "Har bir tugma faqat sizning Telegram hisobingiz uchun ishlaydi.\n\n"
            f"💸 Savdo xabarlari: <b>{_sales_mode_label(row, lang)}</b>\n"
            f"🚫 Bekor qilish: {_toggle_icon(row.get('notify_cancellations'))}\n"
            f"🧭 Yangi yo‘qotish: {_toggle_icon(row.get('notify_losses'))}\n"
            f"🧪 Yangi yaroqsiz: {_toggle_icon(row.get('notify_defects'))}\n"
            f"🚚 FBO qabuli: {_toggle_icon(row.get('notify_fbo_acceptance'))}\n"
            f"⏰ Yetkazish vaqti: {_toggle_icon(row.get('notify_supply_reminders'))}\n"
            f"↩️ Qaytarmani olish: {_toggle_icon(row.get('notify_return_pickup'))}\n"
            f"📉 Kam qoldiq: {_toggle_icon(row.get('notify_low_stock'))} (≤ {int(row.get('low_stock_threshold') or 0)})\n"
            f"❌ Qoldiq tugashi: {_toggle_icon(row.get('notify_out_of_stock'))}\n"
            f"⭐ Sharhlar: {_toggle_icon(row.get('notify_reviews'))}\n"
            f"🔔 Yangi FBS buyurtma: {_toggle_icon(row.get('notify_orders'))}\n"
            f"📦 Qoldiq o‘zgarishi: {_toggle_icon(row.get('notify_stock_change'))}\n\n"
            f"🌅 Kunlik: {_toggle_icon(row.get('daily_enabled'))} {int(row.get('daily_hour') or 0):02d}:00\n"
            f"📅 Haftalik: {_toggle_icon(row.get('weekly_enabled'))} {_weekday_name(row.get('weekly_weekday'), lang)} {int(row.get('weekly_hour') or 0):02d}:00\n"
            f"🗓 Oylik: {_toggle_icon(row.get('monthly_enabled'))} {int(row.get('monthly_day') or 1)}-kun {int(row.get('monthly_hour') or 0):02d}:00\n\n"
            "Vaqt zonasi: <b>Asia/Tashkent</b>."
        )
    return (
        "⚙️ <b>Персональная автоматизация</b>\n\n"
        "Каждая настройка действует только для вашего Telegram-аккаунта.\n\n"
        f"💸 Уведомления о продажах: <b>{_sales_mode_label(row, lang)}</b>\n"
        f"🚫 Отмены: {_toggle_icon(row.get('notify_cancellations'))}\n"
        f"🧭 Новые потери: {_toggle_icon(row.get('notify_losses'))}\n"
        f"🧪 Новый брак: {_toggle_icon(row.get('notify_defects'))}\n"
        f"🚚 Приёмка FBO: {_toggle_icon(row.get('notify_fbo_acceptance'))}\n"
        f"⏰ Срок поставки: {_toggle_icon(row.get('notify_supply_reminders'))}\n"
        f"↩️ Забрать возврат: {_toggle_icon(row.get('notify_return_pickup'))}\n"
        f"📉 Низкие остатки: {_toggle_icon(row.get('notify_low_stock'))} (≤ {int(row.get('low_stock_threshold') or 0)})\n"
        f"❌ Товар закончился: {_toggle_icon(row.get('notify_out_of_stock'))}\n"
        f"⭐ Отзывы: {_toggle_icon(row.get('notify_reviews'))}\n"
        f"🔔 Новые FBS-заказы: {_toggle_icon(row.get('notify_orders'))}\n"
        f"📦 Изменения остатков: {_toggle_icon(row.get('notify_stock_change'))}\n\n"
        f"🌅 Ежедневный отчёт: {_toggle_icon(row.get('daily_enabled'))} {int(row.get('daily_hour') or 0):02d}:00\n"
        f"📅 Еженедельный: {_toggle_icon(row.get('weekly_enabled'))} {_weekday_name(row.get('weekly_weekday'), lang)} {int(row.get('weekly_hour') or 0):02d}:00\n"
        f"🗓 Ежемесячный: {_toggle_icon(row.get('monthly_enabled'))} {int(row.get('monthly_day') or 1)} числа в {int(row.get('monthly_hour') or 0):02d}:00\n\n"
        "Часовой пояс: <b>Asia/Tashkent</b>."
    )


def automation_settings_markup(telegram_id: int) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    uz = lang == "uz"

    def toggle(field: str, ru: str, uz_text: str) -> InlineKeyboardButton:
        return InlineKeyboardButton(
            text=f"{_toggle_icon(row.get(field))} {uz_text if uz else ru}",
            callback_data=f"autotoggle:{field}",
        )

    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text=f"💸 {_sales_mode_label(row, lang, compact=True)}",
            callback_data="salesmode:menu",
        ), toggle("notify_cancellations", "Отмены", "Bekor")],
        [toggle("notify_losses", "Потери", "Yo‘qotish"), toggle("notify_defects", "Брак", "Yaroqsiz")],
        [toggle("notify_fbo_acceptance", "Приёмка FBO", "FBO qabuli")],
        [toggle("notify_supply_reminders", "Срок поставки", "Yetkazish vaqti"),
         toggle("notify_return_pickup", "Забрать возврат", "Qaytarma")],
        [toggle("notify_low_stock", "Низкий остаток", "Kam qoldiq"), toggle("notify_out_of_stock", "Закончился", "Tugadi")],
        [toggle("notify_reviews", "Отзывы", "Sharh"), toggle("notify_orders", "FBS-заказы", "FBS buyurtma")],
        [toggle("notify_stock_change", "Движение склада", "Ombor harakati")],
        [toggle("daily_enabled", "Ежедневный", "Kunlik"), toggle("weekly_enabled", "Еженедельный", "Haftalik")],
        [toggle("monthly_enabled", "Ежемесячный", "Oylik")],
        [InlineKeyboardButton(text=("🕘 Kunlik vaqt" if uz else "🕘 Время ежедневного"), callback_data="autoedit:daily_hour"),
         InlineKeyboardButton(text=("📅 Hafta kuni" if uz else "📅 День недели"), callback_data="autoedit:weekly_weekday")],
        [InlineKeyboardButton(text=("🕘 Hafta vaqti" if uz else "🕘 Время недельного"), callback_data="autoedit:weekly_hour"),
         InlineKeyboardButton(text=("🗓 Oy kuni" if uz else "🗓 День месяца"), callback_data="autoedit:monthly_day")],
        [InlineKeyboardButton(text=("🕘 Oy vaqti" if uz else "🕘 Время месячного"), callback_data="autoedit:monthly_hour"),
         InlineKeyboardButton(text=("📉 Qoldiq chegarasi" if uz else "📉 Порог остатка"), callback_data="autoedit:low_stock_threshold")],
    ])


def sales_mode_selection_text(telegram_id: int) -> str:
    lang = get_user_language(telegram_id)
    settings = ensure_product_settings(telegram_id)
    shop_count = len(connected_shop_ids_for_user(telegram_id))
    trial = subscription_access_level(telegram_id) == "trial"
    if normalize_lang(lang) == "uz":
        return (
            "💸 <b>Savdo xabarlari rejimi</b>\n\n"
            f"🏪 Kuzatuvda: <b>barcha ulangan do‘konlar ({shop_count})</b>\n"
            f"Hozir: <b>{_sales_mode_label(settings, lang)}</b>\n\n"
            "⚡ <b>Darhol</b> — har bir yangi savdo alohida xabar bo‘lib keladi. "
            "Savdosi kam do‘konlar uchun qulay.\n\n"
            "🕐 <b>Har soatda hisobot</b> — bot barcha do‘konlardagi savdolarni yig‘adi va "
            "soatiga bitta umumiy xabar yuboradi: buyurtmalar, dona, tushum, komissiya, "
            "logistika, to‘lov va do‘konlar kesimi."
            + (
                "\n\n🚫 Bekor qilingan buyurtmalar tanlangan rejimdan qat’i nazar alohida tezkor xabar bo‘lib keladi."
                if not trial
                else ""
            )
        )
    return (
        "💸 <b>Режим уведомлений о продажах</b>\n\n"
        f"🏪 Под наблюдением: <b>все подключённые магазины ({shop_count})</b>\n"
        f"Сейчас: <b>{_sales_mode_label(settings, lang)}</b>\n\n"
        "⚡ <b>Сразу</b> — каждая новая продажа приходит отдельным сообщением. "
        "Удобно для небольших магазинов.\n\n"
        "🕐 <b>Сводка раз в час</b> — бот объединяет продажи всех магазинов в одно сообщение: "
        "заказы, количество товаров, выручка, комиссия, логистика, выплата и разбивка по магазинам."
        + (
            "\n\n🚫 Отмены остаются отдельными срочными уведомлениями независимо от выбранного режима."
            if not trial
            else ""
        )
    )


def sales_mode_selection_markup(telegram_id: int, *, back_to: str = "automation") -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    uz = normalize_lang(lang) == "uz"
    mode = get_sales_notification_mode(telegram_id)

    def option(value: str, ru: str, uz_text: str) -> InlineKeyboardButton:
        marker = "✅" if mode == value else "▫️"
        return InlineKeyboardButton(
            text=f"{marker} {uz_text if uz else ru}",
            callback_data=f"salesmode:{value}:{back_to}",
        )

    return InlineKeyboardMarkup(inline_keyboard=[
        [option("instant", "⚡ Сразу", "⚡ Darhol"), option("hourly", "🕐 За час", "🕐 Har soat")],
        [option("off", "🔕 Выключить", "🔕 O‘chirish")],
        [InlineKeyboardButton(text="⬅️ Ortga" if uz else "⬅️ Назад", callback_data=f"salesmode:back:{back_to}")],
    ])


def supply_settings_text(telegram_id: int) -> str:
    lang = get_user_language(telegram_id)
    row = ensure_product_settings(telegram_id)
    if lang == "uz":
        return (
            "🚚 <b>Yetkazib berish hisob-kitobi</b>\n\n"
            f"Yetkazish muddati: <b>{int(row.get('lead_time_days') or 0)} kun</b>\n"
            f"Xavfsizlik zaxirasi: <b>{int(row.get('safety_days') or 0)} kun</b>\n"
            f"Maqsadli qamrov: <b>{int(row.get('target_cover_days') or 30)} kun</b>\n"
            f"Kam qoldiq chegarasi: <b>{int(row.get('low_stock_threshold') or 0)} dona</b>\n\n"
            "Bot 7/14/30 kunlik savdo tezligini hisobga oladi."
        )
    return (
        "🚚 <b>Параметры планирования поставки</b>\n\n"
        f"Срок поставки: <b>{int(row.get('lead_time_days') or 0)} дн.</b>\n"
        f"Страховой запас: <b>{int(row.get('safety_days') or 0)} дн.</b>\n"
        f"Целевой запас: <b>{int(row.get('target_cover_days') or 30)} дн.</b>\n"
        f"Порог низкого остатка: <b>{int(row.get('low_stock_threshold') or 0)} шт.</b>\n\n"
        "Прогноз учитывает скорость продаж за 7, 14 и 30 дней."
    )


def supply_settings_markup(telegram_id: int) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    uz = lang == "uz"
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=("🗓 Taymslot bron qilish" if uz else "🗓 Бронь таймслота"), callback_data="fboslot:menu")],
        [InlineKeyboardButton(text=("🚚 Yetkazish kuni" if uz else "🚚 Срок поставки"), callback_data="autoedit:lead_time_days")],
        [InlineKeyboardButton(text=("🛡 Xavfsizlik zaxirasi" if uz else "🛡 Страховой запас"), callback_data="autoedit:safety_days")],
        [InlineKeyboardButton(text=("📦 Maqsadli zaxira" if uz else "📦 Целевой запас"), callback_data="autoedit:target_cover_days")],
        [InlineKeyboardButton(text=("📉 Kam qoldiq" if uz else "📉 Порог остатка"), callback_data="autoedit:low_stock_threshold")],
    ])


async def load_finance_settings_uzum_expenses(
    telegram_id: int,
    shop_id: int,
    *,
    force: bool = False,
) -> dict[str, Any] | None:
    client = get_uzum_for_user(telegram_id)
    if client is None:
        return None
    date_from, date_to = _days_range_ms(30)
    # Align the end timestamp with the five-minute cache window.  Opening the
    # tax menu and returning to settings must not trigger nearly identical
    # Uzum requests with different millisecond cache keys.
    date_to = (date_to // 300_000) * 300_000
    try:
        return await load_uzum_expense_summary(
            client,
            shop_id,
            date_from,
            date_to,
            force=force,
        )
    except Exception:
        logging.exception(
            "Finance settings: Uzum expense summary unavailable user=%s shop=%s",
            telegram_id,
            shop_id,
        )
        return {"available": False}


def finance_settings_text(
    telegram_id: int,
    shop_id: int,
    *,
    uzum_expenses: dict[str, Any] | None = None,
) -> str:
    lang = get_user_language(telegram_id)
    row = ensure_finance_settings(telegram_id, shop_id)
    tax_percent = float(row.get("tax_percent") or 0)
    tax_name = _tax_setting_label(tax_percent, lang=lang)
    legacy_storage = float(row.get("storage_monthly") or 0)
    if uzum_expenses is None:
        storage_ru = "автоматически из Uzum"
        storage_uz = "Uzum'dan avtomatik"
    elif not bool(uzum_expenses.get("available")):
        storage_ru = "временно недоступно"
        storage_uz = "vaqtincha mavjud emas"
    else:
        storage_value = _format_money(float(uzum_expenses.get("storage") or 0))
        storage_ru = storage_value
        storage_uz = storage_value
    legacy_note_ru = (
        f"\n⚠️ Ранее введённое ручное хранение {_format_money(legacy_storage)} больше не вычитается."
        if legacy_storage > 0
        else ""
    )
    legacy_note_uz = (
        f"\n⚠️ Oldin qo‘lda kiritilgan saqlash {_format_money(legacy_storage)} endi ayrilmaydi."
        if legacy_storage > 0
        else ""
    )
    if lang == "uz":
        return (
            "🧮 <b>Sof foyda sozlamalari</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"🏛 Soliq: <b>{escape(tax_name)}</b>\n"
            f"🏬 Uzum saqlash — oxirgi 30 kun: <b>{storage_uz}</b>\n"
            f"📣 Tashqi reklama / oy: <b>{_format_money(float(row.get('advertising_monthly') or 0))}</b>\n"
            f"🧾 Boshqa tashqi / oy: <b>{_format_money(float(row.get('other_monthly') or 0))}</b>\n\n"
            "Saqlash va Uzum ichidagi boshqa xarajatlar API orqali avtomatik olinadi. "
            "Bu yerga faqat Uzumdan tashqaridagi xarajatlarni kiriting."
            f"{legacy_note_uz}"
        )
    return (
        "🧮 <b>Настройки чистой прибыли</b>\n\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"🏛 Налог: <b>{escape(tax_name)}</b>\n"
        f"🏬 Хранение Uzum за последние 30 дней: <b>{storage_ru}</b>\n"
        f"📣 Внешняя реклама в месяц: <b>{_format_money(float(row.get('advertising_monthly') or 0))}</b>\n"
        f"🧾 Другие расходы вне Uzum: <b>{_format_money(float(row.get('other_monthly') or 0))}</b>\n\n"
        "Хранение и остальные расходы внутри Uzum загружаются автоматически. "
        "Здесь указывайте только расходы вне Uzum."
        f"{legacy_note_ru}"
    )


def finance_settings_markup(telegram_id: int) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    uz = lang == "uz"
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=("🏛 Soliq turini tanlash" if uz else "🏛 Выбрать налог"), callback_data="taxmenu:open")],
        [InlineKeyboardButton(text=("📣 Tashqi reklama" if uz else "📣 Внешняя реклама"), callback_data="autoedit:advertising_monthly")],
        [InlineKeyboardButton(text=("🧾 Boshqa tashqi" if uz else "🧾 Другие внешние"), callback_data="autoedit:other_monthly")],
        [InlineKeyboardButton(text=("🔄 Uzum xarajatlarini yangilash" if uz else "🔄 Обновить расходы Uzum"), callback_data="finance_refresh:expenses")],
    ])


def _tax_setting_label(percent: float, *, lang: str) -> str:
    value = round(max(0.0, min(100.0, float(percent or 0))), 4)
    uz = normalize_lang(lang) == "uz"
    if value == 0:
        return "Soliqsiz — 0%" if uz else "Без налога — 0%"
    if value == 1:
        return "Aylanmadan olinadigan soliq — 1%" if uz else "Налог с оборота — 1%"
    if value == 6:
        return "Qo‘shilgan qiymat solig‘i — 6%" if uz else "НДС — 6%"
    if value == 12:
        return "Qo‘shilgan qiymat solig‘i — 12%" if uz else "НДС — 12%"
    return f"Soliq — {value:g}%" if uz else f"Налог — {value:g}%"


def tax_selection_text(telegram_id: int, shop_id: int) -> str:
    lang = get_user_language(telegram_id)
    current = float(ensure_finance_settings(telegram_id, shop_id).get("tax_percent") or 0)
    current_label = _tax_setting_label(current, lang=lang)
    if lang == "uz":
        return (
            "🏛 <b>Soliq stavkasi</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"Hozir tanlangan: <b>{escape(current_label)}</b>\n\n"
            "Stavkani quyidagi tugmalardan tanlang. Soliq har bir tovar tushumidan hisoblanadi."
        )
    return (
        "🏛 <b>Налоговая ставка</b>\n\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"Сейчас выбрано: <b>{escape(current_label)}</b>\n\n"
        "Выберите ставку кнопкой ниже. Налог рассчитывается с выручки каждого товара."
    )


def tax_selection_markup(telegram_id: int, current: float) -> InlineKeyboardMarkup:
    uz = get_user_language(telegram_id) == "uz"

    def choice(value: float, ru: str, uz_text: str) -> InlineKeyboardButton:
        marker = "✅" if abs(float(current or 0) - value) < 0.0001 else "▫️"
        return InlineKeyboardButton(
            text=f"{marker} {uz_text if uz else ru}",
            callback_data=f"taxset:{value:g}",
        )

    return InlineKeyboardMarkup(inline_keyboard=[
        [choice(0, "Без налога · 0%", "Soliqsiz · 0%")],
        [choice(1, "С оборота · 1%", "Aylanmadan · 1%")],
        [choice(6, "НДС · 6%", "QQS · 6%"), choice(12, "НДС · 12%", "QQS · 12%")],
        [InlineKeyboardButton(text="✍️ Boshqa foiz" if uz else "✍️ Другой процент", callback_data="taxset:custom")],
        [InlineKeyboardButton(text="⬅️ Ortga" if uz else "⬅️ Назад", callback_data="taxset:back")],
    ])


@dp.message(Command("tax", "tax_rate"))
@dp.message(F.text.in_({"🏛 Налоговая ставка", "🏛 Soliq stavkasi"}))
async def tax_selection_screen(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, _, shop_id = req
    current = float(ensure_finance_settings(telegram_id, shop_id).get("tax_percent") or 0)
    await answer_message(message, 
        tax_selection_text(telegram_id, shop_id),
        reply_markup=tax_selection_markup(telegram_id, current),
    )


@dp.callback_query(F.data == "taxmenu:open")
async def tax_selection_open(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    shop_id = db.get_default_shop_id(telegram_id)
    if shop_id is None:
        await callback.answer("Avval do‘konni ulang" if get_user_language(telegram_id) == "uz" else "Сначала подключите магазин", show_alert=True)
        return
    current = float(ensure_finance_settings(telegram_id, int(shop_id)).get("tax_percent") or 0)
    if callback.message:
        await callback.message.edit_text(
            tax_selection_text(telegram_id, int(shop_id)),
            reply_markup=tax_selection_markup(telegram_id, current),
        )
    await callback.answer()


@dp.callback_query(F.data.startswith("taxset:"))
async def tax_selection_set(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    lang = get_user_language(telegram_id)
    action = str(callback.data or "").split(":", 1)[-1]
    shop_id = db.get_default_shop_id(telegram_id)
    if shop_id is None:
        await callback.answer("Avval do‘konni ulang" if lang == "uz" else "Сначала подключите магазин", show_alert=True)
        return
    if action == "back":
        if callback.message:
            expense_summary = await load_finance_settings_uzum_expenses(
                telegram_id,
                int(shop_id),
            )
            await callback.message.edit_text(
                finance_settings_text(
                    telegram_id,
                    int(shop_id),
                    uzum_expenses=expense_summary,
                ),
                reply_markup=finance_settings_markup(telegram_id),
            )
        await callback.answer()
        return
    if action == "custom":
        await state.set_state(ProductSettingsStates.waiting_for_value)
        await state.update_data(product_setting_field="tax_percent", product_setting_return_section="finance")
        if callback.message:
            await answer_message(callback.message, 
                "Soliq foizini kiriting: 0 dan 100 gacha." if lang == "uz" else "Введите налог в процентах: от 0 до 100.",
                reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                    InlineKeyboardButton(text="❌ Bekor qilish" if lang == "uz" else "❌ Отмена", callback_data="settingeditcancel")
                ]]),
            )
        await callback.answer()
        return
    try:
        value = float(action)
    except ValueError:
        await callback.answer("Неизвестный налог", show_alert=True)
        return
    if value not in {0.0, 1.0, 6.0, 12.0}:
        await callback.answer("Неизвестный налог", show_alert=True)
        return
    update_finance_setting(telegram_id, int(shop_id), "tax_percent", value)
    if callback.message:
        expense_summary = await load_finance_settings_uzum_expenses(
            telegram_id,
            int(shop_id),
        )
        await callback.message.edit_text(
            finance_settings_text(
                telegram_id,
                int(shop_id),
                uzum_expenses=expense_summary,
            ),
            reply_markup=finance_settings_markup(telegram_id),
        )
    await callback.answer("Saqlandi" if lang == "uz" else "Сохранено")


@dp.message(Command("automation", "notification_settings", "auto_reports"))
@dp.message(F.text.in_({"⚙️ Настроить уведомления", "⚙️ Xabarnomalarni sozlash", "📅 Автоотчёты", "📅 Avtohisobotlar"}))
async def automation_settings_screen(message: Message) -> None:
    section = "reports" if str(message.text or "") in {"📅 Автоотчёты", "📅 Avtohisobotlar"} else "main"
    await notification_hub_screen(message, section=section)


async def notification_hub_screen(message: Message, *, section: str = "main") -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    if section in NOTIFICATION_SECTION_FIELDS:
        text = notification_section_text(telegram_id, section)
        markup = notification_section_markup(telegram_id, section)
    else:
        text = notification_hub_text(telegram_id)
        markup = notification_hub_markup(telegram_id)
    await answer_message(message, text, reply_markup=markup)


@dp.callback_query(F.data.startswith("notifyhub:"))
async def notification_hub_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    section = str(callback.data or "").split(":", 1)[-1]
    if section != "main" and section not in NOTIFICATION_SECTION_FIELDS:
        await callback.answer("Неизвестный раздел", show_alert=True)
        return
    if callback.message:
        if section == "main":
            await callback.message.edit_text(
                notification_hub_text(telegram_id),
                reply_markup=notification_hub_markup(telegram_id),
            )
        else:
            await callback.message.edit_text(
                notification_section_text(telegram_id, section),
                reply_markup=notification_section_markup(telegram_id, section),
            )
    await callback.answer()


@dp.callback_query(F.data.startswith("notifytoggle:"))
async def notification_hub_toggle_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    parts = str(callback.data or "").split(":")
    if len(parts) != 3:
        await callback.answer("Неизвестная настройка", show_alert=True)
        return
    section, field = parts[1], parts[2]
    allowed = field == "notify_reviews" and section == "main"
    if section in NOTIFICATION_SECTION_FIELDS and field in NOTIFICATION_SECTION_FIELDS[section]:
        allowed = True
    if not allowed or field not in AUTOMATION_BOOL_FIELDS:
        await callback.answer("Неизвестная настройка", show_alert=True)
        return
    row = ensure_product_settings(telegram_id)
    update_product_setting(telegram_id, field, 0 if int(row.get(field) or 0) else 1)
    if callback.message:
        if section == "main":
            await callback.message.edit_text(
                notification_hub_text(telegram_id),
                reply_markup=notification_hub_markup(telegram_id),
            )
        else:
            await callback.message.edit_text(
                notification_section_text(telegram_id, section),
                reply_markup=notification_section_markup(telegram_id, section),
            )
    await callback.answer("Saqlandi" if get_user_language(telegram_id) == "uz" else "Сохранено")


@dp.message(Command("sales_notify_mode", "sales_notifications"))
async def sales_mode_screen(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    back_to = "trial" if subscription_access_level(telegram_id) == "trial" else "automation"
    await answer_message(message, 
        sales_mode_selection_text(telegram_id),
        reply_markup=sales_mode_selection_markup(telegram_id, back_to=back_to),
    )


@dp.callback_query(F.data.startswith("salesmode:"))
async def sales_mode_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    parts = str(callback.data or "").split(":")
    action = parts[1] if len(parts) > 1 else ""
    back_to = parts[2] if len(parts) > 2 else "automation"
    lang = get_user_language(telegram_id)
    if subscription_access_level(telegram_id) == "trial":
        back_to = "trial"

    if action == "menu":
        if callback.message:
            await callback.message.edit_text(
                sales_mode_selection_text(telegram_id),
                reply_markup=sales_mode_selection_markup(telegram_id, back_to=back_to),
            )
        await callback.answer()
        return

    if action == "back":
        if callback.message:
            if back_to == "trial":
                await callback.message.edit_text(
                    "💸 Savdo xabarlari sozlamalari saqlandi."
                    if normalize_lang(lang) == "uz"
                    else "💸 Настройки уведомлений о продажах сохранены."
                )
                await answer_message(callback.message, 
                    "Demo uchun ochiq funksiyani tanlang 👇"
                    if normalize_lang(lang) == "uz"
                    else "Выберите доступную функцию демо 👇",
                    reply_markup=sales_menu_for_user(telegram_id),
                )
            elif back_to == "sales":
                await callback.message.edit_text(
                    notification_section_text(telegram_id, "sales"),
                    reply_markup=notification_section_markup(telegram_id, "sales"),
                )
            else:
                await callback.message.edit_text(
                    automation_settings_text(telegram_id),
                    reply_markup=automation_settings_markup(telegram_id),
                )
        await callback.answer()
        return

    if action not in SALES_NOTIFICATION_MODES:
        await callback.answer(
            "Noma’lum rejim" if normalize_lang(lang) == "uz" else "Неизвестный режим",
            show_alert=True,
        )
        return

    set_sales_notification_mode(telegram_id, action)
    reset_user_sales_digest_schedule(
        telegram_id,
        now=_utc_now(),
        clear_queue=True,
    )
    if callback.message:
        if back_to == "trial":
            await callback.message.edit_text(
                sales_mode_selection_text(telegram_id),
                reply_markup=sales_mode_selection_markup(telegram_id, back_to="trial"),
            )
        elif back_to == "sales":
            await callback.message.edit_text(
                notification_section_text(telegram_id, "sales"),
                reply_markup=notification_section_markup(telegram_id, "sales"),
            )
        else:
            await callback.message.edit_text(
                automation_settings_text(telegram_id),
                reply_markup=automation_settings_markup(telegram_id),
            )
    labels = {
        "instant": ("Режим: продажи сразу", "Rejim: savdolar darhol"),
        "hourly": ("Режим: сводка раз в час", "Rejim: har soatda hisobot"),
        "off": ("Уведомления о продажах выключены", "Savdo xabarlari o‘chirildi"),
    }
    ru_text, uz_text = labels[action]
    await callback.answer(uz_text if normalize_lang(lang) == "uz" else ru_text)


@dp.message(Command("loss_defect_notify_status", "warehouse_loss_notifications"))
@dp.message(F.text == "🧭 Yo‘qotish va yaroqsiz")
async def loss_defect_notification_status(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, _, shop_id = req
    settings = ensure_product_settings(telegram_id)
    lang = get_user_language(telegram_id)
    loss_initialized = operational_watcher_initialized(
        telegram_id, shop_id, "loss_quantity_v2"
    )
    defect_initialized = operational_watcher_initialized(
        telegram_id, shop_id, "defect_quantity_v2"
    )
    initialized = (
        (not int(settings.get("notify_losses") or 0) or loss_initialized)
        and (not int(settings.get("notify_defects") or 0) or defect_initialized)
    )
    if lang == "uz":
        text = (
            "🧭 <b>Yo‘qotish va yaroqsiz tovar xabarnomalari</b>\n\n"
            f"Do‘kon: <code>{shop_id}</code>\n"
            f"Yo‘qotish: {_toggle_icon(settings.get('notify_losses'))}\n"
            f"Yaroqsiz: {_toggle_icon(settings.get('notify_defects'))}\n"
            f"Tekshiruv: har <b>{max(300, LOSS_DEFECT_CHECK_INTERVAL_SECONDS)}</b> soniyada\n"
            f"Holat: {'boshlang‘ich ma’lumot saqlangan' if initialized else 'keyingi tekshiruvda boshlanadi'}\n\n"
            "Birinchi tekshiruv xabarsiz saqlanadi. Keyin Uzum API hisoblagichlarni "
            "berganda bot faqat yangi o‘sish haqida xabar beradi."
        )
    else:
        text = (
            "🧭 <b>Уведомления о потерях и браке</b>\n\n"
            f"Магазин: <code>{shop_id}</code>\n"
            f"Потери: {_toggle_icon(settings.get('notify_losses'))}\n"
            f"Брак: {_toggle_icon(settings.get('notify_defects'))}\n"
            f"Проверка каждые: <b>{max(300, LOSS_DEFECT_CHECK_INTERVAL_SECONDS)}</b> сек.\n"
            f"Состояние: {'исходные значения сохранены' if initialized else 'инициализация при следующей проверке'}\n\n"
            "Первая проверка сохраняется без сообщения. Затем бот уведомляет только "
            "о новых увеличениях, если Uzum API передаёт счётчики."
        )
    await answer_message(message, text, reply_markup=notify_menu_for_message(message))


@dp.message(Command("fbo_acceptance_notify_status", "fbo_acceptance_notifications"))
@dp.message(F.text.in_({"🚚 Приёмка FBO", "🚚 FBO qabuli"}))
async def fbo_acceptance_notification_status(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, _, shop_id = req
    settings = ensure_product_settings(telegram_id)
    lang = get_user_language(telegram_id)
    initialized = operational_watcher_initialized(telegram_id, shop_id, "fbo_acceptance")
    if lang == "uz":
        text = (
            "🚚 <b>FBO qabul xabarnomalari</b>\n\n"
            f"Do‘kon: <code>{shop_id}</code>\n"
            f"Holat: {_toggle_icon(settings.get('notify_fbo_acceptance'))}\n"
            f"Tekshiruv: har <b>{max(300, FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS)}</b> soniyada\n"
            f"Nazorat: {'faol' if initialized else 'keyingi tekshiruvda boshlanadi'}\n\n"
            "To‘liq qabul qilinsa qisqa xabar, farq bo‘lsa muammoli tovarlar PDF fayli keladi."
        )
    else:
        text = (
            "🚚 <b>Уведомления о приёмке FBO</b>\n\n"
            f"Магазин: <code>{shop_id}</code>\n"
            f"Статус: {_toggle_icon(settings.get('notify_fbo_acceptance'))}\n"
            f"Проверка каждые: <b>{max(300, FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS)}</b> сек.\n"
            f"Контроль: {'активен' if initialized else 'инициализация при следующей проверке'}\n\n"
            "При полной приёмке придёт краткое уведомление, при расхождении — PDF со списком товаров."
        )
    await answer_message(message, text, reply_markup=notify_menu_for_message(message))


@dp.message(Command("supply_settings", "replenishment_settings"))
@dp.message(F.text.in_({
    "⚙️ Срок поставки",
    "⚙️ Yetkazish muddati",
    "⚙️ Параметры поставки",
    "⚙️ Yetkazish sozlamasi",
    "🚚 Настройки поставки",
    "🚚 Yetkazish sozlamalari",
}))
async def supply_settings_screen(message: Message) -> None:
    telegram_id = upsert_from_message(message)
    if not await require_active_subscription(message, telegram_id):
        return
    await answer_message(message, supply_settings_text(telegram_id), reply_markup=supply_settings_markup(telegram_id))


@dp.message(Command("finance_settings", "expenses_settings"))
@dp.message(F.text.in_({
    "🧮 Расходы и налоги",
    "🧮 Xarajat va soliq",
    "📣 Внешние расходы",
    "📣 Tashqi xarajatlar",
}))
async def finance_settings_screen(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, _, shop_id = req
    expense_summary = await load_finance_settings_uzum_expenses(telegram_id, shop_id)
    await answer_message(message, 
        finance_settings_text(
            telegram_id,
            shop_id,
            uzum_expenses=expense_summary,
        ),
        reply_markup=finance_settings_markup(telegram_id),
    )


@dp.callback_query(F.data == "finance_refresh:expenses")
async def finance_expenses_refresh_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    shop_id = db.get_default_shop_id(telegram_id)
    if shop_id is None:
        await callback.answer(
            "Avval do‘konni ulang" if get_user_language(telegram_id) == "uz" else "Сначала подключите магазин",
            show_alert=True,
        )
        return
    summary = await load_finance_settings_uzum_expenses(
        telegram_id,
        int(shop_id),
        force=True,
    )
    if callback.message:
        await callback.message.edit_text(
            finance_settings_text(
                telegram_id,
                int(shop_id),
                uzum_expenses=summary,
            ),
            reply_markup=finance_settings_markup(telegram_id),
        )
    await callback.answer("Yangilandi" if get_user_language(telegram_id) == "uz" else "Обновлено")


@dp.message(Command("uzum_expenses", "expenses_uzum"))
@dp.message(F.text.in_({"🧾 Расходы Uzum", "🧾 Uzum xarajatlari"}))
async def uzum_expenses_report(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    if not await require_premium_subscription(message, telegram_id):
        return
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        "⌛ Uzum xarajatlarini 30 kun uchun yuklayapman..."
        if lang == "uz"
        else "⌛ Загружаю расходы Uzum за 30 дней...",
        reply_markup=finance_menu_for_message(message),
    )
    date_from, date_to = _days_range_ms(30)
    summary = await load_uzum_expense_summary(
        client,
        shop_id,
        date_from,
        date_to,
        force=True,
    )
    if not summary.get("available"):
        await answer_message(message, 
            (
                "⚠️ <b>Uzum xarajatlari vaqtincha olinmadi</b>\n\n"
                "Foyda hisobida bu ma’lumot yetishmayotgani ko‘rsatiladi. Keyinroq qayta urinib ko‘ring."
                if lang == "uz"
                else "⚠️ <b>Расходы Uzum временно недоступны</b>\n\n"
                "В расчёте прибыли это будет отмечено как неполные данные. Попробуйте обновить позже."
            ),
            reply_markup=finance_menu_for_message(message),
        )
        return

    total = float(summary.get("total") or 0)
    title = "🧾 <b>Uzum xarajatlari — 30 kun</b>" if lang == "uz" else "🧾 <b>Расходы Uzum за 30 дней</b>"
    header = [
        f"🏪 Do‘kon: <code>{shop_id}</code>" if lang == "uz" else f"🏪 Магазин: <code>{shop_id}</code>",
        f"💳 Foydadan ayriladigan qo‘shimcha xarajatlar: <b>{_format_money(total)}</b>" if lang == "uz" else f"💳 Дополнительные расходы для расчёта прибыли: <b>{_format_money(total)}</b>",
        (
            f"🏬 Saqlash: <b>{_format_money(float(summary.get('storage') or 0))}</b> | "
            f"📣 Reklama: <b>{_format_money(float(summary.get('advertising') or 0))}</b>"
            if lang == "uz"
            else f"🏬 Хранение: <b>{_format_money(float(summary.get('storage') or 0))}</b> | "
            f"📣 Реклама: <b>{_format_money(float(summary.get('advertising') or 0))}</b>"
        ),
        (
            f"⚠️ Jarima: <b>{_format_money(float(summary.get('penalty') or 0))}</b> | "
            f"🧾 Boshqa: <b>{_format_money(float(summary.get('other') or 0))}</b>"
            if lang == "uz"
            else f"⚠️ Штрафы: <b>{_format_money(float(summary.get('penalty') or 0))}</b> | "
            f"🧾 Прочие: <b>{_format_money(float(summary.get('other') or 0))}</b>"
        ),
    ]
    if int(summary.get("pending_count") or 0):
        header.append(
            f"⏳ Hali tasdiqlanmagan: <b>{int(summary['pending_count'])}</b>"
            if lang == "uz"
            else f"⏳ Ещё не подтверждено: <b>{int(summary['pending_count'])}</b>"
        )
    if abs(float(summary.get("order_charge") or 0)) > 0.001:
        header.append(
            f"ℹ️ Komissiya/logistika: <b>{_format_money(float(summary['order_charge']))}</b> — to‘lovda hisobga olingan"
            if lang == "uz"
            else f"ℹ️ Комиссия/логистика: <b>{_format_money(float(summary['order_charge']))}</b> — уже учтены в выплате"
        )
    pdf_rows: list[dict[str, Any]] = []
    for row in list(summary.get("rows") or []):
        display_name = expense_display_name(row, lang)
        display_source = expense_display_source(row, lang)
        pdf_rows.append(
            {
                **row,
                "display_name": display_name,
                "display_source": display_source,
            }
        )
    if not pdf_rows:
        empty_text = (
            "Tanlangan davrda tasdiqlangan Uzum xarajatlari topilmadi."
            if lang == "uz"
            else "За выбранный период подтверждённых расходов Uzum не найдено."
        )
        await answer_message(message, 
            title + "\n\n" + "\n".join(header) + "\n\n" + empty_text,
            reply_markup=finance_menu_for_message(message),
        )
        return
    caption = (
        f"{title}\n"
        f"🏪 Do‘kon: <code>{shop_id}</code>\n"
        f"💳 Qo‘shimcha xarajatlar: <b>{_format_money(total)}</b>\n"
        f"🏬 Saqlash: <b>{_format_money(float(summary.get('storage') or 0))}</b> | "
        f"📣 Reklama: <b>{_format_money(float(summary.get('advertising') or 0))}</b>\n"
        f"📎 {len(pdf_rows)} ta operatsiya tafsiloti PDF faylda."
        if lang == "uz"
        else f"{title}\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"💳 Дополнительные расходы: <b>{_format_money(total)}</b>\n"
        f"🏬 Хранение: <b>{_format_money(float(summary.get('storage') or 0))}</b> | "
        f"📣 Продвижение: <b>{_format_money(float(summary.get('advertising') or 0))}</b>\n"
        f"📎 Расшифровка {len(pdf_rows)} операций находится в PDF."
    )
    sent = await _send_detail_pdf_document(
        message,
        kind="expenses",
        payload={
            "shop_id": shop_id,
            "generated_at": datetime.now(UZT).replace(tzinfo=None),
            "period_label": _pdf_report_period_label(date_from, date_to),
            "summary": summary,
            "rows": pdf_rows,
        },
        lang=lang,
        caption=caption,
        reply_markup=finance_menu_for_message(message),
    )
    if sent:
        return
    await answer_message(message, 
        (
            "⚠️ PDF faylini yaratib bo‘lmadi. Ma’lumotlarni chatda ko‘rsataman."
            if lang == "uz"
            else "⚠️ Не удалось сформировать PDF. Показываю данные в чате."
        ),
        reply_markup=finance_menu_for_message(message),
    )
    items: list[str] = []
    for index, row in enumerate(pdf_rows, start=1):
        date_text = _fmt_dt(row.get("date"))
        name = escape(_short_text(str(row.get("display_name") or ""), 85))
        source = escape(_short_text(str(row.get("display_source") or ""), 45))
        amount = float(row.get("signed_amount") or 0)
        included = bool(row.get("included_in_profit", True))
        accounting_note = (
            "\nℹ️ To‘lovda hisobga olingan, qayta ayrilmaydi."
            if lang == "uz" and not included
            else "\nℹ️ Уже учтено в выплате, повторно не вычитается."
            if not included
            else ""
        )
        items.append(
            (
                f"{index}. <b>{name}</b>\n🕒 {date_text} | "
                f"Manba: <code>{source}</code>\n"
                f"💳 <b>{_format_money(amount)}</b>{accounting_note}"
                if lang == "uz"
                else f"{index}. <b>{name}</b>\n🕒 {date_text} | "
                f"Источник: <code>{source}</code>\n"
                f"💳 <b>{_format_money(amount)}</b>{accounting_note}"
            )
        )
    await send_paginated_list(
        message,
        kind="uzum_expenses",
        title=title,
        summary=header,
        items=items,
        section="sales",
        reply_markup=finance_menu_for_message(message),
    )


@dp.callback_query(F.data.startswith("autotoggle:"))
async def automation_toggle_callback(callback: CallbackQuery) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    field = str(callback.data or "").split(":", 1)[-1]
    if field not in AUTOMATION_BOOL_FIELDS:
        await callback.answer("Неизвестная настройка", show_alert=True)
        return
    row = ensure_product_settings(telegram_id)
    update_product_setting(telegram_id, field, 0 if int(row.get(field) or 0) else 1)
    if callback.message:
        await callback.message.edit_text(
            automation_settings_text(telegram_id),
            reply_markup=automation_settings_markup(telegram_id),
        )
    await callback.answer("Сохранено")


@dp.callback_query(F.data.startswith("autoedit:"))
@dp.callback_query(F.data.startswith("notifyedit:"))
async def automation_edit_callback(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    parts = str(callback.data or "").split(":")
    if parts and parts[0] == "notifyedit" and len(parts) == 3:
        return_section = parts[1]
        field = parts[2]
    else:
        field = parts[1] if len(parts) > 1 else ""
        if field in {"lead_time_days", "safety_days", "target_cover_days"}:
            return_section = "supply"
        elif field in FINANCE_NUMERIC_LIMITS:
            return_section = "finance"
        else:
            return_section = "automation"
    if field not in PRODUCT_NUMERIC_LIMITS and field not in FINANCE_NUMERIC_LIMITS:
        await callback.answer("Неизвестная настройка", show_alert=True)
        return
    lang = get_user_language(telegram_id)
    prompts_ru = {
        "daily_hour": "Введите час ежедневного отчёта: от 0 до 23.",
        "weekly_weekday": "Введите день недели: 1 — понедельник, 7 — воскресенье.",
        "weekly_hour": "Введите час еженедельного отчёта: от 0 до 23.",
        "monthly_day": "Введите день месяца: от 1 до 28.",
        "monthly_hour": "Введите час ежемесячного отчёта: от 0 до 23.",
        "low_stock_threshold": "Введите порог низкого остатка в штуках.",
        "lead_time_days": "Через сколько дней товар обычно приезжает на склад?",
        "safety_days": "На сколько дней нужен страховой запас?",
        "target_cover_days": "На сколько дней продаж формировать рекомендуемую поставку?",
        "tax_percent": "Введите налог в процентах, например 4.",
        "advertising_monthly": "Введите средние расходы на рекламу за месяц в сумах.",
        "other_monthly": "Введите другие ежемесячные расходы в сумах.",
    }
    prompts_uz = {
        "daily_hour": "Kunlik hisobot soatini kiriting: 0 dan 23 gacha.",
        "weekly_weekday": "Hafta kunini kiriting: 1 — dushanba, 7 — yakshanba.",
        "weekly_hour": "Haftalik hisobot soatini kiriting: 0 dan 23 gacha.",
        "monthly_day": "Oy kunini kiriting: 1 dan 28 gacha.",
        "monthly_hour": "Oylik hisobot soatini kiriting: 0 dan 23 gacha.",
        "low_stock_threshold": "Kam qoldiq chegarasini dona bilan kiriting.",
        "lead_time_days": "Tovar omborga odatda necha kunda yetib keladi?",
        "safety_days": "Necha kunlik xavfsizlik zaxirasi kerak?",
        "target_cover_days": "Tavsiya etilgan yetkazish necha kunlik savdoga yetsin?",
        "tax_percent": "Soliq foizini kiriting, masalan 4.",
        "advertising_monthly": "Bir oylik reklama xarajatini so‘mda kiriting.",
        "other_monthly": "Boshqa oylik xarajatlarni so‘mda kiriting.",
    }
    await state.set_state(ProductSettingsStates.waiting_for_value)
    await state.update_data(product_setting_field=field, product_setting_return_section=return_section)
    if callback.message:
        await answer_message(callback.message, 
            (prompts_uz if lang == "uz" else prompts_ru)[field],
            reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(
                    text="❌ Bekor qilish" if lang == "uz" else "❌ Отмена",
                    callback_data="settingeditcancel",
                )
            ]]),
        )
    await callback.answer()


@dp.callback_query(F.data == "settingeditcancel")
async def automation_edit_cancel_callback(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user:
        return
    telegram_id = int(callback.from_user.id)
    await state.clear()
    if callback.message:
        await callback.message.edit_text(
            "Bekor qilindi." if get_user_language(telegram_id) == "uz" else "Изменение отменено."
        )
    await callback.answer()


@dp.message(ProductSettingsStates.waiting_for_value)
async def product_setting_value_received(message: Message, state: FSMContext) -> None:
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    data = await state.get_data()
    field = str(data.get("product_setting_field") or "")
    return_section = str(data.get("product_setting_return_section") or "automation")
    raw = str(message.text or "").strip().replace(" ", "").replace(",", ".")
    try:
        value = float(raw)
    except ValueError:
        await answer_message(message, "Son kiriting." if lang == "uz" else "Введите число.")
        return
    limits = PRODUCT_NUMERIC_LIMITS.get(field) or FINANCE_NUMERIC_LIMITS.get(field)
    if not limits or not (limits[0] <= value <= limits[1]):
        await answer_message(message, 
            f"Qiymat {limits[0]:g} dan {limits[1]:g} gacha bo‘lishi kerak."
            if lang == "uz" and limits
            else f"Допустимое значение: от {limits[0]:g} до {limits[1]:g}." if limits
            else "Неизвестная настройка.",
        )
        return
    if field == "weekly_weekday":
        value -= 1
    if field in PRODUCT_NUMERIC_LIMITS:
        update_product_setting(telegram_id, field, int(value))
        await state.clear()
        if field in {"lead_time_days", "safety_days", "target_cover_days"}:
            await answer_message(message, supply_settings_text(telegram_id), reply_markup=supply_settings_markup(telegram_id))
        elif return_section in NOTIFICATION_SECTION_FIELDS:
            await answer_message(message, 
                notification_section_text(telegram_id, return_section),
                reply_markup=notification_section_markup(telegram_id, return_section),
            )
        else:
            await answer_message(message, automation_settings_text(telegram_id), reply_markup=automation_settings_markup(telegram_id))
        return
    shop_id = db.get_default_shop_id(telegram_id)
    if shop_id is None:
        await state.clear()
        await answer_message(message, "Avval do‘konni ulang." if lang == "uz" else "Сначала подключите магазин.", reply_markup=menu_for_message(message))
        return
    update_finance_setting(telegram_id, int(shop_id), field, value)
    await state.clear()
    expense_summary = await load_finance_settings_uzum_expenses(
        telegram_id,
        int(shop_id),
    )
    await answer_message(message, 
        finance_settings_text(
            telegram_id,
            int(shop_id),
            uzum_expenses=expense_summary,
        ),
        reply_markup=finance_settings_markup(telegram_id),
    )


# --- Денежный центр действий и прозрачная оценка пользы ---
def _finance_rows_for_last_days(
    rows: list[dict[str, Any]],
    days: int,
    *,
    now: datetime | None = None,
) -> list[dict[str, Any]]:
    now_local = now or datetime.now(UZT)
    if now_local.tzinfo is not None:
        now_naive = now_local.astimezone(UZT).replace(tzinfo=None)
    else:
        now_naive = now_local
    cutoff = now_naive - timedelta(days=max(1, int(days)))
    dated: list[dict[str, Any]] = []
    unknown: list[dict[str, Any]] = []
    for item in rows:
        dt = _finance_datetime_for_report(item)
        if dt is None:
            unknown.append(item)
        elif dt >= cutoff:
            dated.append(item)
    return dated if dated else unknown


async def _collect_business_control_data(
    telegram_id: int,
    client: UzumClient,
    shop_id: int,
) -> dict[str, Any]:
    date_from, date_to = _days_range_ms(30)
    finance_rows, _, source_info = await _load_finance_range_flexible(
        client,
        shop_id,
        date_from,
        date_to,
    )
    stats = _build_noorza_today_stats(finance_rows)
    stats["cancelled_value"] = sum(
        _finance_gross_revenue(item)
        for item in finance_rows
        if _is_cancelled_status(_finance_status(item))
    )
    stock_raw = await load_sku_rows(client, shop_id, max_pages=50)
    await sync_uzum_sku_financials(
        client,
        telegram_id,
        shop_id,
        stock_rows=stock_raw,
    )
    costs = get_unit_cost_map(telegram_id, shop_id)
    product_rows = _build_unit_rows_from_finance(finance_rows, costs)
    sales_7 = _finance_rows_for_last_days(finance_rows, 7)
    stock_rows, _ = _build_stock_report_rows(stock_raw, sales_7)
    settings = ensure_product_settings(telegram_id)
    replenishment = build_replenishment_plan(stock_raw, finance_rows, settings)
    plan_by_key: dict[str, dict[str, Any]] = {}
    for plan_item in replenishment:
        for key in _stock_match_keys(plan_item.get("row") or {}):
            plan_by_key[key] = plan_item
    for stock_item in stock_rows:
        stock_item["low_stock_threshold"] = int(settings.get("low_stock_threshold") or 0)
        plan_item = next(
            (plan_by_key[key] for key in _stock_match_keys(stock_item) if key in plan_by_key),
            None,
        )
        if plan_item:
            stock_item.update({
                "risk_value": float(plan_item.get("risk_value") or 0),
                "recommended_qty": int(plan_item.get("recommended_qty") or 0),
                "reorder_date": plan_item.get("reorder_date"),
                "avg_daily": float(plan_item.get("avg_daily") or 0),
                "days_left": plan_item.get("days_left"),
            })

    loss_filters: list[str] = []
    loss_data_available = True
    try:
        loss_raw, loss_filters = await _load_all_time_loss_rows(client, shop_id)
        loss_data_available = bool(
            _loss_report_scan_status(client, shop_id).get("missing_data_available")
        )
        _, lost_rows = _build_stock_report_rows(loss_raw, sales_7)
    except Exception:
        logging.exception("Control center: all-time losses failed user=%s shop=%s", telegram_id, shop_id)
        loss_data_available = False
        lost_rows = []

    stock_for_actions = [{**row, "missing": 0, "defected": 0} for row in stock_rows]
    actions = _build_premium_actions(stock_for_actions + lost_rows, product_rows, stats)
    visible_actions = sync_business_actions(telegram_id, shop_id, actions)
    return {
        "actions": visible_actions,
        "all_actions": actions,
        "replenishment": replenishment,
        "stats": stats,
        "products": product_rows,
        "stock": stock_rows,
        "lost": lost_rows,
        "source_info": source_info,
        "loss_filters": loss_filters,
        "loss_data_available": loss_data_available,
        "generated_at": datetime.now(UZT),
    }


def _business_center_text(
    telegram_id: int,
    shop_id: int,
    data: dict[str, Any],
) -> str:
    lang = get_user_language(telegram_id)
    actions = list(data.get("actions") or [])
    critical = sum(1 for item in actions if item.get("priority") == "critical")
    warnings = sum(1 for item in actions if item.get("priority") == "warning")
    generated = data.get("generated_at")
    generated_text = generated.strftime("%d.%m.%Y %H:%M") if isinstance(generated, datetime) else "—"
    if lang == "uz":
        lines = [
            "🚨 <b>Hozir muhim</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            f"🕒 Yangilandi: {generated_text}",
            "",
            f"🔴 Jiddiy: <b>{critical}</b> | 🟡 Diqqat: <b>{warnings}</b>",
            "Quyida muammolar va nima qilish kerakligi oddiy tartibda ko‘rsatilgan.",
        ]
        if not actions:
            lines.extend(["", "✅ Tekshirilgan bo‘limlarda faol muammo topilmadi yoki ular vaqtincha yashirilgan."])
        else:
            lines.extend(["", "<b>Avval nima qilish kerak:</b>"])
            for index, action in enumerate(actions[:5], start=1):
                lines.extend([
                    "",
                    f"{index}. <b>{escape(str(action.get('category_uz') or 'Vazifa'))}</b>",
                    f"📦 {escape(_short_text(str(action.get('title') or '—'), 75))}",
                    f"⚠️ {escape(str(action.get('problem_uz') or ''))}",
                    f"➡️ {escape(str(action.get('recommendation_uz') or ''))}",
                ])
        if not bool(data.get("loss_data_available", True)):
            lines.extend([
                "",
                "⚠️ Yo‘qotish va brak bo‘limini tekshirib bo‘lmadi. Bu natija nol deb hisoblanmadi.",
            ])
        lines.extend(["", "🔄 Ma’lumotlarni qayta tekshirish uchun pastdagi tugmani bosing."])
        return "\n".join(lines)

    lines = [
        "🚨 <b>Важно сейчас</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        f"🕒 Обновлено: {generated_text}",
        "",
        f"🔴 Критично: <b>{critical}</b> | 🟡 Внимание: <b>{warnings}</b>",
        "Ниже — проблемы и конкретные действия без смешивания разных сумм.",
    ]
    if not actions:
        lines.extend(["", "✅ В проверенных разделах активных проблем не найдено либо они временно отложены."])
    else:
        lines.extend(["", "<b>Что сделать в первую очередь:</b>"])
        for index, action in enumerate(actions[:5], start=1):
            lines.extend([
                "",
                f"{index}. <b>{escape(str(action.get('category_ru') or 'Задача'))}</b>",
                f"📦 {escape(_short_text(str(action.get('title') or '—'), 75))}",
                f"⚠️ {escape(str(action.get('problem_ru') or ''))}",
                f"➡️ {escape(str(action.get('recommendation_ru') or ''))}",
            ])
    if not bool(data.get("loss_data_available", True)):
        lines.extend([
            "",
            "⚠️ Раздел потерь и брака проверить не удалось. Это не подменено нулевым результатом.",
        ])
    lines.extend(["", "🔄 Нажмите кнопку ниже, чтобы заново проверить данные Uzum."])
    return "\n".join(lines)


def _business_center_markup(
    telegram_id: int,
    shop_id: int,
    actions: list[dict[str, Any]],
) -> InlineKeyboardMarkup:
    lang = get_user_language(telegram_id)
    uz = lang == "uz"
    rows = [[
        InlineKeyboardButton(
            text=("🔄 Qayta tekshirish" if uz else "🔄 Проверить снова"),
            callback_data=f"biz:refresh:{shop_id}",
        ),
    ]]
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def _render_business_center(
    target: Message,
    telegram_id: int,
    client: UzumClient,
    shop_id: int,
    *,
    edit: bool = False,
) -> dict[str, Any]:
    data = await _collect_business_control_data(telegram_id, client, shop_id)
    text = _business_center_text(telegram_id, shop_id, data)
    markup = _business_center_markup(telegram_id, shop_id, list(data.get("actions") or []))
    if edit:
        try:
            await target.edit_text(text, reply_markup=markup)
        except Exception:
            await answer_message(target, text, reply_markup=markup)
    else:
        await answer_message(target, text, reply_markup=markup)
    return data


@dp.message(Command("control_center", "business_actions", "money_actions"))
@dp.message(F.text.in_({"💼 Центр действий", "💼 Amallar markazi"}))
async def business_control_center(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    await answer_message(message, 
        "⌛ Do‘kon tekshirilmoqda..." if lang == "uz" else "⌛ Проверяю магазин и расставляю приоритеты...",
        reply_markup=attention_menu_for_message(message),
    )
    try:
        await _render_business_center(message, telegram_id, client, shop_id)
    except Exception as exc:
        await send_api_error(message, exc)


def _business_value_text(
    telegram_id: int,
    shop_id: int,
    data: dict[str, Any],
) -> str:
    lang = get_user_language(telegram_id)
    actions = list(data.get("actions") or [])
    active_total = sum(max(0.0, float(item.get("amount") or 0)) for item in actions)
    resolved_total = resolved_business_value(telegram_id, shop_id)
    categories: dict[str, float] = {}
    for item in actions:
        name = str(
            (item.get("category_uz") if lang == "uz" else item.get("category_ru"))
            or "—"
        )
        categories[name] = categories.get(name, 0.0) + max(0.0, float(item.get("amount") or 0))
    top_categories = sorted(categories.items(), key=lambda pair: pair[1], reverse=True)[:5]
    if lang == "uz":
        lines = [
            "📈 <b>Botning biznes uchun foydasi</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            "",
            f"🎯 Hozir nazoratdagi potensial summa: <b>{_format_money(active_total)}</b>",
            f"✅ Shu oy bajarilgan vazifalar summasi: <b>{_format_money(resolved_total)}</b>",
            f"📋 Faol vazifalar: <b>{len(actions)}</b>",
        ]
        if top_categories:
            lines.extend(["", "<b>Asosiy manbalar:</b>"])
            lines.extend(f"• {escape(name)}: <b>{_format_money(amount)}</b>" for name, amount in top_categories)
        lines.extend(["", "ℹ️ Bu ko‘rsatkichlar potensial ta’sir va bajarilgan vazifalarni ko‘rsatadi; bankdagi haqiqiy tejash emas."])
        return "\n".join(lines)
    lines = [
        "📈 <b>Польза бота для бизнеса</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        "",
        f"🎯 Сейчас под контролем: <b>{_format_money(active_total)}</b>",
        f"✅ Сумма отмеченных решёнными задач за месяц: <b>{_format_money(resolved_total)}</b>",
        f"📋 Активных задач: <b>{len(actions)}</b>",
    ]
    if top_categories:
        lines.extend(["", "<b>Основные источники потенциального эффекта:</b>"])
        lines.extend(f"• {escape(name)}: <b>{_format_money(amount)}</b>" for name, amount in top_categories)
    lines.extend(["", "ℹ️ Это оценка потенциального влияния и выполненных задач, а не подтверждённая банковская экономия."])
    return "\n".join(lines)


@dp.message(Command("bot_value", "value_report", "roi"))
@dp.message(F.text.in_({"📈 Польза бота", "📈 Bot foydasi", "📈 Эффект рекомендаций", "📈 Tavsiyalar ta’siri"}))
async def business_value_report(message: Message) -> None:
    req = await require_connection(message)
    if req is None:
        return
    telegram_id, client, shop_id = req
    lang = get_user_language(telegram_id)
    await answer_message(message, "⌛ Foyda hisoblanmoqda..." if lang == "uz" else "⌛ Считаю потенциальную пользу...", reply_markup=attention_menu_for_message(message))
    try:
        data = await _collect_business_control_data(telegram_id, client, shop_id)
        await answer_message(message, 
            _business_value_text(telegram_id, shop_id, data),
            reply_markup=_business_center_markup(telegram_id, shop_id, list(data.get("actions") or [])),
        )
    except Exception as exc:
        await send_api_error(message, exc)


def _user_has_shop(telegram_id: int, shop_id: int) -> bool:
    return any(int(row["shop_id"]) == int(shop_id) for row in db.list_shops(telegram_id))


@dp.callback_query(F.data.startswith("biz:"))
async def business_action_callback(callback: CallbackQuery) -> None:
    if not callback.from_user or not callback.message:
        return
    telegram_id = int(callback.from_user.id)
    parts = str(callback.data or "").split(":")
    if len(parts) < 3 or not parts[2].isdigit():
        await callback.answer("Некорректная команда", show_alert=True)
        return
    operation = parts[1]
    shop_id = int(parts[2])
    if not _user_has_shop(telegram_id, shop_id):
        await callback.answer("Магазин недоступен", show_alert=True)
        return
    lang = get_user_language(telegram_id)
    if operation in {"resolved", "snoozed"}:
        if len(parts) < 4:
            await callback.answer("Задача не найдена", show_alert=True)
            return
        ok = update_business_action_state(telegram_id, shop_id, parts[3], operation)
        if not ok:
            await callback.answer(
                "Vazifa topilmadi yoki allaqachon yangilangan"
                if lang == "uz"
                else "Задача не найдена или уже обновлена",
                show_alert=True,
            )
            return
        await callback.answer(
            ("Bajarildi" if operation == "resolved" else "3 kunga qoldirildi")
            if lang == "uz"
            else ("Отмечено решённым" if operation == "resolved" else "Отложено на 3 дня"),
        )
    else:
        await callback.answer("Yangilanmoqda..." if lang == "uz" else "Обновляю...")
    client = get_uzum_for_user(telegram_id)
    if client is None:
        return
    try:
        data = await _collect_business_control_data(telegram_id, client, shop_id)
        if operation == "value":
            text = _business_value_text(telegram_id, shop_id, data)
        else:
            text = _business_center_text(telegram_id, shop_id, data)
        await callback.message.edit_text(
            text,
            reply_markup=_business_center_markup(telegram_id, shop_id, list(data.get("actions") or [])),
        )
    except Exception:
        logging.exception("Business action callback failed user=%s shop=%s", telegram_id, shop_id)


@dp.message(F.text.in_({
    "🚚 Что заказать",
    "🚚 Nima buyurtma qilish",
    "🚚 План поставки",
    "🚚 Yetkazib berish rejasi",
}))
async def supply_plan_button(message: Message) -> None:
    await smart_lowstock(message)


@dp.message(F.text)
async def friendly_auto_start(message: Message, state: FSMContext) -> None:
    """Показывает понятное стартовое меню, если новый клиент написал любое сообщение вместо /start."""
    telegram_id = upsert_from_message(message)
    lang = get_user_language(telegram_id)
    current_state = await state.get_state()

    # Если пользователь был в процессе подключения/импорта, не сбрасываем состояние без причины.
    if current_state:
        if lang == "uz":
            await answer_message(message, 
                "Hozir bot avvalgi amal uchun ma’lumot kutmoqda. Oldingi ko‘rsatmaga muvofiq javob bering "
                "yoki ekrandagi <b>Bekor qilish</b> tugmasini bosing.",
                reply_markup=menu_for_message(message),
            )
        else:
            await answer_message(message, 
                "Сейчас бот ждёт данные для предыдущего действия. Ответьте по подсказке выше "
                "или нажмите кнопку <b>Отмена</b>, если она показана.",
                reply_markup=menu_for_message(message),
            )
        return

    ensure_subscription(telegram_id)
    connected = db.has_uzum_connection(telegram_id)
    if lang == "uz":
        text = (
            "Bu xabarni amal sifatida tanimadim. Kerakli bo‘limni pastdagi tugmalar orqali tanlang 👇"
            if connected
            else "Avval <b>🎥 Qanday ulash kerak</b>, so‘ng <b>🔌 Do‘konni ulash</b> tugmasini bosing 👇"
        )
    else:
        text = (
            "Не распознал это как действие. Выберите нужный раздел кнопкой внизу 👇"
            if connected
            else "Сначала нажмите <b>🎥 Как подключить</b>, затем <b>🔌 Подключить магазин</b> 👇"
        )
    await answer_message(message, text, reply_markup=menu_for_message(message))


@dp.message(F.photo)
@dp.message(F.document)
async def recover_payment_receipt_after_restart(message: Message, state: FSMContext) -> None:
    """Resume a persisted payment request if the in-memory FSM was lost on restart."""
    telegram_id = upsert_from_message(message)
    pending = latest_awaiting_payment_request(telegram_id)
    if not pending:
        return
    await state.set_state(PaymentStates.waiting_for_receipt)
    await state.update_data(payment_request_id=int(pending["id"]))
    await payment_receipt_received(message, state)


# --- Финальная чистка узбекских сообщений для клиентов ---
# Убирает оставшиеся русские фразы в разделах уведомлений, подписки и помощи.
_FINAL_UZ_TRANSLATE_RUNTIME_TEXT_TO_UZ = _translate_runtime_text_to_uz_clean3


def _translate_runtime_text_to_uz_final(text: str) -> str:
    if not isinstance(text, str) or not text:
        return text
    text = _FINAL_UZ_TRANSLATE_RUNTIME_TEXT_TO_UZ(text)

    fixes = [
        # Уведомления о низких остатках
        ("📉 <b>Уведомления о низких остатках</b>", "📉 <b>Kam qoldiq xabarnomalari</b>"),
        ("Уведомления о низких остатках", "Kam qoldiq xabarnomalari"),
        ("📉 <b>Низкие остатки</b>", "📉 <b>Kam qoldiq</b>"),
        ("Низкие остатки", "Kam qoldiq"),
        ("Порог:", "Chegara:"),
        ("Chegara: ≤", "Chegara: ≤"),
        ("шт.", "dona"),
        ("Проверка каждые:", "Tekshiruv har"),
        ("Tekshiruv har: <b>", "Tekshiruv har <b>"),
        ("Tekshiruv har <b>1800</b> soniya", "Tekshiruv har <b>1800</b> soniyada"),
        ("Tekshiruv har <b>300</b> soniya", "Tekshiruv har <b>300</b> soniyada"),
        ("Tekshiruv har <b>60</b> soniya", "Tekshiruv har <b>60</b> soniyada"),
        ("Состояние: остатки уже запомнены", "Holat: qoldiqlar allaqachon eslab qolingan"),
        ("Состояние: нулевые остатки уже запомнены", "Holat: nol qoldiqlar allaqachon eslab qolingan"),
        ("Состояние: инициализация при следующей проверке", "Holat: keyingi tekshiruvda ishga tushadi"),
        ("Holat: остатки уже запомнены", "Holat: qoldiqlar allaqachon eslab qolingan"),
        ("Holat: нулевые остатки уже запомнены", "Holat: nol qoldiqlar allaqachon eslab qolingan"),
        ("Holat: инициализация при следующей проверке", "Holat: keyingi tekshiruvda ishga tushadi"),
        ("Бот уведомит, когда товар впервые опустится до порога или ниже.", "Tovar birinchi marta belgilangan chegaragacha yoki undan pastga tushganda bot xabar beradi."),
        ("Бот уведомит, когда товар впервые опустится до остатка <b>0</b>.", "Tovar qoldig‘i birinchi marta <b>0</b> bo‘lganda bot xabar beradi."),

        # Подписка / тарифы
        ("💎 <b>Uzum Seller Assistant obunasi</b>", "💎 <b>Uzum Seller Assistant obunasi</b>"),
        ("Nimalar kiradi:", "Nimalar kiradi:"),
        ("1 месяц", "1 oy"),
        ("3 месяца", "3 oy"),
        ("6 месяцев", "6 oy"),
        ("1 oy — 300 000 so‘m | 3 oy — 800 000 so‘m | 6 oy — 1 500 000 so‘m | Без ограничений по количеству магазинов", "1 oy — 300 000 so‘m | 3 oy — 800 000 so‘m | 6 oy — 1 500 000 so‘m | Do‘konlar soni cheklanmagan"),
        ("Без ограничений по количеству магазинов", "Do‘konlar soni cheklanmagan"),
        ("Без ограничений по количеству do‘konlar", "Do‘konlar soni cheklanmagan"),
        ("To‘lov uchun administratorga yozing:", "To‘lov uchun administratorga yozing:"),
        ("Нажмите кнопку ниже, напишите администратору и отправьте чек. После проверки доступ будет продлён.", "Quyidagi tugmani bosing, administratorga yozing va chekni yuboring. Tekshiruvdan keyin kirish uzaytiriladi."),
        ("Нажмите кнопку ниже, напишите администратору и отправьте чек.", "Quyidagi tugmani bosing, administratorga yozing va chekni yuboring."),
        ("После проверки доступ будет продлён.", "Tekshiruvdan keyin kirish uzaytiriladi."),
        ("Чек tekshirilgach, administrator kirishni uzaytiradi.", "Chek tekshirilgach, administrator kirishni uzaytiradi."),
        ("Подписка", "Obuna"),
        ("подписка", "obuna"),

        # Остатки / продажи / статусы
        ("Статус:", "Holat:"),
        ("Status:", "Holat:"),
        ("Holat: ✅ включены", "Holat: ✅ yoqilgan"),
        ("Holat: ❌ выключены", "Holat: ❌ o‘chirilgan"),
        ("включены", "yoqilgan"),
        ("выключены", "o‘chirilgan"),
        ("Магазин:", "Do‘kon:"),
        ("Do‘kon:", "Do‘kon:"),
        ("сум", "so‘m"),
        ("сек", "soniya"),

        # Команды и подсказки
        ("Нажмите кнопку ниже", "Quyidagi tugmani bosing"),
        ("напишите администратору", "administratorga yozing"),
        ("отправьте чек", "chekni yuboring"),
        ("Проверка", "Tekshiruv"),
        ("Состояние", "Holat"),
        ("Порог", "Chegara"),
    ]
    for old, new in fixes:
        text = text.replace(old, new)

    # Небольшая нормализация после замен
    text = text.replace("soniya.", "soniya")
    text = text.replace("soniyaiya", "soniya")
    text = text.replace("Holat::", "Holat:")
    text = text.replace("Chegara::", "Chegara:")
    text = text.replace("Tekshiruv har: har", "Tekshiruv har")
    text = text.replace("Tekshiruv har har", "Tekshiruv har")
    return text


# --- FULL CHECK: финальная узбекская чистка перед запуском ---
# Этот слой специально стоит самым последним: исправляет смешанные русско-узбекские
# фразы, которые появляются из старых русских отчётов после автоматической замены.
_FULL_CHECK_TRANSLATE_RUNTIME_TEXT_TO_UZ = _translate_runtime_text_to_uz_final


def _translate_runtime_text_to_uz_full_check(text: str) -> str:
    if not isinstance(text, str) or not text:
        return text
    text = _FULL_CHECK_TRANSLATE_RUNTIME_TEXT_TO_UZ(text)

    fixes = [
        # Частые артефакты от замен "день/дней" внутри слова "сегодня/средняя"
        ("сегоkun", "bugun"),
        ("Сегоkun", "Bugun"),
        ("сегодня", "bugun"),
        ("Сегодня", "Bugun"),
        ("Среkunя строка", "O‘rtacha savdo"),
        ("Средняя строка", "O‘rtacha savdo"),
        ("O‘rtacha строка", "O‘rtacha savdo"),
        ("Отменённых qatorlar", "Bekor qilinganlar"),
        ("Отмененных qatorlar", "Bekor qilinganlar"),
        ("Отменённых строк", "Bekor qilinganlar"),
        ("Отмененных строк", "Bekor qilinganlar"),

        # Подключение API
        ("🔌 <b>Подключение магазина</b>", "🔌 <b>Do‘konni ulash</b>"),
        ("Чтобы подключить магазин, создайте API-ключ в кабинете Uzum Seller и отправьте его сюда.", "Do‘konni ulash uchun Uzum Seller kabinetida API-kalit yarating va shu yerga yuboring."),
        ("🎥 Видеоинструкция", "🎥 Videoqo‘llanma"),
        ("📌 Текстовая инструкция", "📌 Matnli qo‘llanma"),
        ("Отправьте API-ключ следующим сообщением.", "API-kalitni keyingi xabarda yuboring."),
        ("Отмена:", "Bekor qilish:"),
        ("Похоже, это не Uzum API-токен.", "Bu Uzum API-kalitiga o‘xshamaydi."),
        ("Отправьте полный токен или нажмите", "To‘liq kalitni yuboring yoki bosing"),
        ("✅ <b>Магазин уже подключён</b>", "✅ <b>Do‘kon allaqachon ulangan</b>"),
        ("Если вы случайно нажали <b>🔌 Подключить</b>, ничего страшного — старый API-ключ не удалён и не слетит.", "Agar <b>🔌 Ulash</b> tugmasini tasodifan bosgan bo‘lsangiz, xavotir olmang — eski API-kalit o‘chirilmaydi."),
        ("Чтобы заменить API-ключ, используйте только команду", "API-kalitni almashtirish uchun faqat quyidagi buyruqdan foydalaning:"),
        ("Чтобы полностью удалить подключение:", "Ulanishni butunlay o‘chirish uchun:"),
        ("🔐 <b>Uzum API-ключ не принят</b>", "🔐 <b>Uzum API-kalit qabul qilinmadi</b>"),
        ("Возможно, ключ неверный, удалён или истёк.", "Kalit noto‘g‘ri, o‘chirilgan yoki muddati tugagan bo‘lishi mumkin."),
        ("Создайте новый ключ в кабинете Uzum Seller и подключите его через", "Uzum Seller kabinetida yangi kalit yarating va uni ulang:"),
        ("✅ Подключение к Uzum API удалено. Можно подключить заново через", "✅ Uzum API ulanishi o‘chirildi. Qayta ulash uchun:"),

        # Видео / инструкция / безопасность / поддержка
        ("🎥 <b>Видеоинструкция по подключению API</b>", "🎥 <b>API ulash bo‘yicha videoqo‘llanma</b>"),
        ("В видео коротко показано:", "Videoda qisqa ko‘rsatilgan:"),
        ("Где в кабинете Uzum Seller находятся ключи API.", "Uzum Seller kabinetida API kalitlari qayerda joylashgani."),
        ("Как создать новый ключ.", "Yangi kalitni qanday yaratish."),
        ("Как подключить ключ к боту через", "Kalitni botga qanday ulash:"),
        ("Нажмите кнопку ниже, чтобы открыть видео", "Videoni ochish uchun quyidagi tugmani bosing"),
        ("▶️ Смотреть видео", "▶️ Videoni ko‘rish"),
        ("🔑 <b>Как подключить Uzum API к боту</b>", "🔑 <b>Uzum API-kalitni botga qanday ulash mumkin</b>"),
        ("API-ключ создаётся только в вашем кабинете Uzum Seller.", "API-kalit faqat sizning Uzum Seller kabinetingizda yaratiladi."),
        ("Это не пароль от кабинета, ключ можно удалить в любой момент.", "Bu kabinet paroli emas, kalitni istalgan vaqtda o‘chirishingiz mumkin."),
        ("Где взять API-ключ:", "API-kalitni qayerdan olish mumkin:"),
        ("Нажмите на профиль / аватарку в правом верхнем углу.", "O‘ng yuqori burchakdagi profil / avatarkani bosing."),
        ("Откройте", "Oching:"),
        ("Ключи API", "API kalitlari"),
        ("Создать ключ", "Kalit yaratish"),
        ("Скопируйте ключ.", "Kalitni nusxalang."),
        ("Вернитесь в бот и отправьте ключ через", "Botga qayting va kalitni yuboring:"),
        ("🔐 <b>Безопасность API-ключа</b>", "🔐 <b>API-kalit xavfsizligi</b>"),
        ("Ваш Uzum API-ключ не показывается в боте и не отправляется обратно сообщением.", "Uzum API-kalitingiz botda ko‘rsatilmaydi va qayta xabar qilib yuborilmaydi."),
        ("После подключения бот старается удалить сообщение, где был отправлен ключ.", "Ulangandan keyin bot kalit yuborilgan xabarni o‘chirishga harakat qiladi."),
        ("В базе хранится только защищённая версия ключа.", "Bazaga kalitning faqat himoyalangan ko‘rinishi saqlanadi."),
        ("Вы можете в любой момент удалить подключение командой", "Ulanishni istalgan vaqtda quyidagi buyruq bilan o‘chirishingiz mumkin:"),
        ("🛟 <b>Поддержка Uzum Seller Assistant</b>", "🛟 <b>Uzum Seller Assistant yordami</b>"),
        ("Ваш Telegram ID:", "Telegram ID’ingiz:"),
        ("Если бот не показывает данные, проверьте:", "Agar bot ma’lumot ko‘rsatmasa, tekshiring:"),
        ("API-ключ активен в кабинете Uzum Seller.", "API-kalit Uzum Seller kabinetida faol."),
        ("У ключа есть доступ к нужному магазину.", "Kalit kerakli do‘konga kirish huquqiga ega."),
        ("В кабинете Uzum есть продажи за выбранный период.", "Uzum kabinetida tanlangan davr uchun savdolar bor."),
        ("Если меняли API-ключ — нажмите", "Agar API-kalitni almashtirgan bo‘lsangiz, bosing:"),

        # Подписка
        ("💎 <b>Подписка Uzum Seller Assistant</b>", "💎 <b>Uzum Seller Assistant obunasi</b>"),
        ("Что входит:", "Nimalar kiradi:"),
        ("продажи FBO/FBS за сегодня, вчера, 7 и 30 дней", "bugun, kecha, 7 va 30 kunlik FBO/FBS savdolar"),
        ("остатки и товары, которые заканчиваются", "qoldiqlar va tugab borayotgan tovarlar"),
        ("потерянные товары, если Uzum отдаёт их в API", "Uzum API bersa, yo‘qolgan tovarlar"),
        ("уведомления о новых продажах", "yangi savdolar haqida xabarnomalar"),
        ("работа с несколькими магазинами", "bir nechta do‘kon bilan ishlash"),
        ("Excel-отчёт и утренний отчёт", "Excel hisobot va ertalabki hisobot"),
        ("для нового пользователя", "yangi foydalanuvchi uchun"),
        ("💰 <b>Тарифы</b>", "💰 <b>Tariflar</b>"),
        ("Для оплаты напишите администратору", "To‘lov uchun administratorga yozing"),
        ("После проверки чекa администратор продлит доступ.", "Chek tekshirilgach, administrator kirishni uzaytiradi."),
        ("Проверить статус", "Holatni tekshirish"),
        ("Демо до:", "Demo muddati:"),
        ("Оплачено до:", "To‘langan sana:"),
        ("Тарифы:", "Tariflar:"),
        ("История оплат:", "To‘lovlar tarixi:"),
        ("Поддержка:", "Yordam:"),
        ("Заменить API-ключ:", "API-kalitni almashtirish:"),
        ("Удалить API-ключ:", "API-kalitni o‘chirish:"),
        ("⛔ Obuna закончилась", "⛔ Obuna muddati tugagan"),
        ("⛔ Подписка закончилась", "⛔ Obuna muddati tugagan"),
        ("👑 Админ-доступ: без ограничений", "👑 Admin kirish: cheklovsiz"),
        ("⛔ Пользователь заблокирован", "⛔ Foydalanuvchi bloklangan"),

        # Разделы / меню / общее
        ("Русский", "Rus tili"),
        ("Выберите действие", "Amalni tanlang"),
        ("Выберите раздел", "Bo‘limni tanlang"),
        ("Главное меню", "Asosiy menyu"),
        ("Действие отменено.", "Amal bekor qilindi."),
        ("Язык интерфейса", "Interfeys tili"),
        ("Выберите язык, на котором бот будет показывать меню и основные подсказки.", "Bot menyu va asosiy ko‘rsatmalarni qaysi tilda ko‘rsatishini tanlang."),
        ("Язык изменён", "Til o‘zgartirildi"),
        ("Админ-панель доступна только владельцу бота.", "Admin panel faqat bot egasi uchun."),
        ("Доступ ограничен", "Kirish cheklangan"),
        ("Бесплатный демо-доступ или подписка закончились.", "Bepul demo-kirish yoki obuna muddati tugagan."),
        ("Ваш Uzum-токен и настройки сохранены — после продления всё снова заработает.", "Uzum tokeningiz va sozlamalaringiz saqlanadi — obuna uzaytirilgach hammasi yana ishlaydi."),
        ("Проверить подписку", "Obunani tekshirish"),
        ("Оплата", "To‘lov"),
        ("Сначала подключите магазин", "Avval do‘konni ulang"),
        ("Сначала подключите Uzum API-токен", "Avval Uzum API-kalitini ulang"),
        ("Продажи", "Savdo"),
        ("Склад", "Ombor"),
        ("Уведомления", "Xabarnomalar"),
        ("Отчёты", "Hisobotlar"),
        ("Что проверить", "Tekshirish"),
        ("Помощь", "Yordam"),
        ("Подключить", "Ulash"),
        ("Магазины", "Do‘konlar"),
        ("Пользователь", "Foydalanuvchi"),
        ("Доступ", "Kirish"),
        ("Проверить подключение", "Ulanishni tekshirish"),
        ("Что делать", "Nima qilish kerak"),
        ("отправьте Uzum API-ключ", "Uzum API-kalitini yuboring"),

        # Продажи / финансы / отчёты
        ("💰 <b>Продажи за bugun</b>", "💰 <b>Bugungi savdo</b>"),
        ("💰 <b>Продажи за Bugun</b>", "💰 <b>Bugungi savdo</b>"),
        ("💰 <b>Продажи ", "💰 <b>Savdo "),
        ("Продаж:", "Savdolar:"),
        ("Товаров продано:", "Sotilgan tovarlar:"),
        ("Возвратов:", "Qaytarilganlar:"),
        ("Продаж не найдено", "Savdolar topilmadi"),
        ("Пока продаж tanlangan davr uchun не найдено.", "Tanlangan davr uchun hali savdolar topilmadi."),
        ("Если продажа только появилась в кабинете, она может отобразиться чуть позже.", "Agar savdo kabinetda endi paydo bo‘lgan bo‘lsa, botda biroz keyin ko‘rinishi mumkin."),
        ("Ответ Finance API пришёл, но строки продаж не найдены.", "Finance API javob berdi, lekin savdo qatorlari topilmadi."),
        ("Фрагмент ответа", "Javobdan parcha"),
        ("Показаны первые", "Birinchi"),
        ("позиций из", "pozitsiya ko‘rsatildi, jami"),
        ("Новая продажа", "Yangi savdo"),
        ("Заказ", "Buyurtma"),
        ("Цена:", "Narx:"),
        ("Чистая прибыль", "Sof foyda"),
        ("Топ товаров по прибыли", "Foyda bo‘yicha top tovarlar"),
        ("Top tovarlar по прибыли", "Foyda bo‘yicha top tovarlar"),
        ("Загрузить себестоимость", "Tannarxni yuklash"),
        ("Себестоимостей сохранено", "Saqlangan tannarxlar"),
        ("Себестоимость ещё не указана", "Tannarx hali ko‘rsatilmagan"),
        ("Добавить", "Qo‘shish"),
        ("Укажите себестоимость так", "Tannarxni shunday kiriting"),
        ("Например", "Masalan"),
        ("Теперь проверьте", "Endi tekshiring"),
        ("Юнит-экономику", "Unit iqtisodiyot"),
        ("Unit iqtisodiyot за", "Unit iqtisodiyot"),

        # Склад / товары / накладные
        ("📦 <b>Товары магазина</b>", "📦 <b>Do‘kon tovarlari</b>"),
        ("Tovarы магазина", "Do‘kon tovarlari"),
        ("📊 <b>Остатки FBO / склад Uzum</b>", "📊 <b>FBO qoldiqlari / Uzum ombori</b>"),
        ("Qoldiq FBO / склад Uzum", "FBO qoldiqlari / Uzum ombori"),
        ("Проверяю потерянные товары", "Yo‘qolgan tovarlar tekshirilmoqda"),
        ("Раздел использует поле quantityMissing из Products API. Если в кабинете Uzum потери считаются по актам иначе, сумма может отличаться.", "Bo‘lim Products API’dagi quantityMissing maydonidan foydalanadi. Agar Uzum kabinetida yo‘qotishlar boshqacha hisoblangan bo‘lsa, summa farq qilishi mumkin."),
        ("Загружаю FBO-накладные поставки", "FBO yuk xatlari yuklanmoqda"),
        ("Чтобы посмотреть состав, отправьте", "Tarkibini ko‘rish uchun yuboring"),
        ("Например:", "Masalan:"),
        ("Заказов по основным статусам не найдено", "Asosiy statuslar bo‘yicha buyurtmalar topilmadi"),
        ("Собираю общую сводку магазина", "Do‘kon bo‘yicha umumiy xulosa tayyorlanmoqda"),
        ("остаток изменился", "qoldiq o‘zgardi"),
        ("Показать товары с низким остатком", "Kam qoldiqdagi tovarlarni ko‘rsatish"),
        ("Готовлю подробный Excel-отчёт", "Batafsil Excel hisobot tayyorlanmoqda"),
        ("Это может занять 20–60 секунд", "Bu 20–60 soniya vaqt olishi mumkin"),
        ("собираю продажи, остатки и FBO-накладные", "savdolar, qoldiqlar va FBO yuk xatlari yig‘ilmoqda"),

        # Уведомления / отмены
        ("❌ <b>Уведомления об отменах</b>", "❌ <b>Bekor qilishlar xabarnomalari</b>"),
        ("Бот отслеживает новые отмены через Finance API.", "Bot yangi bekor qilishlarni Finance API orqali kuzatadi."),
        ("🛒 <b>Новая продажа</b>", "🛒 <b>Yangi savdo</b>"),

        # Что требует внимания
        ("Критичных проблем не видно. Можно посмотреть продажи и прибыль 30 kun uchun.", "Jiddiy muammo ko‘rinmayapti. 30 kunlik savdo va foydani ko‘rishingiz mumkin."),
        ("Начните с товаров, которые закончились: они не смогут продаваться, пока не пополнятся остатки.", "Avval tugagan tovarlardan boshlang: qoldiq to‘ldirilmaguncha ular sotilmaydi."),
        ("Сначала проверьте товары, которые скоро закончатся, особенно если они хорошо продаются.", "Avval tez tugaydigan tovarlarni tekshiring, ayniqsa ular yaxshi sotilayotgan bo‘lsa."),
        ("Проверьте purchasePrice в карточках Uzum: бот берёт себестоимость только из Uzum и не подставляет её вручную.", "Uzum kartalaridagi purchasePrice qiymatini tekshiring: bot tannarxni faqat Uzumdan oladi va qo‘lda almashtirmaydi."),
        ("Проверьте товары с низкой маржой: возможно, цена или себестоимость указаны невыгодно.", "Past marjali tovarlarni tekshiring: narx yoki tannarx foydasiz bo‘lishi mumkin."),
        ("Посмотрите товары без продаж: возможно, стоит изменить цену, фото или вывести товар из оборота.", "Sotilmayotgan tovarlarni ko‘ring: narxni, rasmlarni o‘zgartirish yoki tovarni chiqarish kerak bo‘lishi mumkin."),
        ("Проверьте сегодняшние отмены и товары, по которым они произошли.", "Bugungi bekor qilishlar va ular bo‘lgan tovarlarni tekshiring."),
        ("Ниже можете сразу открыть нужный раздел", "Quyida kerakli bo‘limni darhol ochishingiz mumkin"),
        ("Проверяю магазин", "Do‘kon tekshirilmoqda"),
        ("Скоро закончится", "Tez tugaydi"),
        ("Закончились", "Tugagan"),
        ("Без продаж", "Sotuv yo‘q"),
        ("Без себестоимости", "Tannarx yo‘q"),
        ("Низкая маржа", "Past marja"),
        ("Низкая прибыль", "Past foyda"),
        ("Отмены сегодня", "Bugungi bekor qilishlar"),
        ("Потерянные", "Yo‘qolganlar"),
        ("Рекомендация", "Tavsiya"),

        # Excel / выгрузки
        ("Сводка", "Xulosa"),
        ("Показатель", "Ko‘rsatkich"),
        ("Значение", "Qiymat"),
        ("Дата создания отчёта", "Hisobot yaratilgan sana"),
        ("Период продаж в деталях", "Savdolar davri batafsil"),
        ("SKU в остатках", "Qoldiqdagi SKU"),
        ("SKU заканчиваются", "Tugayotgan SKU"),
        ("SKU с потерями", "Yo‘qotishli SKU"),
        ("FBO накладных найдено", "FBO yuk xatlari topildi"),
        ("Состав накладных загружен", "Yuk xatlari tarkibi yuklandi"),
        ("Период", "Davr"),
        ("Позиций", "Pozitsiyalar"),
        ("Товаров, dona", "Tovarlar, dona"),
        ("ID заказа/операции", "Buyurtma/operatsiya ID"),
        ("SKU/код", "SKU/kod"),
        ("Выведено", "Chiqarilgan"),
        ("Сырой фрагмент", "Xom parcha"),
        ("Код продавца", "Sotuvchi kodi"),
        ("Категория", "Kategoriya"),
        ("Цена", "Narx"),
        ("Активно", "Faol"),
        ("Потеряно", "Yo‘qolgan"),
        ("Брак", "Yaroqsiz"),
        ("Ожидает", "Kutilmoqda"),
        ("Примерная so‘mма", "Taxminiy summa"),
        ("Номер", "Raqam"),
        ("Создана", "Yaratilgan"),
        ("Создан", "Yaratilgan"),
        ("Окно от", "Oyna boshi"),
        ("Окно до", "Oyna oxiri"),
        ("Принята", "Qabul qilingan"),
        ("По накладной", "Yuk xati bo‘yicha"),
        ("Закупочная цена", "Xarid narxi"),
        ("Сумма по накладной", "Yuk xati summasi"),

        # Админка — чтобы в узбекском режиме тоже не было каши, но команды оставляем как есть
        ("👑 Админ", "👑 Admin"),
        ("👥 Пользователи", "👥 Foydalanuvchilar"),
        ("💳 Оплаты", "💳 To‘lovlar"),
        ("⏳ Скоро заканчиваются", "⏳ Tugayotganlar"),
        ("⛔ Заблокированные", "⛔ Bloklanganlar"),
        ("📦 Бэкап базы", "📦 Baza zaxirasi"),
        ("📢 Рассылка", "📢 Xabar yuborish"),
        ("⬅️ Главное меню", "⬅️ Asosiy menyu"),
        ("Чтобы отправить сообщение всем пользователям, напишите", "Barcha foydalanuvchilarga xabar yuborish uchun yozing"),
        ("Пример", "Masalan"),
        ("Отправляю резервную копию базы. Храните файл аккуратно — там данные пользователей.", "Baza zaxirasi yuborilmoqda. Faylni ehtiyot saqlang — unda foydalanuvchilar ma’lumotlari bor."),
    ]

    for old, new in fixes:
        text = text.replace(old, new)

    # Yakuniy normalizatsiya: eng ko‘p uchraydigan aralashmalar
    import re
    text = re.sub(r"(?<=\d)\s*сум\b", " so‘m", text)
    text = re.sub(r"(?<=\d)\s*шт\.?\b", " dona", text)
    text = text.replace("so‘mма", "summa")
    text = text.replace("so‘mмы", "summaning")
    text = text.replace("Tovarов", "Tovarlar")
    text = text.replace("Qaytarilganов", "Qaytarilganlar")
    text = text.replace("Savdo 30 kun uchun", "30 kunlik savdo")
    text = text.replace("Savdo 7 kun uchun", "7 kunlik savdo")
    text = text.replace("Savdo bugun uchun", "Bugungi savdo")
    text = text.replace("Savdo kecha uchun", "Kechagi savdo")
    text = text.replace("за bugun", "bugun uchun")
    text = text.replace("за Kecha", "kecha uchun")
    text = text.replace("за 7 kun", "7 kun uchun")
    text = text.replace("за 30 kun", "30 kun uchun")
    text = text.replace(" | 1 oy", " | 1 oy")
    text = text.replace("soniyaунд", "soniya")
    text = text.replace("soniyaия", "soniya")
    text = text.replace("Holat::", "Holat:")
    text = text.replace("Chegara::", "Chegara:")
    text = text.replace("Tekshiruv har: ", "Tekshiruv har ")
    text = text.replace("Tekshiruv har <b>300</b> soniya", "Tekshiruv har <b>300</b> soniyada")
    text = text.replace("Tekshiruv har <b>1800</b> soniya", "Tekshiruv har <b>1800</b> soniyada")
    return text


# --- FINAL AUDIT LAYER: исправления после полной проверки примеров ---
_AUDIT_TRANSLATE_RUNTIME_TEXT_TO_UZ = _translate_runtime_text_to_uz_full_check


def translate_runtime_text_to_uz(text: str) -> str:
    if not isinstance(text, str) or not text:
        return text
    text = _AUDIT_TRANSLATE_RUNTIME_TEXT_TO_UZ(text)
    fixes = [
        ("💎 <b>Obuna Uzum Seller Assistant</b>", "💎 <b>Uzum Seller Assistant obunasi</b>"),
        ("✅ продажи FBO/FBS bugun uchun, вчера, 7 и 30 kun", "✅ bugun, kecha, 7 va 30 kunlik FBO/FBS savdolar"),
        ("✅ продажи FBO/FBS bugun uchun, kecha, 7 va 30 kun", "✅ bugun, kecha, 7 va 30 kunlik FBO/FBS savdolar"),
        ("продажи FBO/FBS bugun uchun, вчера, 7 и 30 kun", "bugun, kecha, 7 va 30 kunlik FBO/FBS savdolar"),
        ("Для оплаты administratorga yozing", "To‘lov uchun administratorga yozing"),
        ("Для оплаты", "To‘lov uchun"),
        ("Tovarlar продано", "Sotilgan tovarlar"),
        ("Tovarlar sotildi", "Sotilgan tovarlar"),
        ("Sotilgan tovarlar:", "Sotilgan tovarlar:"),
        ("✅ <b>Do‘kon уже подключён</b>", "✅ <b>Do‘kon allaqachon ulangan</b>"),
        ("Do‘kon уже подключён", "Do‘kon allaqachon ulangan"),
        ("Savdo bugun uchun", "Bugungi savdo"),
        ("Savdo kecha uchun", "Kechagi savdo"),
        ("Savdo 7 kun uchun", "7 kunlik savdo"),
        ("Savdo 30 kun uchun", "30 kunlik savdo"),
        ("Продажи bugun uchun", "Bugungi savdo"),
        ("Продажи kecha uchun", "Kechagi savdo"),
        ("Продажи 7 kun uchun", "7 kunlik savdo"),
        ("Продажи 30 kun uchun", "30 kunlik savdo"),
        ("Sotuvlar bugun uchun", "Bugungi savdo"),
        ("Sotuvlar kecha uchun", "Kechagi savdo"),
        ("Sotuvlar 7 kun uchun", "7 kunlik savdo"),
        ("Sotuvlar 30 kun uchun", "30 kunlik savdo"),
        ("вчера", "kecha"),
        ("7 и 30", "7 va 30"),
        ("и 30", "va 30"),
        ("уже", "allaqachon"),
        ("подключён", "ulangan"),
        ("подключен", "ulangan"),
        ("продано", "sotilgan"),
        ("продажи", "savdolar"),
        ("Продажи", "Savdolar"),
        ("товары", "tovarlar"),
        ("Товары", "Tovarlar"),
        ("остатки", "qoldiqlar"),
        ("Остатки", "Qoldiqlar"),
        ("которые заканчиваются", "tugab borayotgan"),
        ("уведомления", "xabarnomalar"),
        ("Уведомления", "Xabarnomalar"),
        ("новых", "yangi"),
        ("несколькими магазинами", "bir nechta do‘kon"),
        ("работа с", "ishlash:"),
        ("потерянные", "yo‘qolgan"),
        ("Потерянные", "Yo‘qolgan"),
        ("если Uzum отдаёт их в API", "agar Uzum API’da bersa"),
        ("для", "uchun"),
        ("нового пользователя", "yangi foydalanuvchi"),
    ]
    for old, new in fixes:
        text = text.replace(old, new)
    # Последняя нормализация заголовков и фраз после всех замен
    text = text.replace("💰 <b>Savdo bugun uchun</b>", "💰 <b>Bugungi savdo</b>")
    text = text.replace("💰 <b>Savdo kecha uchun</b>", "💰 <b>Kechagi savdo</b>")
    text = text.replace("💰 <b>Savdo 7 kun uchun</b>", "💰 <b>7 kunlik savdo</b>")
    text = text.replace("💰 <b>Savdo 30 kun uchun</b>", "💰 <b>30 kunlik savdo</b>")
    text = text.replace("💰 <b>Bugungi savdo uchun</b>", "💰 <b>Bugungi savdo</b>")
    text = text.replace("💰 <b>Kechagi savdo uchun</b>", "💰 <b>Kechagi savdo</b>")
    text = text.replace("savdolar FBO/FBS bugun uchun, kecha, 7 va 30 kun", "bugun, kecha, 7 va 30 kunlik FBO/FBS savdolar")
    text = text.replace("Tovarlar sotilgan", "Sotilgan tovarlar")
    return text


# --- Надёжный watcher отмен: хранит статусы в БД и проверяет последние 7 дней ---
# Причина: память Python очищается при SIGTERM/перезапуске BotHost. Без БД отмена,
# произошедшая во время перезапуска, могла быть принята за исходное состояние и не отправлялась.
@schema_once
def init_sale_status_watch_table() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sale_status_watch (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                identity_key TEXT NOT NULL,
                status TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, identity_key)
            )
            """
        )
        conn.commit()


def load_saved_sale_statuses(telegram_id: int, shop_id: int) -> dict[str, str]:
    init_sale_status_watch_table()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT identity_key, status
            FROM sale_status_watch
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    return {str(row["identity_key"]): str(row["status"] or "") for row in rows}


def save_sale_statuses(telegram_id: int, shop_id: int, statuses: dict[str, str]) -> None:
    if not statuses:
        return
    init_sale_status_watch_table()
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.executemany(
            """
            INSERT INTO sale_status_watch
                (telegram_id, shop_id, identity_key, status, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id, identity_key) DO UPDATE SET
                status = excluded.status,
                updated_at = excluded.updated_at
            """,
            [
                (int(telegram_id), int(shop_id), str(identity), str(status), now_text)
                for identity, status in statuses.items()
            ],
        )
        conn.execute(
            """
            DELETE FROM sale_status_watch
            WHERE telegram_id = ? AND shop_id = ? AND updated_at < ?
            """,
            (
                int(telegram_id),
                int(shop_id),
                _dt_to_db(_utc_now() - timedelta(days=30)) or "",
            ),
        )
        conn.commit()


init_sale_status_watch_table()


def _sales_digest_product_title(item: dict[str, Any]) -> str:
    return _finance_title(item)


def _sales_digest_event(
    item: dict[str, Any],
    *,
    detected_at: datetime | None = None,
) -> dict[str, Any]:
    normalized = _normalize_finance_row(item)
    sold_at = normalized.get("date")
    if isinstance(sold_at, datetime) and sold_at.tzinfo is None:
        sold_at = sold_at.replace(tzinfo=UZT)
    detected = detected_at or _utc_now()
    payout = max(0.0, float(normalized.get("payout") or 0))
    return {
        "event_key": sale_key(item),
        "identity_key": finance_identity_key(item),
        "order_id": str(normalized.get("order_id") or "-"),
        "product_title": _sales_digest_product_title(item),
        "sku_title": str(normalized.get("sku") or ""),
        "quantity": max(0.0, float(normalized.get("qty") or 0)),
        "revenue": max(0.0, float(normalized.get("revenue") or 0)),
        "commission": max(0.0, float(normalized.get("commission") or 0)),
        "logistics": max(0.0, float(normalized.get("logistics") or 0)),
        "payout": payout,
        "sold_at": _dt_to_db(sold_at) if isinstance(sold_at, datetime) else None,
        "detected_at": _dt_to_db(detected) or "",
    }


def enqueue_sales_digest_events(
    telegram_id: int,
    shop_id: int,
    items: list[dict[str, Any]],
    *,
    detected_at: datetime | None = None,
) -> int:
    if not items:
        return 0
    init_product_value_tables()
    detected = detected_at or _utc_now()
    events = [_sales_digest_event(item, detected_at=detected) for item in items]
    cutoff = _dt_to_db(detected - timedelta(days=7)) or ""
    with db.connect() as conn:
        before = conn.total_changes
        conn.executemany(
            """
            INSERT OR IGNORE INTO sales_digest_queue (
                telegram_id, shop_id, event_key, identity_key, order_id,
                product_title, sku_title, quantity, revenue, commission,
                logistics, payout, sold_at, detected_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    int(telegram_id),
                    int(shop_id),
                    event["event_key"],
                    event["identity_key"],
                    event["order_id"],
                    event["product_title"],
                    event["sku_title"],
                    event["quantity"],
                    event["revenue"],
                    event["commission"],
                    event["logistics"],
                    event["payout"],
                    event["sold_at"],
                    event["detected_at"],
                )
                for event in events
            ],
        )
        inserted = conn.total_changes - before
        conn.execute(
            """
            DELETE FROM sales_digest_queue
            WHERE telegram_id = ? AND shop_id = ? AND detected_at < ?
            """,
            (int(telegram_id), int(shop_id), cutoff),
        )
        conn.commit()
    return max(0, int(inserted))


def discard_sales_digest_events(
    telegram_id: int,
    shop_id: int,
    identity_keys: Iterable[str],
) -> int:
    values = sorted({str(value) for value in identity_keys if str(value)})
    if not values:
        return 0
    init_product_value_tables()
    deleted = 0
    with db.connect() as conn:
        for offset in range(0, len(values), 500):
            chunk = values[offset:offset + 500]
            placeholders = ",".join("?" for _ in chunk)
            cursor = conn.execute(
                f"""
                DELETE FROM sales_digest_queue
                WHERE telegram_id = ? AND shop_id = ?
                  AND identity_key IN ({placeholders})
                """,
                (int(telegram_id), int(shop_id), *chunk),
            )
            deleted += max(0, int(cursor.rowcount or 0))
        conn.commit()
    return deleted


def reset_sales_digest_schedule(
    telegram_id: int,
    shop_id: int,
    *,
    now: datetime | None = None,
    clear_queue: bool = False,
) -> None:
    init_product_value_tables()
    now_text = _dt_to_db(now or _utc_now()) or ""
    with db.connect() as conn:
        if clear_queue:
            conn.execute(
                "DELETE FROM sales_digest_queue WHERE telegram_id = ? AND shop_id = ?",
                (int(telegram_id), int(shop_id)),
            )
        conn.execute(
            """
            INSERT INTO sales_digest_state
                (telegram_id, shop_id, last_sent_at, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), int(shop_id), now_text, now_text),
        )
        conn.commit()


def get_sales_digest_last_sent(
    telegram_id: int,
    shop_id: int,
    *,
    now: datetime | None = None,
) -> datetime:
    init_product_value_tables()
    current = now or _utc_now()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT last_sent_at
            FROM sales_digest_state
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchone()
    parsed = _dt_from_db(row["last_sent_at"]) if row else None
    if parsed is not None:
        return parsed
    reset_sales_digest_schedule(telegram_id, shop_id, now=current)
    return current


def _sales_digest_summary_from_events(
    events: list[dict[str, Any]],
    *,
    shop_id: int,
    period_start: datetime,
    period_end: datetime,
) -> dict[str, Any]:
    order_ids = {
        str(event.get("order_id"))
        for event in events
        if str(event.get("order_id") or "") not in {"", "-", "—"}
    }
    products: dict[str, dict[str, Any]] = {}
    for event in events:
        title = str(event.get("product_title") or "—")
        key = " ".join(title.casefold().split())
        product = products.setdefault(
            key,
            {"title": title, "quantity": 0.0, "revenue": 0.0},
        )
        product["quantity"] = float(product["quantity"]) + float(event.get("quantity") or 0)
        product["revenue"] = float(product["revenue"]) + float(event.get("revenue") or 0)
    positions = len(events)
    revenue = sum(float(event.get("revenue") or 0) for event in events)
    orders = len(order_ids) or positions
    return {
        "shop_id": int(shop_id),
        "positions": positions,
        "orders": orders,
        "units": sum(float(event.get("quantity") or 0) for event in events),
        "revenue": revenue,
        "commission": sum(float(event.get("commission") or 0) for event in events),
        "logistics": sum(float(event.get("logistics") or 0) for event in events),
        "payout": sum(float(event.get("payout") or 0) for event in events),
        "average_check": revenue / max(1, orders),
        "product_count": len(products),
        "top_products": sorted(
            products.values(),
            key=lambda value: (float(value.get("revenue") or 0), float(value.get("quantity") or 0)),
            reverse=True,
        )[:5],
        "period_start": period_start,
        "period_end": period_end,
    }


def summarize_sales_digest_items(
    items: list[dict[str, Any]],
    *,
    shop_id: int,
    period_start: datetime,
    period_end: datetime,
) -> dict[str, Any]:
    events = [_sales_digest_event(item, detected_at=period_end) for item in items]
    return _sales_digest_summary_from_events(
        events,
        shop_id=shop_id,
        period_start=period_start,
        period_end=period_end,
    )


def load_sales_digest_summary(
    telegram_id: int,
    shop_id: int,
    *,
    period_start: datetime,
    period_end: datetime,
) -> dict[str, Any]:
    init_product_value_tables()
    params = (int(telegram_id), int(shop_id))
    with db.connect() as conn:
        totals = conn.execute(
            """
            SELECT
                COUNT(*) AS positions,
                COUNT(DISTINCT CASE
                    WHEN order_id IS NOT NULL AND order_id NOT IN ('', '-', '—')
                    THEN order_id END
                ) AS orders,
                COALESCE(SUM(quantity), 0) AS units,
                COALESCE(SUM(revenue), 0) AS revenue,
                COALESCE(SUM(commission), 0) AS commission,
                COALESCE(SUM(logistics), 0) AS logistics,
                COALESCE(SUM(payout), 0) AS payout,
                COUNT(DISTINCT COALESCE(product_title, ''))
                    AS product_count
            FROM sales_digest_queue
            WHERE telegram_id = ? AND shop_id = ?
            """,
            params,
        ).fetchone()
        top_rows = conn.execute(
            """
            SELECT
                COALESCE(NULLIF(product_title, ''), '—') AS title,
                COALESCE(SUM(quantity), 0) AS quantity,
                COALESCE(SUM(revenue), 0) AS revenue
            FROM sales_digest_queue
            WHERE telegram_id = ? AND shop_id = ?
            GROUP BY product_title
            ORDER BY revenue DESC, quantity DESC
            LIMIT 5
            """,
            params,
        ).fetchall()
    positions = int(totals["positions"] or 0) if totals else 0
    orders = int(totals["orders"] or 0) if totals else 0
    revenue = float(totals["revenue"] or 0) if totals else 0.0
    return {
        "shop_id": int(shop_id),
        "positions": positions,
        "orders": orders or positions,
        "units": float(totals["units"] or 0) if totals else 0.0,
        "revenue": revenue,
        "commission": float(totals["commission"] or 0) if totals else 0.0,
        "logistics": float(totals["logistics"] or 0) if totals else 0.0,
        "payout": float(totals["payout"] or 0) if totals else 0.0,
        "average_check": revenue / max(1, orders or positions),
        "product_count": int(totals["product_count"] or 0) if totals else 0,
        "top_products": [dict(row) for row in top_rows],
        "period_start": period_start,
        "period_end": period_end,
    }


def _sales_digest_period_text(start: datetime, end: datetime, lang: str) -> str:
    start_local = start.astimezone(UZT) if start.tzinfo else start.replace(tzinfo=UZT)
    end_local = end.astimezone(UZT) if end.tzinfo else end.replace(tzinfo=UZT)
    if start_local.date() == end_local.date():
        return f"{start_local:%d.%m.%Y}, {start_local:%H:%M}–{end_local:%H:%M}"
    return f"{start_local:%d.%m %H:%M}–{end_local:%d.%m %H:%M}"


def build_sales_digest_message(
    summary: dict[str, Any],
    *,
    lang: str = "ru",
    burst: bool = False,
) -> str:
    uz = normalize_lang(lang) == "uz"
    period = _sales_digest_period_text(
        summary.get("period_start") or _utc_now(),
        summary.get("period_end") or _utc_now(),
        lang,
    )
    positions = int(summary.get("positions") or 0)
    orders = int(summary.get("orders") or positions)
    units = float(summary.get("units") or 0)
    product_count = int(summary.get("product_count") or 0)
    top_products = list(summary.get("top_products") or [])
    if uz:
        lines = [
            "🔥 <b>Savdolar oqimi bo‘yicha hisobot</b>" if burst else "🕐 <b>Soatlik savdo hisoboti</b>",
            f"🏪 Do‘kon: <code>{int(summary.get('shop_id') or 0)}</code>",
            f"🕒 Davr: <b>{period}</b>",
            "",
            f"🧾 Buyurtmalar: <b>{orders}</b> | Pozitsiyalar: <b>{positions}</b>",
            f"📦 Sotildi: <b>{units:g} dona</b>",
            f"💵 Tushum: <b>{_format_money(float(summary.get('revenue') or 0))}</b>",
            f"🧮 O‘rtacha chek: <b>{_format_money(float(summary.get('average_check') or 0))}</b>",
            f"🏷 Komissiya: <b>{_format_money(float(summary.get('commission') or 0))}</b>",
            f"🚚 Logistika: <b>{_format_money(float(summary.get('logistics') or 0))}</b>",
            f"✅ To‘lovga: <b>{_format_money(float(summary.get('payout') or 0))}</b>",
        ]
        if top_products:
            lines.extend(["", "🏆 <b>Top tovarlar:</b>"])
            for index, product in enumerate(top_products, start=1):
                title = escape(_short_text(str(product.get("title") or "—"), 55))
                lines.append(
                    f"{index}. {title} — <b>{float(product.get('quantity') or 0):g} dona</b> · "
                    f"{_format_money(float(product.get('revenue') or 0))}"
                )
        if product_count > len(top_products):
            lines.append(f"Yana tovarlar: <b>{product_count - len(top_products)}</b>")
        return "\n".join(lines)

    lines = [
        "🔥 <b>Сводка по потоку продаж</b>" if burst else "🕐 <b>Продажи за час</b>",
        f"🏪 Магазин: <code>{int(summary.get('shop_id') or 0)}</code>",
        f"🕒 Период: <b>{period}</b>",
        "",
        f"🧾 Заказов: <b>{orders}</b> | Позиций: <b>{positions}</b>",
        f"📦 Продано: <b>{units:g} шт.</b>",
        f"💵 Выручка: <b>{_format_money(float(summary.get('revenue') or 0))}</b>",
        f"🧮 Средний чек: <b>{_format_money(float(summary.get('average_check') or 0))}</b>",
        f"🏷 Комиссия: <b>{_format_money(float(summary.get('commission') or 0))}</b>",
        f"🚚 Логистика: <b>{_format_money(float(summary.get('logistics') or 0))}</b>",
        f"✅ К выплате: <b>{_format_money(float(summary.get('payout') or 0))}</b>",
    ]
    if top_products:
        lines.extend(["", "🏆 <b>Топ товаров:</b>"])
        for index, product in enumerate(top_products, start=1):
            title = escape(_short_text(str(product.get("title") or "—"), 55))
            lines.append(
                f"{index}. {title} — <b>{float(product.get('quantity') or 0):g} шт.</b> · "
                f"{_format_money(float(product.get('revenue') or 0))}"
            )
    if product_count > len(top_products):
        lines.append(f"Ещё товаров: <b>{product_count - len(top_products)}</b>")
    return "\n".join(lines)


def mark_sales_digest_sent(
    telegram_id: int,
    shop_id: int,
    *,
    sent_at: datetime | None = None,
    clear_queue: bool = True,
) -> None:
    init_product_value_tables()
    now_text = _dt_to_db(sent_at or _utc_now()) or ""
    with db.connect() as conn:
        if clear_queue:
            conn.execute(
                "DELETE FROM sales_digest_queue WHERE telegram_id = ? AND shop_id = ?",
                (int(telegram_id), int(shop_id)),
            )
        conn.execute(
            """
            INSERT INTO sales_digest_state
                (telegram_id, shop_id, last_sent_at, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), int(shop_id), now_text, now_text),
        )
        conn.commit()


async def maybe_send_hourly_sales_digest(
    telegram_id: int,
    shop_id: int,
    *,
    now: datetime | None = None,
) -> bool:
    current = now or _utc_now()
    last_sent = get_sales_digest_last_sent(telegram_id, shop_id, now=current)
    if current - last_sent < timedelta(seconds=SALES_DIGEST_INTERVAL_SECONDS):
        return False
    summary = load_sales_digest_summary(
        telegram_id,
        shop_id,
        period_start=last_sent,
        period_end=current,
    )
    if int(summary.get("positions") or 0) <= 0:
        mark_sales_digest_sent(
            telegram_id,
            shop_id,
            sent_at=current,
            clear_queue=False,
        )
        return False
    try:
        await send_bot_message(
            telegram_id,
            build_sales_digest_message(
                summary,
                lang=get_user_language(telegram_id),
            ),
            reply_markup=main_menu_for_user(telegram_id),
        )
    except TelegramForbiddenError as error:
        mark_telegram_delivery_blocked(telegram_id, error)
        logging.warning(
            "Hourly sales digest paused user=%s shop=%s reason=bot_blocked",
            telegram_id,
            shop_id,
        )
        return False
    except Exception:
        logging.exception(
            "Hourly sales digest: delivery failed user=%s shop=%s events=%s",
            telegram_id,
            shop_id,
            summary.get("positions"),
        )
        return False
    mark_sales_digest_sent(telegram_id, shop_id, sent_at=current)
    logging.info(
        "Hourly sales digest sent user=%s shop=%s orders=%s positions=%s units=%s revenue=%s",
        telegram_id,
        shop_id,
        summary.get("orders"),
        summary.get("positions"),
        summary.get("units"),
        summary.get("revenue"),
    )
    return True


def reset_user_sales_digest_schedule(
    telegram_id: int,
    *,
    now: datetime | None = None,
    clear_queue: bool = False,
) -> None:
    """Reset the single hourly schedule shared by all of a user's shops."""
    init_product_value_tables()
    now_text = _dt_to_db(now or _utc_now()) or ""
    with db.connect() as conn:
        if clear_queue:
            conn.execute(
                "DELETE FROM sales_digest_queue WHERE telegram_id = ?",
                (int(telegram_id),),
            )
        conn.execute(
            """
            INSERT INTO sales_digest_user_state
                (telegram_id, last_sent_at, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(telegram_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), now_text, now_text),
        )
        conn.execute(
            """
            UPDATE sales_digest_state
            SET last_sent_at = ?, updated_at = ?
            WHERE telegram_id = ?
            """,
            (now_text, now_text, int(telegram_id)),
        )
        conn.commit()


def get_user_sales_digest_last_sent(
    telegram_id: int,
    *,
    now: datetime | None = None,
) -> datetime:
    """Get the shared multi-shop digest schedule without sending old events."""
    init_product_value_tables()
    current = now or _utc_now()
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT last_sent_at
            FROM sales_digest_user_state
            WHERE telegram_id = ?
            """,
            (int(telegram_id),),
        ).fetchone()
    parsed = _dt_from_db(row["last_sent_at"]) if row else None
    if parsed is not None:
        return parsed
    # On the first r13 cycle start the clock now. Pending rows stay queued and
    # will be included in the first normal hourly digest instead of flooding a
    # seller immediately after a deployment.
    reset_user_sales_digest_schedule(telegram_id, now=current)
    return current


def load_user_sales_digest_summaries(
    telegram_id: int,
    *,
    period_start: datetime,
    period_end: datetime,
) -> list[dict[str, Any]]:
    """Load pending hourly summaries grouped by shop for one Telegram user."""
    init_product_value_tables()
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT DISTINCT shop_id
            FROM sales_digest_queue
            WHERE telegram_id = ?
            ORDER BY shop_id
            """,
            (int(telegram_id),),
        ).fetchall()
    summaries = [
        load_sales_digest_summary(
            telegram_id,
            int(row["shop_id"]),
            period_start=period_start,
            period_end=period_end,
        )
        for row in rows
    ]
    return [summary for summary in summaries if int(summary.get("positions") or 0) > 0]


def build_multi_shop_sales_digest_message(
    summaries: list[dict[str, Any]],
    *,
    lang: str = "ru",
    watched_shop_count: int | None = None,
    shop_titles: dict[int, str] | None = None,
) -> str:
    """Build one phone-friendly hourly message for every monitored shop."""
    active = [summary for summary in summaries if int(summary.get("positions") or 0) > 0]
    if not active:
        return ""
    if len(active) == 1:
        return build_sales_digest_message(active[0], lang=lang)

    uz = normalize_lang(lang) == "uz"
    period_start = min(
        summary.get("period_start") or _utc_now()
        for summary in active
    )
    period_end = max(
        summary.get("period_end") or _utc_now()
        for summary in active
    )
    period = _sales_digest_period_text(period_start, period_end, lang)
    positions = sum(int(summary.get("positions") or 0) for summary in active)
    orders = sum(int(summary.get("orders") or 0) for summary in active)
    units = sum(float(summary.get("units") or 0) for summary in active)
    revenue = sum(float(summary.get("revenue") or 0) for summary in active)
    commission = sum(float(summary.get("commission") or 0) for summary in active)
    logistics = sum(float(summary.get("logistics") or 0) for summary in active)
    payout = sum(float(summary.get("payout") or 0) for summary in active)
    total_watched = max(len(active), int(watched_shop_count or 0))
    titles = shop_titles or {}

    if uz:
        lines = [
            "🕐 <b>Barcha do‘konlar bo‘yicha soatlik savdo</b>",
            f"🏪 Savdo bo‘lgan do‘konlar: <b>{len(active)}</b> / kuzatuvda: <b>{total_watched}</b>",
            f"🕒 Davr: <b>{period}</b>",
            "",
            f"🧾 Buyurtmalar: <b>{orders}</b> | Pozitsiyalar: <b>{positions}</b>",
            f"📦 Sotildi: <b>{units:g} dona</b>",
            f"💵 Jami tushum: <b>{_format_money(revenue)}</b>",
            f"🧮 O‘rtacha chek: <b>{_format_money(revenue / max(1, orders))}</b>",
            f"🏷 Komissiya: <b>{_format_money(commission)}</b>",
            f"🚚 Logistika: <b>{_format_money(logistics)}</b>",
            f"✅ Jami to‘lovga: <b>{_format_money(payout)}</b>",
            "",
            "🏪 <b>Do‘konlar bo‘yicha:</b>",
        ]
    else:
        lines = [
            "🕐 <b>Продажи за час по всем магазинам</b>",
            f"🏪 Магазинов с продажами: <b>{len(active)}</b> / отслеживается: <b>{total_watched}</b>",
            f"🕒 Период: <b>{period}</b>",
            "",
            f"🧾 Заказов: <b>{orders}</b> | Позиций: <b>{positions}</b>",
            f"📦 Продано: <b>{units:g} шт.</b>",
            f"💵 Общая выручка: <b>{_format_money(revenue)}</b>",
            f"🧮 Средний чек: <b>{_format_money(revenue / max(1, orders))}</b>",
            f"🏷 Комиссия: <b>{_format_money(commission)}</b>",
            f"🚚 Логистика: <b>{_format_money(logistics)}</b>",
            f"✅ Всего к выплате: <b>{_format_money(payout)}</b>",
            "",
            "🏪 <b>По магазинам:</b>",
        ]

    for summary in active[:20]:
        shop_id = int(summary.get("shop_id") or 0)
        title = _short_text(str(titles.get(shop_id) or "").strip(), 30)
        label = (
            f"<b>{escape(title)}</b> · <code>{shop_id}</code>"
            if title
            else f"<code>{shop_id}</code>"
        )
        if uz:
            lines.append(
                f"• {label} — <b>{int(summary.get('orders') or 0)}</b> buyurtma, "
                f"<b>{float(summary.get('units') or 0):g}</b> dona, "
                f"{_format_money(float(summary.get('revenue') or 0))}"
            )
        else:
            lines.append(
                f"• {label} — <b>{int(summary.get('orders') or 0)}</b> зак., "
                f"<b>{float(summary.get('units') or 0):g}</b> шт., "
                f"{_format_money(float(summary.get('revenue') or 0))}"
            )
    if len(active) > 20:
        remaining = len(active) - 20
        lines.append(
            f"Yana do‘konlar: <b>{remaining}</b>"
            if uz
            else f"Ещё магазинов: <b>{remaining}</b>"
        )
    return "\n".join(lines)


def mark_user_sales_digest_sent(
    telegram_id: int,
    *,
    sent_at: datetime | None = None,
    clear_queue: bool = True,
) -> None:
    """Atomically advance one user's digest and clear all included shops."""
    init_product_value_tables()
    current = sent_at or _utc_now()
    now_text = _dt_to_db(current) or ""
    shop_ids = connected_shop_ids_for_user(telegram_id)
    with db.connect() as conn:
        if clear_queue:
            conn.execute(
                "DELETE FROM sales_digest_queue WHERE telegram_id = ?",
                (int(telegram_id),),
            )
        conn.execute(
            """
            INSERT INTO sales_digest_user_state
                (telegram_id, last_sent_at, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(telegram_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), now_text, now_text),
        )
        conn.executemany(
            """
            INSERT INTO sales_digest_state
                (telegram_id, shop_id, last_sent_at, updated_at)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id) DO UPDATE SET
                last_sent_at = excluded.last_sent_at,
                updated_at = excluded.updated_at
            """,
            [
                (int(telegram_id), int(shop_id), now_text, now_text)
                for shop_id in shop_ids
            ],
        )
        conn.commit()


async def maybe_send_hourly_sales_digest_all_shops(
    telegram_id: int,
    *,
    now: datetime | None = None,
) -> bool:
    """Send at most one hourly sales message across all connected shops."""
    current = now or _utc_now()
    last_sent = get_user_sales_digest_last_sent(telegram_id, now=current)
    if current - last_sent < timedelta(seconds=SALES_DIGEST_INTERVAL_SECONDS):
        return False
    summaries = load_user_sales_digest_summaries(
        telegram_id,
        period_start=last_sent,
        period_end=current,
    )
    if not summaries:
        mark_user_sales_digest_sent(
            telegram_id,
            sent_at=current,
            clear_queue=False,
        )
        return False
    message = build_multi_shop_sales_digest_message(
        summaries,
        lang=get_user_language(telegram_id),
        watched_shop_count=len(connected_shop_ids_for_user(telegram_id)),
        shop_titles=connected_shop_titles_for_user(telegram_id),
    )
    try:
        await send_bot_message(
            telegram_id,
            message,
            reply_markup=main_menu_for_user(telegram_id),
        )
    except TelegramForbiddenError as error:
        mark_telegram_delivery_blocked(telegram_id, error)
        logging.warning(
            "Hourly multi-shop digest paused user=%s reason=bot_blocked",
            telegram_id,
        )
        return False
    except Exception:
        logging.exception(
            "Hourly multi-shop digest: delivery failed user=%s shops=%s events=%s",
            telegram_id,
            len(summaries),
            sum(int(summary.get("positions") or 0) for summary in summaries),
        )
        return False
    mark_user_sales_digest_sent(telegram_id, sent_at=current)
    logging.info(
        "Hourly multi-shop digest sent user=%s shops=%s orders=%s positions=%s revenue=%s",
        telegram_id,
        len(summaries),
        sum(int(summary.get("orders") or 0) for summary in summaries),
        sum(int(summary.get("positions") or 0) for summary in summaries),
        sum(float(summary.get("revenue") or 0) for summary in summaries),
    )
    return True


_sales_watch_initialized_scopes: set[tuple[int, int]] = set()
_sales_full_scan_at_by_group: dict[str, float] = {}


# Финальное переопределение. sales_watch_loop использует именно эту версию.


# --- Операционные уведомления: потери/брак и приёмка FBO ---
def _loss_watch_snapshot(rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    snapshot: dict[str, dict[str, Any]] = {}
    for row in rows:
        key = _loss_row_key(row)
        snapshot[key] = {
            "sku_key": key,
            "product_title": str(
                row.get("product_title")
                or "—"
            ),
            "sku_title": str(row.get("sku_full_title") or row.get("sku_title") or ""),
            "sku_id": str(row.get("sku_id") or row.get("seller_item_code") or ""),
            "barcode": str(row.get("barcode") or ""),
            "missing_qty": _loss_qty(row, "missing"),
            "defected_qty": _loss_qty(row, "defected"),
            "price": max(0.0, float(_num_from_value(row.get("price")) or 0)),
        }
    return snapshot


def calculate_loss_defect_changes(
    previous: dict[str, dict[str, Any]],
    current: dict[str, dict[str, Any]],
    *,
    notify_losses: bool,
    notify_defects: bool,
) -> list[dict[str, Any]]:
    changes: list[dict[str, Any]] = []
    for key, item in current.items():
        old = previous.get(key) or {}
        missing_delta = max(
            0,
            int(item.get("missing_qty") or 0) - int(old.get("missing_qty") or 0),
        )
        defected_delta = max(
            0,
            int(item.get("defected_qty") or 0) - int(old.get("defected_qty") or 0),
        )
        visible_missing = missing_delta if notify_losses else 0
        visible_defected = defected_delta if notify_defects else 0
        if visible_missing <= 0 and visible_defected <= 0:
            continue
        price = max(0.0, float(item.get("price") or 0))
        changes.append({
            **item,
            "sku_key": key,
            "missing_delta": visible_missing,
            "defected_delta": visible_defected,
            "estimated_value": price * (visible_missing + visible_defected),
        })
    changes.sort(
        key=lambda item: (
            -float(item.get("estimated_value") or 0),
            -(int(item.get("missing_delta") or 0) + int(item.get("defected_delta") or 0)),
            str(item.get("product_title") or ""),
        )
    )
    return changes


def build_loss_defect_notification(
    shop_id: int,
    changes: list[dict[str, Any]],
    *,
    lang: str = "ru",
) -> str:
    shown = changes[:15]
    total_missing = sum(int(item.get("missing_delta") or 0) for item in changes)
    total_defected = sum(int(item.get("defected_delta") or 0) for item in changes)
    total_value = sum(float(item.get("estimated_value") or 0) for item in changes)
    if normalize_lang(lang) == "uz":
        lines = [
            "🚨 <b>FBO omborida yangi yo‘qotish yoki yaroqsiz tovar</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            f"🧭 Yangi yo‘qotish: <b>+{total_missing} dona</b>",
            f"🧪 Yangi yaroqsiz: <b>+{total_defected} dona</b>",
        ]
        if total_value > 0:
            lines.append(f"💰 Sotuv narxi bo‘yicha baho: <b>{_format_money(total_value)}</b>")
        for index, item in enumerate(shown, start=1):
            product_raw = str(item.get("product_title") or "—")
            sku = _distinct_sku_for_display(
                product_raw,
                item.get("sku_id") or item.get("barcode") or item.get("sku_title"),
            )
            lines.extend([
                "",
                f"{index}. <b>{escape(_short_text(product_raw, 70))}</b>",
            ])
            if sku:
                lines.append(f"SKU: <code>{escape(_short_text(sku, 80))}</code>")
            if int(item.get("missing_delta") or 0) > 0:
                lines.append(
                    f"🧭 Yo‘qotildi: <b>+{int(item['missing_delta'])}</b> "
                    f"(jami {int(item.get('missing_qty') or 0)})"
                )
            if int(item.get("defected_delta") or 0) > 0:
                lines.append(
                    f"🧪 Yaroqsiz: <b>+{int(item['defected_delta'])}</b> "
                    f"(jami {int(item.get('defected_qty') or 0)})"
                )
        if len(changes) > len(shown):
            lines.extend(["", f"Yana o‘zgarishlar: <b>{len(changes) - len(shown)}</b>"])
        lines.extend(
            ["", "Barcha yo‘qotishlar: <b>📦 Ombor → 🧭 Yo‘qolganlar</b>"]
        )
        return "\n".join(lines)

    lines = [
        "🚨 <b>Новые потери или брак на складе FBO</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        f"🧭 Новые потери: <b>+{total_missing} шт.</b>",
        f"🧪 Новый брак: <b>+{total_defected} шт.</b>",
    ]
    if total_value > 0:
        lines.append(f"💰 Оценка по цене продажи: <b>{_format_money(total_value)}</b>")
    for index, item in enumerate(shown, start=1):
        product_raw = str(item.get("product_title") or "—")
        sku = _distinct_sku_for_display(
            product_raw,
            item.get("sku_id") or item.get("barcode") or item.get("sku_title"),
        )
        lines.extend([
            "",
            f"{index}. <b>{escape(_short_text(product_raw, 70))}</b>",
        ])
        if sku:
            lines.append(f"SKU: <code>{escape(_short_text(sku, 80))}</code>")
        if int(item.get("missing_delta") or 0) > 0:
            lines.append(
                f"🧭 Потеряно: <b>+{int(item['missing_delta'])}</b> "
                f"(всего {int(item.get('missing_qty') or 0)})"
            )
        if int(item.get("defected_delta") or 0) > 0:
            lines.append(
                f"🧪 Брак: <b>+{int(item['defected_delta'])}</b> "
                f"(всего {int(item.get('defected_qty') or 0)})"
            )
    if len(changes) > len(shown):
        lines.extend(["", f"Ещё изменений: <b>{len(changes) - len(shown)}</b>"])
    lines.extend(["", "Все потери: <b>📦 Склад → 🧭 Потерянные</b>"])
    return "\n".join(lines)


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
    return "hash:" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:20]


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


def _fbo_invoice_quantities(invoice: dict[str, Any]) -> tuple[float, float, bool]:
    planned_value, _ = _fbo_first_value(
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
            if not accepted_known and planned_known and explicit_rejected > 0:
                accepted = max(0.0, planned - explicit_rejected)
                accepted_known = True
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
    invoice_planned, invoice_accepted, invoice_accepted_known = _fbo_invoice_quantities(invoice)
    product_planned = sum(float(item.get("planned_qty") or 0) for item in items)
    known_items = [item for item in items if item.get("accepted_known")]
    product_accepted = sum(float(item.get("accepted_qty") or 0) for item in known_items)
    product_not_accepted = sum(float(item.get("not_accepted_qty") or 0) for item in items)
    product_explicit_problem = sum(float(item.get("explicit_problem_qty") or 0) for item in items)
    product_defected = sum(float(item.get("defected_qty") or 0) for item in items)

    invoice_problem_value, _ = _fbo_first_value(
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
    # different moments.  Accepted quantity is monotonic, therefore the most
    # complete observed value must win instead of letting a stale list-level 0
    # overwrite `quantityAccepted=100` from product details.
    planned = max(invoice_planned, product_planned)
    accepted_known = invoice_accepted_known or bool(known_items)
    accepted = max(
        invoice_accepted if invoice_accepted_known else 0.0,
        product_accepted if known_items else 0.0,
    )
    if planned > 0:
        accepted = min(planned, accepted)
    difference = max(0.0, planned - accepted) if accepted_known else 0.0
    # A stale per-SKU zero is not explicit evidence of a rejected/defective
    # item.  Only documented problem counters may override a newer accepted
    # total.  The aggregate difference is still reported when it is non-zero.
    not_accepted = max(difference, product_explicit_problem, invoice_problem)
    zero_without_evidence = bool(
        planned > 0
        and accepted_known
        and accepted <= 0
        and invoice_problem <= 0
        and product_explicit_problem <= 0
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
    details_complete = not_accepted <= 0 or bool(problem_items)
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
        if zero_without_evidence
        else "discrepancy"
        if not_accepted > 0
        else "success"
        if planned > 0 and accepted_known
        else "unknown"
    )
    acceptance_rate = (accepted / planned * 100.0) if planned > 0 else 0.0
    return {
        "shop_id": int(shop_id),
        "invoice_id": str(_invoice_id(invoice) or ""),
        "invoice_number": _invoice_number(invoice),
        "status": _invoice_status(invoice),
        "accepted_date": _date_text_any(
            _value_by_path(invoice, "dateAccepted", "acceptedAt", "acceptanceDate")
        ),
        "planned_qty": planned,
        "accepted_qty": accepted,
        "not_accepted_qty": not_accepted,
        "defected_qty": product_defected if product_defected > 0 else invoice_problem,
        "positions": len(items),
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
    accepted = _fmt_qty(summary.get("accepted_qty"))
    rejected = _fmt_qty(summary.get("not_accepted_qty"))
    positions = int(summary.get("positions") or 0)
    accepted_date = escape(str(summary.get("accepted_date") or "—"))
    rate = float(summary.get("acceptance_rate") or 0)
    positions_uz = (
        f"📦 SKU pozitsiyalari: <b>{positions}</b>\n"
        if positions > 0
        else "📦 Tarkib: <b>Uzum API tafsilot bermadi</b>\n"
    )
    positions_ru = (
        f"📦 SKU-позиций: <b>{positions}</b>\n"
        if positions > 0
        else "📦 Состав: <b>Uzum API не передал детализацию</b>\n"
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
            f"📊 Qabul darajasi: <b>{rate:.1f}%</b>\n"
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
            f"📊 Qabul darajasi: <b>{rate:.1f}%</b>\n\n"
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
            f"📊 Приёмка: <b>{rate:.1f}%</b>\n"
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
            f"📊 Приёмка: <b>{rate:.1f}%</b>\n\n"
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
        app_dir=Path(__file__).resolve().parent,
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
            Paragraph(_fmt_qty(summary.get("accepted_qty")), cell_center),
            Paragraph(_fmt_qty(summary.get("not_accepted_qty")), cell_center),
            Paragraph(f"{float(summary.get('acceptance_rate') or 0):.1f}%", cell_center),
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
            Paragraph(_fmt_qty(item.get("accepted_qty")), cell_center),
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


async def check_loss_defect_once() -> None:
    watcher_name = "Loss/defect watcher"
    for group in connected_watch_groups("notify_losses", "notify_defects"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        try:
            token = cipher.decrypt(group["uzum_token_encrypted"])
            client = _uzum_client_for_group(token, group)
            rows, unavailable_filters = await _load_all_time_loss_rows(
                client,
                shop_id,
                force_refresh=True,
            )
            current = _loss_watch_snapshot(rows)
            scan_status = _loss_report_scan_status(client, shop_id)
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        missing_available = bool(scan_status.get("missing_data_available"))
        defected_available = bool(scan_status.get("defected_data_available"))
        truncated = bool(scan_status.get("truncated_filters"))
        if not missing_available and not defected_available:
            logging.warning(
                "Loss/defect watcher skipped shop=%s: quantity fields unavailable",
                shop_id,
            )
            continue

        for telegram_id in telegram_ids:
            previous = load_product_loss_snapshot(telegram_id, shop_id)
            effective_current = preserve_unavailable_quantities(
                previous,
                current,
                missing_available=missing_available,
                defected_available=defected_available,
            )
            loss_initialized = operational_watcher_initialized(
                telegram_id, shop_id, "loss_quantity_v2"
            )
            defect_initialized = operational_watcher_initialized(
                telegram_id, shop_id, "defect_quantity_v2"
            )

            all_changes = calculate_loss_defect_changes(
                previous,
                effective_current,
                notify_losses=missing_available and loss_initialized,
                notify_defects=defected_available and defect_initialized,
            )
            changes = calculate_loss_defect_changes(
                previous,
                effective_current,
                notify_losses=(missing_available and loss_initialized and product_setting_enabled(telegram_id, "notify_losses")),
                notify_defects=(defected_available and defect_initialized and product_setting_enabled(telegram_id, "notify_defects")),
            )
            delivered = not changes
            if changes:
                try:
                    await send_bot_message(
                        telegram_id,
                        build_loss_defect_notification(
                            shop_id,
                            changes,
                            lang=get_user_language(telegram_id),
                        ),
                        reply_markup=main_menu_for_user(telegram_id),
                    )
                    delivered = True
                    logging.info(
                        "Loss/defect notification sent user=%s shop=%s changes=%s",
                        telegram_id,
                        shop_id,
                        len(changes),
                    )
                    await asyncio.sleep(0.15)
                except TelegramForbiddenError:
                    logging.info(
                        "Loss/defect watcher delivery paused user=%s shop=%s reason=bot_blocked",
                        telegram_id,
                        shop_id,
                    )
                except Exception:
                    logging.exception(
                        "Loss/defect watcher: delivery failed user=%s shop=%s",
                        telegram_id,
                        shop_id,
                    )
            if delivered:
                if all_changes:
                    try:
                        record_loss_defect_events(
                            telegram_id,
                            shop_id,
                            all_changes,
                        )
                    except Exception:
                        logging.exception(
                            "Loss/defect watcher: event history failed user=%s shop=%s",
                            telegram_id,
                            shop_id,
                        )
                save_product_loss_snapshot(
                    telegram_id,
                    shop_id,
                    effective_current,
                    reset_absent=(not unavailable_filters and not truncated and missing_available and defected_available),
                )
                if missing_available and not loss_initialized:
                    mark_operational_watcher_initialized(
                        telegram_id, shop_id, "loss_quantity_v2"
                    )
                if defected_available and not defect_initialized:
                    mark_operational_watcher_initialized(
                        telegram_id, shop_id, "defect_quantity_v2"
                    )
        await asyncio.sleep(0.5)


async def loss_defect_watch_loop() -> None:
    await asyncio.sleep(85)
    logging.info(
        "Loss/defect watcher started. Interval: %s seconds",
        LOSS_DEFECT_CHECK_INTERVAL_SECONDS,
    )
    while True:
        try:
            await check_loss_defect_once()
        except Exception:
            logging.exception("Loss/defect watcher loop error")
        await asyncio.sleep(max(300, LOSS_DEFECT_CHECK_INTERVAL_SECONDS))


_fbo_full_scan_at_by_group: dict[str, float] = {}


async def check_fbo_acceptance_once() -> None:
    watcher_name = "FBO acceptance watcher"
    for group in connected_watch_groups("notify_fbo_acceptance"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        watch_key = _watch_group_key(group)
        baseline_required = any(
            not operational_watcher_initialized(user_id, shop_id, "fbo_acceptance")
            for user_id in telegram_ids
        )
        last_full_scan = _fbo_full_scan_at_by_group.get(watch_key)
        full_scan = (
            baseline_required
            or last_full_scan is None
            or time.monotonic() - last_full_scan >= FBO_ACCEPTANCE_FULL_SCAN_INTERVAL_SECONDS
        )
        invoice_pages = (
            FBO_ACCEPTANCE_INVOICE_PAGES
            if full_scan
            else FBO_ACCEPTANCE_FAST_PAGES
        )
        try:
            token = cipher.decrypt(group["uzum_token_encrypted"])
            client = _uzum_client_for_group(token, group)
            invoices, _ = await _load_fbo_invoices(
                client,
                shop_id,
                max_pages=invoice_pages,
                page_size=20,
            )
            _watcher_access_resume(watcher_name, group)
            if full_scan:
                _fbo_full_scan_at_by_group[watch_key] = time.monotonic()
                logging.info(
                    "FBO acceptance full reconciliation completed shop=%s invoices=%s "
                    "next_full_in=%ss",
                    shop_id,
                    len(invoices),
                    FBO_ACCEPTANCE_FULL_SCAN_INTERVAL_SECONDS,
                )
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        known_invoice_keys = {
            _fbo_invoice_watch_key(invoice)
            for invoice in invoices
        }
        restored_pending_invoices = 0
        for telegram_id in telegram_ids:
            for pending_state in list_due_fbo_acceptance_totals(
                telegram_id,
                shop_id,
            ):
                invoice_key = str(pending_state.get("invoice_key") or "")
                if not invoice_key or invoice_key in known_invoice_keys:
                    continue
                restored_invoice = _fbo_invoice_from_watch_state(pending_state)
                if restored_invoice is None:
                    continue
                invoices.append(restored_invoice)
                known_invoice_keys.add(invoice_key)
                restored_pending_invoices += 1
        if restored_pending_invoices:
            logging.info(
                "FBO acceptance pending invoices restored for targeted recheck "
                "shop=%s invoices=%s",
                shop_id,
                restored_pending_invoices,
            )

        products_cache: dict[str, list[dict[str, Any]]] = {}
        products_error: set[str] = set()
        products_retry_later: set[str] = set()
        group_access_failed = False
        pending_totals_invoice_keys: set[str] = set()
        rechecked_totals_invoice_keys: set[str] = set()
        pending_totals_notices = 0
        for telegram_id in telegram_ids:
            initialized = operational_watcher_initialized(
                telegram_id,
                shop_id,
                "fbo_acceptance",
            )
            if not initialized:
                for invoice in invoices:
                    invoice_key = _fbo_invoice_watch_key(invoice)
                    planned, accepted, _ = _fbo_invoice_quantities(invoice)
                    terminal = fbo_invoice_acceptance_is_terminal(invoice)
                    save_fbo_acceptance_watch_state(
                        telegram_id,
                        shop_id,
                        invoice_key,
                        invoice_id=_invoice_id(invoice),
                        invoice_number=_invoice_number(invoice),
                        status=_invoice_status(invoice),
                        planned_qty=planned,
                        accepted_qty=accepted,
                        terminal=terminal,
                        baseline_notified=terminal,
                    )
                mark_operational_watcher_initialized(
                    telegram_id,
                    shop_id,
                    "fbo_acceptance",
                )
                logging.info(
                    "FBO acceptance watcher initialized user=%s shop=%s invoices=%s",
                    telegram_id,
                    shop_id,
                    len(invoices),
                )
                continue

            for invoice in invoices:
                invoice_key = _fbo_invoice_watch_key(invoice)
                previous = get_fbo_acceptance_watch_state(
                    telegram_id,
                    shop_id,
                    invoice_key,
                )
                terminal = fbo_invoice_acceptance_is_terminal(invoice)
                planned, accepted, _ = _fbo_invoice_quantities(invoice)
                save_fbo_acceptance_watch_state(
                    telegram_id,
                    shop_id,
                    invoice_key,
                    invoice_id=_invoice_id(invoice),
                    invoice_number=_invoice_number(invoice),
                    status=_invoice_status(invoice),
                    planned_qty=planned,
                    accepted_qty=accepted,
                    terminal=terminal,
                )
                state = get_fbo_acceptance_watch_state(
                    telegram_id,
                    shop_id,
                    invoice_key,
                ) or {}
                if not terminal or state.get("notified_at"):
                    continue
                if previous and previous.get("notified_at"):
                    continue

                list_summary = summarize_fbo_acceptance(
                    invoice,
                    [],
                    shop_id=shop_id,
                )
                totals_recheck_due = fbo_acceptance_totals_recheck_due(state)
                if (
                    state.get("pending_notified_at")
                    and not totals_recheck_due
                    and list_summary.get("outcome") == "unknown"
                ):
                    # The client already knows that Uzum has not published the
                    # totals yet.  Keep the fast watcher quiet and avoid
                    # reloading the same invoice products until the durable
                    # hourly recheck is due.  If the invoice-list endpoint
                    # becomes conclusive earlier, process it immediately.
                    continue
                if state.get("pending_notified_at") and totals_recheck_due:
                    rechecked_totals_invoice_keys.add(invoice_key)

                if invoice_key not in products_cache and invoice_key not in products_error:
                    invoice_id = _invoice_id(invoice)
                    try:
                        numeric_invoice_id = int(str(invoice_id).strip())
                        raw_products = await _request_fbo_invoice_products(
                            client,
                            shop_id,
                            numeric_invoice_id,
                        )
                        products_cache[invoice_key] = [
                            item
                            for item in _extract_list_any(raw_products)
                            if isinstance(item, dict)
                        ]
                    except Exception as error:
                        products_error.add(invoice_key)
                        products_cache[invoice_key] = []
                        if _uzum_access_error_kind(error):
                            products_retry_later.add(invoice_key)
                            _fbo_full_scan_at_by_group.pop(watch_key, None)
                            await _handle_watcher_api_failure(
                                watcher_name,
                                group,
                                error,
                            )
                            group_access_failed = True
                            break
                        if _is_uzum_rate_limit_error(error):
                            products_retry_later.add(invoice_key)
                            _fbo_full_scan_at_by_group.pop(watch_key, None)
                            _log_watcher_api_failure(
                                f"FBO acceptance products invoice={invoice_id}",
                                error,
                                shop_id=shop_id,
                                telegram_ids=telegram_ids,
                            )
                            # Не помечаем накладную обработанной: детали будут
                            # повторно загружены на следующем цикле.
                            continue
                        products_retry_later.add(invoice_key)
                        logging.exception(
                            "FBO acceptance watcher: products failed shop=%s invoice=%s",
                            shop_id,
                            invoice_id,
                        )

                if invoice_key in products_retry_later:
                    continue

                summary = summarize_fbo_acceptance(
                    invoice,
                    products_cache.get(invoice_key, []),
                    shop_id=shop_id,
                )
                if summary.get("outcome") == "unknown":
                    pending_totals_invoice_keys.add(invoice_key)
                    if state.get("pending_notified_at"):
                        schedule_fbo_acceptance_totals_recheck(
                            telegram_id,
                            shop_id,
                            invoice_key,
                            notice_delivered=False,
                        )
                        continue

                    lang = get_user_language(telegram_id)
                    try:
                        await send_bot_message(
                            telegram_id,
                            build_fbo_acceptance_notification(summary, lang=lang),
                            reply_markup=main_menu_for_user(telegram_id),
                        )
                        schedule_fbo_acceptance_totals_recheck(
                            telegram_id,
                            shop_id,
                            invoice_key,
                            notice_delivered=True,
                        )
                        pending_totals_notices += 1
                        await asyncio.sleep(0.2)
                    except TelegramForbiddenError:
                        logging.info(
                            "FBO acceptance delivery paused user=%s shop=%s invoice=%s reason=bot_blocked",
                            telegram_id,
                            shop_id,
                            _invoice_id(invoice),
                        )
                    except Exception:
                        logging.exception(
                            "FBO acceptance pending-totals delivery failed user=%s shop=%s invoice=%s",
                            telegram_id,
                            shop_id,
                            _invoice_id(invoice),
                        )
                    continue

                summary["reconciled_after_pending"] = bool(
                    state.get("pending_notified_at")
                )
                lang = get_user_language(telegram_id)
                text = build_fbo_acceptance_notification(summary, lang=lang)
                pdf_path: Path | None = None
                try:
                    if summary.get("outcome") == "discrepancy":
                        try:
                            pdf_path = await asyncio.to_thread(build_fbo_acceptance_pdf, summary, lang=lang)
                            validate_pdf_file(pdf_path)
                            safe_invoice = "".join(
                                char if char.isalnum() else "_"
                                for char in str(summary.get("invoice_number") or summary.get("invoice_id") or "invoice")
                            )[:40]
                            await send_bot_document(
                                telegram_id,
                                FSInputFile(
                                    str(pdf_path),
                                    filename=f"fbo_acceptance_{safe_invoice or 'invoice'}.pdf",
                                ),
                                caption=text,
                                reply_markup=main_menu_for_user(telegram_id),
                            )
                        except TelegramForbiddenError:
                            raise
                        except Exception:
                            logging.exception(
                                "FBO acceptance PDF failed; sending text fallback user=%s shop=%s invoice=%s",
                                telegram_id,
                                shop_id,
                                _invoice_id(invoice),
                            )
                            fallback_note = (
                                "\n\n⚠️ PDF yaratilmadi, lekin tafovut saqlandi va tekshirish talab etiladi."
                                if normalize_lang(lang) == "uz"
                                else "\n\n⚠️ PDF не сформирован, но расхождение сохранено и требует проверки."
                            )
                            await send_bot_message(
                                telegram_id,
                                text + fallback_note,
                                reply_markup=main_menu_for_user(telegram_id),
                            )
                    else:
                        await send_bot_message(
                            telegram_id,
                            text,
                            reply_markup=main_menu_for_user(telegram_id),
                        )
                    mark_fbo_acceptance_notified(
                        telegram_id,
                        shop_id,
                        invoice_key,
                    )
                    logging.info(
                        "FBO acceptance notification sent user=%s shop=%s invoice=%s outcome=%s",
                        telegram_id,
                        shop_id,
                        _invoice_id(invoice),
                        summary.get("outcome"),
                    )
                    await asyncio.sleep(0.2)
                except TelegramForbiddenError:
                    logging.info(
                        "FBO acceptance delivery paused user=%s shop=%s invoice=%s reason=bot_blocked",
                        telegram_id,
                        shop_id,
                        _invoice_id(invoice),
                    )
                except Exception:
                    logging.exception(
                        "FBO acceptance watcher: delivery failed user=%s shop=%s invoice=%s",
                        telegram_id,
                        shop_id,
                        _invoice_id(invoice),
                    )
                finally:
                    if pdf_path is not None:
                        try:
                            pdf_path.unlink(missing_ok=True)
                        except OSError:
                            pass
            if group_access_failed:
                break
        if group_access_failed:
            continue
        if pending_totals_invoice_keys:
            logging.info(
                "FBO acceptance totals pending shop=%s invoices=%s "
                "new_notices=%s rechecked=%s next_recheck_in=%ss",
                shop_id,
                len(pending_totals_invoice_keys),
                pending_totals_notices,
                len(rechecked_totals_invoice_keys),
                FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS,
            )
        await asyncio.sleep(0.5)


async def fbo_acceptance_watch_loop() -> None:
    await asyncio.sleep(110)
    logging.info(
        "FBO acceptance watcher started. Interval: %s seconds",
        FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS,
    )
    while True:
        try:
            await check_fbo_acceptance_once()
        except Exception:
            logging.exception("FBO acceptance watcher loop error")
        await asyncio.sleep(max(300, FBO_ACCEPTANCE_CHECK_INTERVAL_SECONDS))


# --- Deadline reminders for FBO supplies and marketplace returns ---
def _logistics_status_code(value: Any) -> str:
    return "_".join(
        _status_text_any(value).strip().upper().replace("-", " ").split()
    )


def _logistics_is_terminal(value: Any) -> bool:
    status = _logistics_status_code(value)
    return any(
        marker in status
        for marker in (
            "CANCEL",
            "CLOSED",
            "COMPLETED",
            "FINISHED",
            "REJECTED",
            "DECLINED",
            "ACCEPTED",
        )
    )


def _logistics_location(item: dict[str, Any]) -> str:
    value = _value_by_path(
        item,
        "warehouse.name",
        "warehouseName",
        "logisticWarehouse.name",
        "logisticWarehouseName",
        "stock.name",
        "stockName",
    )
    return str(value or "—")


def _invoice_slot(item: dict[str, Any]) -> tuple[datetime | None, datetime | None]:
    return (
        parse_api_datetime(
            _value_by_path(item, "timeSlotReservation.timeFrom", "timeFrom")
        ),
        parse_api_datetime(
            _value_by_path(item, "timeSlotReservation.timeTo", "timeTo")
        ),
    )


def _return_id(item: dict[str, Any]) -> str:
    return str(_value_by_path(item, "id", "returnId", "return.id") or "").strip()


def _return_number(item: dict[str, Any]) -> str:
    return str(
        _value_by_path(
            item,
            "returnNumber",
            "number",
            "return.number",
            "deliveryCertificate",
        )
        or _return_id(item)
        or "—"
    )


def _return_status(item: dict[str, Any]) -> str:
    return _status_text_any(
        _value_by_path(item, "returnStatus", "status", "state", "returnStatus.value")
    )


def _return_paid_storage(item: dict[str, Any]) -> tuple[datetime | None, str]:
    start_at = parse_api_datetime(
        _value_by_path(
            item,
            "paidStorage.startDate",
            "paidStorage.dateFrom",
            "paidStorageStartDate",
            "storageStartDate",
        )
    )
    status = _status_text_any(
        _value_by_path(
            item,
            "paidStorage.status",
            "paidStorageStatus",
            "storageStatus",
        )
    )
    return start_at, status


def _return_pickup_slot(item: dict[str, Any]) -> tuple[datetime | None, datetime | None]:
    return (
        parse_api_datetime(
            _value_by_path(item, "timeSlotReservation.timeFrom", "timeFrom")
        ),
        parse_api_datetime(
            _value_by_path(item, "timeSlotReservation.timeTo", "timeTo")
        ),
    )


def _logistics_interval_text(start_at: datetime | None, end_at: datetime | None) -> str:
    if start_at is None:
        return "—"
    start_text = _fmt_dt(start_at)
    if end_at is None:
        return start_text
    if start_at.date() == end_at.date():
        return f"{start_text}–{end_at.astimezone(UZT).strftime('%H:%M')}"
    return f"{start_text}–{_fmt_dt(end_at)}"


def build_supply_reminder_message(
    invoice: dict[str, Any],
    *,
    shop_id: int,
    bucket: str,
    lang: str,
) -> str:
    start_at, end_at = _invoice_slot(invoice)
    number = escape(_short_text(_invoice_number(invoice), 80))
    location = escape(_short_text(_logistics_location(invoice), 90))
    slot = escape(_logistics_interval_text(start_at, end_at))
    status = escape(_short_text(_invoice_status(invoice), 60))
    if normalize_lang(lang) == "uz":
        urgency = "3 soatdan kam qoldi" if bucket == "3h" else "24 soatdan kam qoldi"
        return (
            f"⏰ <b>Yetkazish vaqti — {urgency}</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"📄 Yuk xati: <b>{number}</b>\n"
            f"🏬 Ombor: {location}\n"
            f"🕒 Vaqt: <b>{slot}</b>\n"
            f"📌 Holat: {status}\n\n"
            "Uzum Seller’da yuk tayyorligini va belgilangan vaqtni tekshiring."
        )
    urgency = "осталось не более 3 часов" if bucket == "3h" else "осталось не более 24 часов"
    return (
        f"⏰ <b>Срок поставки — {urgency}</b>\n\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"📄 Накладная: <b>{number}</b>\n"
        f"🏬 Склад: {location}\n"
        f"🕒 Слот: <b>{slot}</b>\n"
        f"📌 Статус: {status}\n\n"
        "Проверьте готовность груза и назначенный слот в Uzum Seller."
    )


def build_return_pickup_reminder_message(
    item: dict[str, Any],
    *,
    shop_id: int,
    bucket: str,
    lang: str,
) -> str:
    start_at, storage_status = _return_paid_storage(item)
    pickup_from, pickup_to = _return_pickup_slot(item)
    number = escape(_short_text(_return_number(item), 80))
    location = escape(_short_text(_logistics_location(item), 90))
    start_text = escape(_fmt_dt(start_at))
    pickup_text = escape(_logistics_interval_text(pickup_from, pickup_to))
    status = escape(_short_text(_return_status(item), 60))
    storage_status_text = escape(_short_text(storage_status, 60))
    if normalize_lang(lang) == "uz":
        urgency = {
            "3d": "3 kun qoldi",
            "2d": "2 kun qoldi",
            "1d": "1 kun qoldi",
            "active": "pullik saqlash boshlandi",
        }.get(bucket, "muddat yaqin")
        lines = [
            f"↩️ <b>Qaytarmani olib ketish — {urgency}</b>",
            "",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            f"📄 Qaytarma: <b>{number}</b>",
            f"🏬 Ombor: {location}",
            f"💳 Pullik saqlash boshlanishi: <b>{start_text}</b>",
            f"📌 Holat: {status} / {storage_status_text}",
        ]
        if pickup_from is not None:
            lines.append(f"🕒 Olib ketish vaqti: <b>{pickup_text}</b>")
        lines.extend(["", "Qo‘shimcha saqlash xarajati bo‘lmasligi uchun Uzum Seller’da qaytarmani tekshiring."])
        return "\n".join(lines)
    urgency = {
        "3d": "осталось 3 дня",
        "2d": "осталось 2 дня",
        "1d": "остался 1 день",
        "active": "платное хранение началось",
    }.get(bucket, "срок приближается")
    lines = [
        f"↩️ <b>Заберите возврат — {urgency}</b>",
        "",
        f"🏪 Магазин: <code>{shop_id}</code>",
        f"📄 Возврат: <b>{number}</b>",
        f"🏬 Склад: {location}",
        f"💳 Начало платного хранения: <b>{start_text}</b>",
        f"📌 Статус: {status} / {storage_status_text}",
    ]
    if pickup_from is not None:
        lines.append(f"🕒 Слот получения: <b>{pickup_text}</b>")
    lines.extend(["", "Проверьте возврат в Uzum Seller, чтобы избежать лишних расходов на хранение."])
    return "\n".join(lines)


async def _load_return_invoices(
    client: UzumClient,
    shop_id: int,
    *,
    max_pages: int,
    page_size: int = 20,
) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    for page in range(max(1, int(max_pages))):
        data = await client.get_returns(shop_id, page=page, size=page_size)
        items = [row for row in _extract_list_any(data) if isinstance(row, dict)]
        if not items:
            break
        for item in items:
            identity = _return_id(item) or hashlib.sha256(
                json.dumps(item, ensure_ascii=False, sort_keys=True, default=str).encode("utf-8")
            ).hexdigest()[:24]
            if identity not in seen:
                seen.add(identity)
                rows.append(item)
        if len(items) < page_size:
            break
    return rows


async def check_logistics_reminders_once() -> None:
    now = _utc_now()
    watcher_name = "Logistics reminder watcher"
    for group in connected_watch_groups(
        "notify_supply_reminders",
        "notify_return_pickup",
    ):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        supply_users = [
            user_id
            for user_id in telegram_ids
            if product_setting_enabled(user_id, "notify_supply_reminders")
        ]
        return_users = [
            user_id
            for user_id in telegram_ids
            if product_setting_enabled(user_id, "notify_return_pickup")
        ]
        try:
            token = cipher.decrypt(group["uzum_token_encrypted"])
            client = _uzum_client_for_group(token, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        invoices: list[dict[str, Any]] = []
        returns: list[dict[str, Any]] = []
        if supply_users:
            try:
                invoices, _ = await _load_fbo_invoices(
                    client,
                    shop_id,
                    max_pages=LOGISTICS_REMINDER_INVOICE_PAGES,
                    page_size=20,
                )
                _watcher_access_resume(watcher_name, group)
            except Exception as error:
                await _handle_watcher_api_failure(watcher_name, group, error)
                if (
                    _uzum_access_error_kind(error)
                    or _is_uzum_rate_limit_error(error)
                ):
                    continue
        if return_users:
            try:
                returns = await _load_return_invoices(
                    client,
                    shop_id,
                    max_pages=LOGISTICS_REMINDER_RETURN_PAGES,
                )
                _watcher_access_resume(watcher_name, group)
            except Exception as error:
                await _handle_watcher_api_failure(watcher_name, group, error)
                if (
                    _uzum_access_error_kind(error)
                    or _is_uzum_rate_limit_error(error)
                ):
                    continue

        for invoice in invoices:
            if _logistics_is_terminal(_invoice_status(invoice)):
                continue
            start_at, _ = _invoice_slot(invoice)
            bucket = supply_reminder_bucket(start_at, now)
            if bucket is None:
                continue
            invoice_id = str(_invoice_id(invoice) or _invoice_number(invoice)).strip()
            slot_key = start_at.isoformat() if start_at else "unknown"
            for telegram_id in supply_users:
                _enqueue_notification(
                    "supply_reminder",
                    telegram_id,
                    shop_id,
                    f"invoice:{invoice_id}:slot:{slot_key}:{bucket}",
                    {
                        "text": build_supply_reminder_message(
                            invoice,
                            shop_id=shop_id,
                            bucket=bucket,
                            lang=get_user_language(telegram_id),
                        )
                    },
                )

        for item in returns:
            if _logistics_is_terminal(_return_status(item)):
                continue
            start_at, storage_status = _return_paid_storage(item)
            bucket = return_reminder_bucket(
                start_at,
                now,
                storage_status=storage_status,
            )
            if bucket is None:
                continue
            return_id = _return_id(item) or _return_number(item)
            storage_key = start_at.isoformat() if start_at else "unknown"
            for telegram_id in return_users:
                _enqueue_notification(
                    "return_pickup_reminder",
                    telegram_id,
                    shop_id,
                    f"return:{return_id}:storage:{storage_key}:{bucket}",
                    {
                        "text": build_return_pickup_reminder_message(
                            item,
                            shop_id=shop_id,
                            bucket=bucket,
                            lang=get_user_language(telegram_id),
                        )
                    },
                )
        await asyncio.sleep(0.2)

    await _deliver_pending_notifications()


async def logistics_reminder_watch_loop() -> None:
    await asyncio.sleep(135)
    logging.info(
        "Logistics reminder watcher started. Interval: %s seconds",
        LOGISTICS_REMINDER_CHECK_INTERVAL_SECONDS,
    )
    while True:
        try:
            await check_logistics_reminders_once()
        except Exception:
            logging.exception("Logistics reminder watcher loop error")
        await asyncio.sleep(LOGISTICS_REMINDER_CHECK_INTERVAL_SECONDS)

# =============================================================================
# RELEASE HARDENING 2026-07
# Correct Finance math, partial cancellations, SKU isolation, persistent watcher
# state, retryable Telegram notifications, rate-limit-safe loss report, and
# preservation of pending Telegram updates. Subscription logic is unchanged.
# =============================================================================

RELEASE_VERSION = "2026.07.17-r1"
DROP_PENDING_UPDATES = (
    os.getenv("DROP_PENDING_UPDATES", "0").strip().lower()
    in {"1", "true", "yes", "on", "да"}
)
SALE_WATCH_LOOKBACK_DAYS = max(
    1, min(30, int(os.getenv("SALE_WATCH_LOOKBACK_DAYS", "7") or "7"))
)
SALE_WATCH_MAX_PAGES = max(
    5, min(200, int(os.getenv("SALE_WATCH_MAX_PAGES", "50") or "50"))
)
SALE_WATCH_BASELINE_PAGES = max(
    1, min(SALE_WATCH_MAX_PAGES, int(os.getenv("SALE_WATCH_BASELINE_PAGES", "5") or "5"))
)
SALE_WATCH_PAGE_SIZE = max(
    20, min(100, int(os.getenv("SALE_WATCH_PAGE_SIZE", "100") or "100"))
)
# Current Finance Swagger has an optional ``statuses`` filter, but older/live
# deployments rejected several legacy values (for example CANCELLED instead of
# CANCELED) and combinations. Cancellation changes are therefore detected from
# normal unfiltered rows, with a deeper low-frequency scan for older orders.
CANCEL_WATCH_DEEP_SCAN_INTERVAL_SECONDS = max(
    900,
    int(os.getenv("CANCEL_WATCH_DEEP_SCAN_INTERVAL_SECONDS", "3600") or "3600"),
)
CANCEL_WATCH_DEEP_SCAN_MAX_PAGES = max(
    1,
    min(
        SALE_WATCH_MAX_PAGES,
        int(os.getenv("CANCEL_WATCH_DEEP_SCAN_MAX_PAGES", "10") or "10"),
    ),
)
SALE_NOTIFICATION_BATCH_LIMIT = max(
    1, min(100, int(os.getenv("SALE_NOTIFICATION_BATCH_LIMIT", "30") or "30"))
)
SALE_DIGEST_THRESHOLD = max(
    0, min(1000, int(os.getenv("SALE_DIGEST_THRESHOLD", "25") or "25"))
)
NOTIFICATION_MAX_ATTEMPTS = max(
    0, min(1000, int(os.getenv("NOTIFICATION_MAX_ATTEMPTS", "10") or "10"))
)
WATCH_STATE_RETENTION_DAYS = max(
    7, min(365, int(os.getenv("WATCH_STATE_RETENTION_DAYS", "45") or "45"))
)
STOCK_WATCH_CACHE_SECONDS = max(
    15, min(600, int(os.getenv("STOCK_WATCH_CACHE_SECONDS", "90") or "90"))
)
LOSS_REPORT_CACHE_SECONDS = max(
    60, min(86400, int(os.getenv("LOSS_REPORT_CACHE_SECONDS", "3600") or "3600"))
)
LOSS_REPORT_MAX_REQUESTS = max(
    3, min(300, int(os.getenv("LOSS_REPORT_MAX_REQUESTS", "150") or "150"))
)
LOSS_REPORT_FILTERS = tuple(
    value.strip().upper()
    for value in os.getenv("LOSS_REPORT_FILTERS", "ALL,ARCHIVE,DEFECTED").replace(";", ",").split(",")
    if value.strip()
) or ("ALL", "ARCHIVE", "DEFECTED")
# Kept only as an in-memory scheduler. No optional status query parameters are
# needed for this scan.
_CANCEL_DEEP_SCAN_LAST_ATTEMPT: dict[int, float] = {}


def _finance_original_qty(item: dict[str, Any]) -> float:
    """Quantity from Uzum without inventing 1 when the API explicitly returns 0."""
    value = _deep_pick_number(
        item,
        (
            "amount",
            "quantity",
            "count",
            "qty",
            "skuAmount",
            "productAmount",
            "quantityPurchased",
            "orderedQuantity",
            "orderAmount",
        ),
    )
    if value is None:
        return 0.0
    return max(0.0, float(value))


def _status_upper(status: Any) -> str:
    return str(status or "").strip().upper().replace("-", "_").replace(" ", "_")


def _is_partial_cancel_status(status: Any) -> bool:
    value = _status_upper(status)
    return "PARTIAL" in value and ("CANCEL" in value or "ОТМЕН" in value)


def _is_full_cancelled_status(status: Any) -> bool:
    value = _status_upper(status)
    if _is_partial_cancel_status(value):
        return False
    return "CANCEL" in value or "ОТМЕН" in value


def _has_cancel_event_status(status: Any) -> bool:
    return _is_full_cancelled_status(status) or _is_partial_cancel_status(status)


# Compatibility: existing calculations use this predicate to decide whether the
# whole line must be excluded. A partial cancellation must not exclude it.
def _is_cancelled_status(status: str) -> bool:
    return _is_full_cancelled_status(status)


def _finance_cancelled_qty(item: dict[str, Any], status: str | None = None) -> float:
    ordered = _finance_original_qty(item)
    explicit = _deep_pick_number(
        item,
        (
            # Documented SellerOrderItemDto field.
            "cancelled",
            "amountCancelled",
            "amountCanceled",
            "cancelledAmount",
            "canceledAmount",
            "cancelledQuantity",
            "canceledQuantity",
            "quantityCancelled",
            "quantityCanceled",
            "cancelAmount",
            "cancelQty",
        ),
    )
    explicit_qty = max(0.0, abs(float(explicit))) if explicit is not None else 0.0
    current_status = status or _finance_status(item)
    if _is_full_cancelled_status(current_status):
        return ordered if ordered > 0 else explicit_qty
    if ordered > 0:
        return min(ordered, explicit_qty)
    return explicit_qty


def _finance_return_qty(item: dict[str, Any], status: str | None = None) -> float:
    explicit = _deep_pick_number(
        item,
        (
            "amountReturns",
            "returnAmount",
            "returnedAmount",
            "quantityReturns",
            "returnedQuantity",
            "returnQuantity",
            "quantityReturned",
        ),
    )
    explicit_qty = max(0.0, abs(float(explicit))) if explicit is not None else 0.0
    current_status = status or _finance_status(item)
    ordered = _finance_original_qty(item)
    if _is_returned_status(current_status) and explicit_qty <= 0:
        return ordered
    if ordered > 0:
        return min(ordered, explicit_qty)
    return explicit_qty


def _finance_qty(item: dict[str, Any]) -> float:
    """Net sold quantity after partial/full cancellation and explicit returns."""
    ordered = _finance_original_qty(item)
    if ordered <= 0:
        return 0.0
    status = _finance_status(item)
    cancelled = _finance_cancelled_qty(item, status)
    returned = _finance_return_qty(item, status)
    if _is_returned_status(status) and returned <= 0:
        returned = ordered
    return max(0.0, ordered - cancelled - returned)


def _finance_unit_price(item: dict[str, Any]) -> float | None:
    """Uzum sellerPrice is a unit price, not a total for the whole row."""
    value = _deep_pick_number(
        item,
        (
            "sellerPrice",
            "sellPrice",
            "soldPrice",
            "priceWithDiscount",
            "productPrice",
            "skuPrice",
            "price",
        ),
    )
    if value is None:
        return None
    return max(0.0, float(value))


def _finance_explicit_total(item: dict[str, Any]) -> float | None:
    # Deliberately excludes sellerPrice and sellerAmount: those are not a safe
    # gross row total in the Seller OpenAPI finance schema.
    value = _deep_pick_number(
        item,
        (
            "totalSellerPrice",
            "totalPrice",
            "totalAmount",
            "totalSum",
            "grossAmount",
            "orderTotalPrice",
            "lineTotal",
        ),
    )
    if value is None:
        return None
    return max(0.0, float(value))


def _finance_gross_for_qty(item: dict[str, Any], qty: float) -> float:
    qty = max(0.0, float(qty))
    unit_price = _finance_unit_price(item)
    if unit_price is not None:
        return unit_price * qty

    explicit_total = _finance_explicit_total(item)
    if explicit_total is None:
        return 0.0

    ordered = _finance_original_qty(item)
    if ordered > 0 and qty < ordered:
        return explicit_total * (qty / ordered)
    return explicit_total if qty > 0 else 0.0


def _finance_gross_revenue(item: dict[str, Any]) -> float:
    return _finance_gross_for_qty(item, _finance_qty(item))


def _finance_revenue(item: dict[str, Any]) -> float:
    return _finance_gross_revenue(item)


def _finance_cancelled_revenue(item: dict[str, Any], cancel_qty: float | None = None) -> float:
    qty = _finance_cancelled_qty(item) if cancel_qty is None else max(0.0, float(cancel_qty))
    return _finance_gross_for_qty(item, qty)


def _finance_variant_key(item: dict[str, Any]) -> str:
    for names in (
        ("skuId", "sku_id"),
        ("sellerSku", "sellerSKU", "shopSku", "offerId"),
        ("barcode",),
        ("skuTitle", "skuFullTitle", "skuName"),
    ):
        value = _deep_pick_value(item, names)
        if isinstance(value, dict):
            value = pick(value, "id", "value", "title", "name", default=None)
        text = str(value or "").strip()
        if text and text not in {"-", "—"}:
            return _unit_sku_key(text)
    # Last resort only. This fallback is not mixed with stronger SKU identifiers.
    return _unit_sku_key(_finance_title(item))


def _finance_sku_key_for_stats(item: dict[str, Any]) -> str:
    return _finance_variant_key(item) or "—"


def _unit_group_key(item: dict[str, Any]) -> str:
    return _finance_variant_key(item)


def _finance_purchase_price(item: dict[str, Any]) -> float | None:
    """Historical unit cost documented on the Seller Finance order line."""
    value = _deep_pick_number(item, ("purchasePrice", "purchase_price"))
    if value is None or float(value) <= 0:
        return None
    return float(value)


def _finance_scheme(item: dict[str, Any]) -> str:
    value = _deep_pick_value(
        item,
        ("scheme", "fulfillmentScheme", "fulfilmentScheme", "deliveryScheme"),
    )
    if isinstance(value, dict):
        value = pick(value, "value", "code", "name", "title", default=None)
    normalized = _status_upper(value)
    if normalized in {"FBO", "FBS", "DBS"}:
        return normalized
    return "—"


def _unit_cost_with_source(
    costs: dict[str, dict[str, Any]],
    item: dict[str, Any],
) -> tuple[float | None, str | None]:
    historical = _finance_purchase_price(item)
    if historical is not None:
        return historical, "uzum_finance_purchasePrice"

    candidates: list[str] = []
    for names in (
        ("skuId", "sku_id"),
        ("sellerSku", "sellerSKU", "shopSku", "offerId"),
        ("barcode",),
        ("skuTitle", "skuFullTitle", "skuName"),
    ):
        value = _deep_pick_value(item, names)
        if isinstance(value, dict):
            value = pick(value, "id", "value", "title", "name", default=None)
        key = _unit_sku_key(value)
        if key:
            candidates.append(key)
    visible_key = _unit_sku_key(_finance_sku_title(item))
    if visible_key:
        candidates.append(visible_key)
    for key in candidates:
        if key not in costs:
            continue
        try:
            value = float(costs[key].get("cost") or 0)
        except (TypeError, ValueError):
            return None, None
        if value > 0:
            return value, "uzum_catalog_purchasePrice"
    return None, None


def _unit_cost_lookup(
    costs: dict[str, dict[str, Any]],
    item: dict[str, Any],
) -> float | None:
    value, _ = _unit_cost_with_source(costs, item)
    return value


def _sale_match_keys(item: dict[str, Any]) -> set[str]:
    strong: set[str] = set()
    for names in (
        ("skuId", "sku_id"),
        ("sellerSku", "sellerSKU", "shopSku", "offerId"),
        ("barcode",),
        ("skuTitle", "skuFullTitle", "skuName"),
    ):
        value = _deep_pick_value(item, names)
        if isinstance(value, dict):
            value = pick(value, "id", "value", "title", "name", default=None)
        key = str(value or "").strip().lower()
        if key and key not in {"-", "—"}:
            strong.add(key)
    if strong:
        return strong
    title = str(_finance_title(item) or "").strip().lower()
    return {title} if title else set()


def _stock_match_keys(row: dict[str, Any]) -> set[str]:
    strong: set[str] = set()
    for value in (
        row.get("sku_id"),
        row.get("seller_item_code"),
        row.get("barcode"),
        row.get("sku_full_title"),
        row.get("sku_title"),
    ):
        key = str(value or "").strip().lower()
        if key and key not in {"-", "—"}:
            strong.add(key)
    if strong:
        return strong
    title = str(row.get("product_title") or "").strip().lower()
    return {title} if title else set()


def _build_sales_stats(rows: list[dict[str, Any]]) -> dict[str, Any]:
    active_rows = 0
    cancelled_rows = 0
    cancelled_units = 0.0
    revenue = 0.0
    units = 0.0
    statuses: dict[str, int] = {}
    products: dict[str, dict[str, float | str]] = {}

    for item in rows:
        status = _finance_status(item)
        statuses[status] = statuses.get(status, 0) + 1
        cancelled_qty = _finance_cancelled_qty(item, status)
        if cancelled_qty > 0 or _has_cancel_event_status(status):
            cancelled_rows += 1
            cancelled_units += cancelled_qty

        qty = _finance_qty(item)
        if qty <= 0 or _is_returned_status(status):
            continue

        active_rows += 1
        amount = _finance_gross_revenue(item)
        revenue += amount
        units += qty

        title = _finance_product_title(item)
        product_key = _finance_product_group_key(item, title)
        if product_key not in products:
            products[product_key] = {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
            }
        products[product_key]["qty"] = float(products[product_key]["qty"]) + qty
        products[product_key]["revenue"] = float(products[product_key]["revenue"]) + amount

    top_products = sorted(
        products.values(),
        key=lambda value: float(value.get("revenue") or 0),
        reverse=True,
    )[:5]
    return {
        "rows": len(rows),
        "cancelled": cancelled_rows,
        "cancelled_units": cancelled_units,
        "active_rows": active_rows,
        "revenue": revenue,
        "units": units,
        "avg": revenue / max(1, active_rows),
        "statuses": statuses,
        "top_products": top_products,
    }


def _build_noorza_today_stats(rows: list[dict[str, Any]]) -> dict[str, Any]:
    active_rows = 0
    cancelled_rows = 0
    cancelled_units = 0.0
    returned_rows = 0
    returns = 0.0
    units = 0.0
    revenue = 0.0
    commission = 0.0
    logistics = 0.0
    payout_total = 0.0
    withdrawn = 0.0
    statuses: dict[str, int] = {}
    order_keys: set[str] = set()
    products: dict[str, dict[str, Any]] = {}

    for item in rows:
        status = _finance_status(item)
        statuses[status] = statuses.get(status, 0) + 1

        cancelled_qty = _finance_cancelled_qty(item, status)
        if cancelled_qty > 0 or _has_cancel_event_status(status):
            cancelled_rows += 1
            cancelled_units += cancelled_qty

        returned_qty = _finance_return_qty(item, status)
        if returned_qty > 0:
            returns += returned_qty
        if _is_returned_status(status) and _finance_qty(item) <= 0:
            returned_rows += 1
            continue

        qty = _finance_qty(item)
        if qty <= 0:
            continue

        active_rows += 1
        order_keys.add(_finance_order_key_for_stats(item))
        units += qty

        gross = _finance_gross_revenue(item)
        comm = _finance_commission(item)
        logi = _finance_logistics(item)
        payout_direct = _finance_payout_direct(item)
        payout = payout_direct if payout_direct is not None else max(0.0, gross - comm - logi)

        revenue += gross
        commission += comm
        logistics += logi
        payout_total += max(0.0, payout)
        withdrawn += _finance_withdrawn(item)

        title = _finance_product_title(item)
        product_key = _finance_product_group_key(item, title)
        product = products.setdefault(
            product_key,
            {
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "payout": 0.0,
                "_variants": set(),
            },
        )
        variant = _distinct_sku_for_display(title, _finance_sku_title(item))
        if variant:
            product["_variants"].add(variant.casefold())
        product["qty"] = float(product["qty"]) + qty
        product["revenue"] = float(product["revenue"]) + gross
        product["payout"] = float(product["payout"]) + max(0.0, payout)

    orders = len(order_keys)
    product_values = list(products.values())
    for product in product_values:
        variants = product.pop("_variants", set())
        product["variant_count"] = max(1, len(variants))
    top_products = sorted(
        product_values,
        key=lambda value: float(value.get("revenue") or 0),
        reverse=True,
    )[:5]
    return {
        "source_rows": len(rows),
        "rows": active_rows,
        "orders": orders,
        "cancelled": cancelled_rows,
        "cancelled_units": cancelled_units,
        "returned_rows": returned_rows,
        "units": units,
        "returns": returns,
        "revenue": revenue,
        "commission": commission,
        "logistics": logistics,
        "payout_total": payout_total,
        "withdrawn": withdrawn,
        "left_to_withdraw": max(0.0, payout_total - withdrawn),
        "average_order": revenue / max(1, orders),
        "average_unit": revenue / max(1.0, units),
        "commission_rate": commission / revenue if revenue > 0 else 0.0,
        "logistics_rate": logistics / revenue if revenue > 0 else 0.0,
        "cancellation_rate": cancelled_rows / max(1, active_rows + cancelled_rows + returned_rows),
        "statuses": statuses,
        "top_products": top_products,
    }


def _build_unit_rows_from_finance(
    rows: list[dict[str, Any]],
    costs: dict[str, dict[str, Any]],
    *,
    tax_percent: float = 0.0,
) -> list[dict[str, Any]]:
    groups: dict[str, dict[str, Any]] = {}
    safe_tax_percent = max(0.0, min(100.0, float(tax_percent or 0)))
    for item in rows:
        status = _finance_status(item)
        qty = _finance_qty(item)
        if qty <= 0 or _is_returned_status(status):
            continue
        title = _finance_product_title(item)
        key = _finance_product_group_key(item, title)
        if not key:
            continue
        variant_key = _finance_variant_key(item) or f"row:{finance_identity_key(item)}"
        variant_label = _distinct_sku_for_display(
            title,
            _finance_sku_title(item),
        )

        revenue = _finance_gross_revenue(item)
        commission = _finance_commission(item)
        logistics = _finance_logistics(item)
        payout_direct = _finance_payout_direct(item)
        payout = payout_direct if payout_direct is not None else max(0.0, revenue - commission - logistics)
        cost_per_unit, cost_source = _unit_cost_with_source(costs, item)
        tax_expense = revenue * safe_tax_percent / 100.0
        scheme = _finance_scheme(item)

        entry = groups.setdefault(
            key,
            {
                "sku": variant_label,
                "title": title,
                "qty": 0.0,
                "revenue": 0.0,
                "commission": 0.0,
                "logistics": 0.0,
                "payout": 0.0,
                "cost_per_unit": None,
                "cost_total": 0.0,
                "known_cost_qty": 0.0,
                "known_revenue": 0.0,
                "known_payout": 0.0,
                "known_commission": 0.0,
                "known_logistics": 0.0,
                "known_tax_expense": 0.0,
                "tax_expense": 0.0,
                "missing_cost_qty": 0.0,
                "cost_sources": set(),
                "schemes": set(),
                "variants": set(),
                "variant_labels": set(),
                "missing_variants": set(),
                "profit": None,
            },
        )
        entry["variants"].add(variant_key)
        if variant_label:
            entry["variant_labels"].add(variant_label)
        entry["qty"] += qty
        entry["revenue"] += revenue
        entry["commission"] += commission
        entry["logistics"] += logistics
        entry["payout"] += max(0.0, payout)
        entry["tax_expense"] += tax_expense
        if scheme != "—":
            entry["schemes"].add(scheme)
        if cost_per_unit is not None:
            entry["cost_total"] += float(cost_per_unit) * qty
            entry["known_cost_qty"] += qty
            entry["known_revenue"] += revenue
            entry["known_payout"] += max(0.0, payout)
            entry["known_commission"] += commission
            entry["known_logistics"] += logistics
            entry["known_tax_expense"] += tax_expense
            if cost_source:
                entry["cost_sources"].add(cost_source)
        else:
            entry["missing_cost_qty"] += qty
            entry["missing_variants"].add(variant_key)

    for entry in groups.values():
        known_qty = float(entry.get("known_cost_qty") or 0)
        known_revenue = float(entry.get("known_revenue") or 0)
        cost_total = float(entry.get("cost_total") or 0)
        if known_qty > 0:
            entry["cost_per_unit"] = cost_total / known_qty
            entry["profit"] = float(entry.get("known_payout") or 0) - cost_total
            entry["net_profit"] = float(entry["profit"]) - float(entry.get("known_tax_expense") or 0)
            entry["margin"] = float(entry["profit"]) / known_revenue * 100.0 if known_revenue > 0 else 0.0
            entry["net_margin"] = float(entry["net_profit"]) / known_revenue * 100.0 if known_revenue > 0 else 0.0
            entry["roi"] = float(entry["net_profit"]) / cost_total * 100.0 if cost_total > 0 else None
        else:
            entry["margin"] = None
            entry["net_profit"] = None
            entry["net_margin"] = None
            entry["roi"] = None
        entry["cost_complete"] = float(entry.get("missing_cost_qty") or 0) <= 0
        variants = set(entry.pop("variants", set()))
        variant_labels = sorted(entry.pop("variant_labels", set()), key=str.casefold)
        missing_variants = set(entry.pop("missing_variants", set()))
        entry["variant_count"] = max(1, len(variants))
        entry["missing_variant_count"] = len(missing_variants)
        entry["known_variant_count"] = max(0, len(variants - missing_variants))
        entry["sku"] = variant_labels[0] if len(variant_labels) == 1 else ""
        sources = sorted(entry.pop("cost_sources", set()))
        entry["cost_source"] = ",".join(sources) if sources else None
        schemes = sorted(entry.pop("schemes", set()))
        entry["scheme"] = "/".join(schemes) if schemes else "—"
    return sorted(groups.values(), key=lambda value: float(value.get("revenue") or 0), reverse=True)


def _normalized_finance_piece(
    item: dict[str, Any],
    *,
    kind: str,
    qty: float,
    revenue: float,
) -> dict[str, Any]:
    product_title = _finance_title(item)
    sku_title = _distinct_sku_for_display(
        product_title,
        _finance_sku_title(item),
    )
    gross_net = _finance_gross_revenue(item)
    commission = _finance_commission(item)
    logistics = _finance_logistics(item)
    direct = _finance_payout_direct(item)
    payout_net = direct if direct is not None else max(0.0, gross_net - commission - logistics)

    # For cancellation/return rows the payout field represents the associated
    # lost payout estimate. It is prorated only for display, without changing
    # the raw Uzum commission/logistics values used in sale totals.
    ordered = _finance_original_qty(item)
    ratio = min(1.0, qty / ordered) if ordered > 0 else 0.0
    if kind == "sale":
        piece_commission = commission
        piece_logistics = logistics
        piece_payout = max(0.0, payout_net)
        withdrawn = _finance_withdrawn(item)
    else:
        piece_commission = commission * ratio
        piece_logistics = logistics * ratio
        piece_payout = max(0.0, revenue - piece_commission - piece_logistics)
        withdrawn = 0.0

    return {
        "date": _finance_datetime_for_report(item),
        "kind": kind,
        "status": _finance_status(item),
        "order_id": _finance_order_key_for_stats(item),
        "title": product_title,
        "sku": sku_title,
        "qty": max(0.0, qty),
        "revenue": max(0.0, revenue),
        "commission": max(0.0, piece_commission),
        "logistics": max(0.0, piece_logistics),
        "payout": max(0.0, piece_payout),
        "withdrawn": max(0.0, withdrawn),
        "reason": _finance_cancel_reason(item) or str(_deep_pick_value(item, ("returnCause", "comment")) or ""),
        "scheme": _finance_scheme(item),
    }


def _normalize_finance_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    result: list[dict[str, Any]] = []
    for item in rows:
        net_qty = _finance_qty(item)
        cancelled_qty = _finance_cancelled_qty(item)
        returned_qty = _finance_return_qty(item)

        if net_qty > 0:
            result.append(
                _normalized_finance_piece(
                    item,
                    kind="sale",
                    qty=net_qty,
                    revenue=_finance_gross_for_qty(item, net_qty),
                )
            )
        if cancelled_qty > 0:
            result.append(
                _normalized_finance_piece(
                    item,
                    kind="cancel",
                    qty=cancelled_qty,
                    revenue=_finance_gross_for_qty(item, cancelled_qty),
                )
            )
        if returned_qty > 0:
            result.append(
                _normalized_finance_piece(
                    item,
                    kind="return",
                    qty=returned_qty,
                    revenue=_finance_gross_for_qty(item, returned_qty),
                )
            )
        if net_qty <= 0 and cancelled_qty <= 0 and returned_qty <= 0:
            result.append(
                _normalized_finance_piece(item, kind="sale", qty=0.0, revenue=0.0)
            )
    return result


def _normalize_finance_row(item: dict[str, Any]) -> dict[str, Any]:
    pieces = _normalize_finance_rows([item])
    return pieces[0] if pieces else _normalized_finance_piece(
        item, kind="sale", qty=0.0, revenue=0.0
    )


def sale_key(item: dict[str, Any]) -> str:
    """Stable sale-line key that does not change when status/qty changes."""
    return finance_identity_key(item)


def finance_identity_key(item: dict[str, Any]) -> str:
    parts: list[str] = []
    for label, value in (
        ("order", _finance_order_id(item)),
        ("sale", _finance_sale_id(item)),
        ("sku", _finance_variant_key(item)),
    ):
        text = str(value or "").strip()
        if text and text not in {"-", "—"}:
            parts.append(f"{label}:{text}")
    if parts:
        return "|".join(parts)

    date_value = _finance_date_value(item)
    title = _finance_title(item)
    raw_key = f"{date_value}|{title}|{_finance_original_qty(item)}|{_finance_unit_price(item)}"
    return "hash:" + hashlib.sha256(raw_key.encode("utf-8")).hexdigest()


def build_new_sale_message(
    item: dict[str, Any],
    shop_id: int | None = None,
    lang: str = "ru",
) -> str:
    lang = normalize_lang(lang)
    title_raw = _finance_title(item, lang)
    title = escape(title_raw)
    sku_raw = _distinct_sku_for_display(
        title_raw,
        localized_sku_title(
            item,
            lang,
            default=_finance_sku_title(item),
        ),
    )
    sku = escape(sku_raw)
    qty = _finance_qty(item)
    unit_price = _finance_unit_price(item)
    total = _finance_gross_revenue(item)
    if unit_price is None and qty > 0:
        unit_price = total / qty

    commission = _finance_commission(item)
    logistics = _finance_logistics(item)
    payout_direct = _finance_payout_direct(item)
    payout = payout_direct if payout_direct is not None else max(0.0, total - commission - logistics)

    if lang == "uz":
        shop_line = f"🏪 Do‘kon: <code>{shop_id}</code>\n" if shop_id is not None else ""
        sku_line = f"🔖 Variant / SKU: <code>{sku}</code>\n" if sku else ""
        return (
            "🛒 <b>Yangi savdo</b>\n\n"
            + shop_line
            + f"📦 Tovar: <b>{title}</b>\n"
            + sku_line
            + f"🔢 Soni: <b>{qty:g} dona</b>\n\n"
            + f"💵 Dona narxi: <b>{_format_money(float(unit_price or 0))}</b>\n"
            + f"💰 Jami: <b>{_format_money(total)}</b>\n"
            + f"🏷 Komissiya: <b>{_format_money(commission)}</b>\n"
            + f"🚚 Logistika: <b>{_format_money(logistics)}</b>\n"
            + f"✅ To‘lovga: <b>{_format_money(float(payout))}</b>\n\n"
            + f"🆔 Buyurtma: <code>{escape(_finance_order_id(item))}</code>\n"
            + f"📌 Status: <code>{escape(_finance_status(item))}</code>\n"
            + f"🕒 Sana: {escape(_format_finance_date(_finance_date_value(item)))}"
        )

    shop_line = f"🏪 Магазин: <code>{shop_id}</code>\n" if shop_id is not None else ""
    sku_line = f"🔖 Вариант / SKU: <code>{sku}</code>\n" if sku else ""
    return (
        "🛒 <b>Новая продажа</b>\n\n"
        + shop_line
        + f"📦 Товар: <b>{title}</b>\n"
        + sku_line
        + f"🔢 Кол-во: <b>{qty:g} шт.</b>\n\n"
        + f"💵 Цена за 1 шт.: <b>{_format_money(float(unit_price or 0))}</b>\n"
        + f"💰 Сумма: <b>{_format_money(total)}</b>\n"
        + f"🏷 Комиссия: <b>{_format_money(commission)}</b>\n"
        + f"🚚 Логистика: <b>{_format_money(logistics)}</b>\n"
        + f"✅ К выплате: <b>{_format_money(float(payout))}</b>\n\n"
        + f"🆔 Заказ: <code>{escape(_finance_order_id(item))}</code>\n"
        + f"📌 Статус: <code>{escape(_finance_status(item))}</code>\n"
        + f"🕒 Дата: {escape(_format_finance_date(_finance_date_value(item)))}"
    )


def _finance_cancel_reason(item: dict[str, Any]) -> str:
    value = _deep_pick_value(
        item,
        (
            "cancelReason",
            "cancellationReason",
            "returnCause",
            "reason",
            "comment",
        ),
    )
    if isinstance(value, dict):
        value = pick(value, "value", "code", "name", "title", "text", default=None)
    return " ".join(str(value or "").strip().split())


_CANCEL_REASON_LABELS: dict[str, tuple[str, str]] = {
    "NOT_FOUND_ON_WAREHOUSE": ("Не найдено на складе", "Omborda topilmadi"),
    "NOT_FOUND_IN_WAREHOUSE": ("Не найдено на складе", "Omborda topilmadi"),
    "OUT_OF_STOCK": ("Нет товара на складе", "Omborda tovar yo‘q"),
    "SELLER_CANCELLED": ("Отменено продавцом", "Sotuvchi bekor qildi"),
    "SELLER_CANCELED": ("Отменено продавцом", "Sotuvchi bekor qildi"),
    "CUSTOMER_CANCELLED": ("Отменено покупателем", "Xaridor bekor qildi"),
    "CUSTOMER_CANCELED": ("Отменено покупателем", "Xaridor bekor qildi"),
    "BUYER_CANCELLED": ("Отменено покупателем", "Xaridor bekor qildi"),
    "BUYER_CANCELED": ("Отменено покупателем", "Xaridor bekor qildi"),
    "DELIVERY_FAILED": ("Не удалось доставить", "Yetkazib berilmadi"),
    "PICKUP_EXPIRED": ("Не забрано из пункта выдачи", "Olib ketish punktidan olinmadi"),
    "NOT_PICKED_UP": ("Не забрано покупателем", "Xaridor olib ketmadi"),
    "OTHER": ("Другая причина", "Boshqa sabab"),
}


def _format_cancel_reason(item: dict[str, Any], *, lang: str) -> str:
    raw = _finance_cancel_reason(item)
    if not raw:
        return (
            "Uzum API sababni bermadi"
            if normalize_lang(lang) == "uz"
            else "Uzum API не передал причину"
        )
    normalized = _status_upper(raw)
    translated = _CANCEL_REASON_LABELS.get(normalized)
    if translated:
        return translated[1] if normalize_lang(lang) == "uz" else translated[0]
    return raw


def build_cancel_message(
    item: dict[str, Any],
    shop_id: int | None = None,
    lang: str = "ru",
    cancel_qty: float | None = None,
) -> str:
    lang = normalize_lang(lang)
    title_raw = _finance_title(item, lang)
    title = escape(title_raw)
    sku_raw = _distinct_sku_for_display(
        title_raw,
        localized_sku_title(
            item,
            lang,
            default=_finance_sku_title(item),
        ),
    )
    sku = escape(sku_raw)
    qty = _finance_cancelled_qty(item) if cancel_qty is None else max(0.0, float(cancel_qty))
    unit_price = _finance_unit_price(item)
    total = _finance_gross_for_qty(item, qty)
    status = escape(_finance_status(item))
    order_id = escape(_finance_order_id(item))
    date_text = escape(_format_finance_date(_finance_date_value(item)))
    scheme = escape(_finance_scheme(item))
    reason = escape(_format_cancel_reason(item, lang=lang))
    qty_text_uz = f"<b>{qty:g} dona</b>" if qty > 0 else "<b>Uzum aniq sonni bermadi</b>"
    qty_text_ru = f"<b>{qty:g} шт.</b>" if qty > 0 else "<b>Uzum не передал точное количество</b>"

    if lang == "uz":
        shop_line = f"🏪 Do‘kon: <code>{shop_id}</code>\n" if shop_id is not None else ""
        sku_line = f"🔖 Variant / SKU: <code>{sku}</code>\n" if sku else ""
        return (
            "❌ <b>Buyurtma bekor qilindi</b>\n\n"
            + shop_line
            + f"📦 Tovar: <b>{title}</b>\n"
            + sku_line
            + f"🔢 Bekor qilindi: {qty_text_uz}\n"
            + f"🚚 Sxema: <b>{scheme}</b>\n"
            + f"💬 Sabab: <b>{reason}</b>\n\n"
            + f"💵 Dona narxi: <b>{_format_money(float(unit_price or 0))}</b>\n"
            + f"💰 Bekor qilingan summa: <b>{_format_money(total)}</b>\n"
            + f"🆔 Buyurtma: <code>{order_id}</code>\n"
            + f"📌 Status: <code>{status}</code>\n"
            + f"🕒 Sana: {date_text}"
        )

    shop_line = f"🏪 Магазин: <code>{shop_id}</code>\n" if shop_id is not None else ""
    sku_line = f"🔖 Вариант / SKU: <code>{sku}</code>\n" if sku else ""
    return (
        "❌ <b>Отмена заказа</b>\n\n"
        + shop_line
        + f"📦 Товар: <b>{title}</b>\n"
        + sku_line
        + f"🔢 Отменено: {qty_text_ru}\n"
        + f"🚚 Схема: <b>{scheme}</b>\n"
        + f"💬 Причина: <b>{reason}</b>\n\n"
        + f"💵 Цена за 1 шт.: <b>{_format_money(float(unit_price or 0))}</b>\n"
        + f"💰 Сумма отмены: <b>{_format_money(total)}</b>\n"
        + f"🆔 Заказ: <code>{order_id}</code>\n"
        + f"📌 Статус: <code>{status}</code>\n"
        + f"🕒 Дата: {date_text}"
    )


@schema_once
def init_release_watch_tables() -> None:
    with db.connect() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS finance_watch_state (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                identity_key TEXT NOT NULL,
                status TEXT NOT NULL,
                ordered_qty REAL NOT NULL DEFAULT 0,
                cancelled_qty REAL NOT NULL DEFAULT 0,
                returned_qty REAL NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, identity_key)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS watcher_meta (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                watch_type TEXT NOT NULL,
                initialized INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, watch_type)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS notification_outbox (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_type TEXT NOT NULL,
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                event_key TEXT NOT NULL,
                payload_json TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending',
                attempts INTEGER NOT NULL DEFAULT 0,
                next_attempt_at TEXT,
                last_error TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                sent_at TEXT,
                UNIQUE (event_type, telegram_id, shop_id, event_key)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_notification_outbox_pending
            ON notification_outbox (status, next_attempt_at, id)
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS stock_watch_snapshot (
                telegram_id INTEGER NOT NULL,
                shop_id INTEGER NOT NULL,
                watch_type TEXT NOT NULL,
                snapshot_json TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (telegram_id, shop_id, watch_type)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS uzum_access_pause (
                scope_type TEXT NOT NULL,
                token_fingerprint TEXT NOT NULL,
                shop_id INTEGER NOT NULL DEFAULT 0,
                access_kind TEXT NOT NULL,
                incident_id TEXT NOT NULL,
                paused_at TEXT NOT NULL,
                next_retry_at TEXT NOT NULL,
                last_checked_at TEXT NOT NULL,
                last_logged_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                PRIMARY KEY (scope_type, token_fingerprint, shop_id)
            )
            """
        )
        conn.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_uzum_access_pause_retry
            ON uzum_access_pause (next_retry_at, scope_type)
            """
        )
        conn.commit()


init_release_watch_tables()


def _watch_is_initialized(telegram_id: int, shop_id: int, watch_type: str) -> bool:
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT initialized
            FROM watcher_meta
            WHERE telegram_id = ? AND shop_id = ? AND watch_type = ?
            """,
            (int(telegram_id), int(shop_id), str(watch_type)),
        ).fetchone()
    return bool(row and int(row["initialized"] or 0) == 1)


def _set_watch_initialized(telegram_id: int, shop_id: int, watch_type: str) -> None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO watcher_meta (telegram_id, shop_id, watch_type, initialized, updated_at)
            VALUES (?, ?, ?, 1, ?)
            ON CONFLICT(telegram_id, shop_id, watch_type) DO UPDATE SET
                initialized = 1,
                updated_at = excluded.updated_at
            """,
            (int(telegram_id), int(shop_id), str(watch_type), now_text),
        )
        conn.commit()


def _load_finance_watch_state(
    telegram_id: int,
    shop_id: int,
) -> dict[str, dict[str, Any]]:
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT identity_key, status, ordered_qty, cancelled_qty, returned_qty
            FROM finance_watch_state
            WHERE telegram_id = ? AND shop_id = ?
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    return {
        str(row["identity_key"]): {
            "status": str(row["status"] or ""),
            "ordered_qty": float(row["ordered_qty"] or 0),
            "cancelled_qty": float(row["cancelled_qty"] or 0),
            "returned_qty": float(row["returned_qty"] or 0),
        }
        for row in rows
    }


def _save_finance_watch_rows(
    telegram_id: int,
    shop_id: int,
    rows: list[dict[str, Any]],
) -> None:
    if not rows:
        return
    now_text = _dt_to_db(_utc_now()) or ""
    values: list[tuple[Any, ...]] = []
    for item in rows:
        values.append(
            (
                int(telegram_id),
                int(shop_id),
                finance_identity_key(item),
                _finance_status(item),
                _finance_original_qty(item),
                _finance_cancelled_qty(item),
                _finance_return_qty(item),
                now_text,
            )
        )
    with db.connect() as conn:
        conn.executemany(
            """
            INSERT INTO finance_watch_state
                (telegram_id, shop_id, identity_key, status, ordered_qty,
                 cancelled_qty, returned_qty, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id, identity_key) DO UPDATE SET
                status = excluded.status,
                ordered_qty = excluded.ordered_qty,
                cancelled_qty = excluded.cancelled_qty,
                returned_qty = excluded.returned_qty,
                updated_at = excluded.updated_at
            """,
            values,
        )
        conn.commit()


def _enqueue_notification(
    event_type: str,
    telegram_id: int,
    shop_id: int,
    event_key: str,
    payload: dict[str, Any],
) -> bool:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        cursor = conn.execute(
            """
            INSERT OR IGNORE INTO notification_outbox
                (event_type, telegram_id, shop_id, event_key, payload_json,
                 status, attempts, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, 'pending', 0, ?, ?)
            """,
            (
                str(event_type),
                int(telegram_id),
                int(shop_id),
                str(event_key),
                json.dumps(payload, ensure_ascii=False, default=str),
                now_text,
                now_text,
            ),
        )
        conn.commit()
    return bool(cursor.rowcount)


def _enqueue_system_message(
    telegram_id: int,
    event_key: str,
    text: str,
) -> bool:
    clean_text = str(text or "").strip()
    if not clean_text or len(clean_text) > 4000:
        raise ValueError("System notification text must contain 1–4000 characters")
    created = _enqueue_notification(
        "system_message",
        int(telegram_id),
        0,
        str(event_key),
        {"text": clean_text},
    )
    if created:
        return True
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT 1
            FROM notification_outbox
            WHERE event_type = 'system_message'
              AND telegram_id = ?
              AND shop_id = 0
              AND event_key = ?
              AND status IN ('pending', 'processing', 'sent')
            LIMIT 1
            """,
            (int(telegram_id), str(event_key)),
        ).fetchone()
    return row is not None


async def send_critical_client_message(
    telegram_id: int,
    text: str,
    *,
    event_key: str,
    reply_markup: Any | None = None,
) -> bool:
    """Deliver account-changing notices now or persist them for retry."""

    try:
        await send_bot_message(
            int(telegram_id),
            text,
            reply_markup=reply_markup or main_menu_for_user(telegram_id),
        )
        return True
    except TelegramForbiddenError as error:
        mark_telegram_delivery_blocked(int(telegram_id), error)
        logging.info(
            "Critical client notice paused user=%s event=%s reason=bot_blocked",
            telegram_id,
            event_key,
        )
        return False
    except Exception as error:
        queued = _enqueue_system_message(telegram_id, event_key, text)
        logging.error(
            "Critical client notice deferred user=%s event=%s queued=%s "
            "error=%s",
            telegram_id,
            event_key,
            queued,
            type(error).__name__,
        )
        return bool(queued)


def _pending_notifications(limit: int) -> list[dict[str, Any]]:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT *
            FROM notification_outbox
            WHERE status = 'pending'
              AND (next_attempt_at IS NULL OR next_attempt_at <= ?)
            ORDER BY
                CASE WHEN event_type = 'access_issue' THEN 0 ELSE 1 END,
                id ASC
            LIMIT ?
            """,
            (now_text, max(1, int(limit))),
        ).fetchall()
    return [dict(row) for row in rows]


def _mark_notification_sent(notification_id: int) -> None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE notification_outbox
            SET status = 'sent', sent_at = ?, updated_at = ?, last_error = NULL
            WHERE id = ?
            """,
            (now_text, now_text, int(notification_id)),
        )
        conn.commit()


def _mark_notification_failed(
    notification_id: int,
    attempts: int,
    error: str,
) -> str:
    now = _utc_now()
    new_attempts = int(attempts) + 1
    if NOTIFICATION_MAX_ATTEMPTS > 0 and new_attempts >= NOTIFICATION_MAX_ATTEMPTS:
        status = "dead"
        next_attempt = None
    else:
        status = "pending"
        delay_seconds = min(3600, 30 * (2 ** min(new_attempts, 7)))
        next_attempt = _dt_to_db(now + timedelta(seconds=delay_seconds))
    with db.connect() as conn:
        conn.execute(
            """
            UPDATE notification_outbox
            SET status = ?, attempts = ?, next_attempt_at = ?, last_error = ?,
                updated_at = ?
            WHERE id = ?
            """,
            (
                status,
                new_attempts,
                next_attempt,
                redact_sensitive(str(error), limit=1000),
                _dt_to_db(now) or "",
                int(notification_id),
            ),
        )
        conn.commit()
    return status


def _sale_digest_payload(items: list[dict[str, Any]]) -> dict[str, Any]:
    stats = _build_sales_stats(items)
    order_ids = {
        _finance_order_key_for_stats(item)
        for item in items
        if _finance_order_key_for_stats(item) not in {"", "-", "—"}
    }
    return {
        "rows": int(stats.get("active_rows") or 0),
        "orders": len(order_ids),
        "units": float(stats.get("units") or 0),
        "revenue": float(stats.get("revenue") or 0),
        "top_products": list(stats.get("top_products") or [])[:5],
    }


def build_sale_digest_message(
    summary: dict[str, Any],
    *,
    shop_id: int,
    lang: str = "ru",
) -> str:
    rows = int(summary.get("rows") or 0)
    orders = int(summary.get("orders") or 0)
    units = float(summary.get("units") or 0)
    revenue = float(summary.get("revenue") or 0)
    products = list(summary.get("top_products") or [])

    if normalize_lang(lang) == "uz":
        lines = [
            "📈 <b>Yangi savdolar — umumiy xabar</b>",
            f"🏪 Do‘kon: <code>{shop_id}</code>",
            "",
            f"🧾 Yangi pozitsiyalar: <b>{rows}</b>",
            f"🛍 Buyurtmalar: <b>{orders}</b>",
            f"📦 Sotilgan: <b>{units:g} dona</b>",
            f"💰 Tushum: <b>{_format_money(revenue)}</b>",
        ]
        if products:
            lines.append("\n🏆 <b>Top tovarlar:</b>")
            for product in products:
                title = escape(_short_text(str(product.get("title") or "—"), 55))
                lines.append(
                    f"• {title}: {float(product.get('qty') or 0):g} dona — "
                    f"<b>{_format_money(float(product.get('revenue') or 0))}</b>"
                )
        lines.append("\nKo‘p savdo bo‘lgani uchun bot ularni bitta xabarga birlashtirdi.")
        return "\n".join(lines)

    lines = [
        "📈 <b>Новые продажи — сводное уведомление</b>",
        f"🏪 Магазин: <code>{shop_id}</code>",
        "",
        f"🧾 Новых позиций: <b>{rows}</b>",
        f"🛍 Заказов: <b>{orders}</b>",
        f"📦 Продано: <b>{units:g} шт.</b>",
        f"💰 Выручка: <b>{_format_money(revenue)}</b>",
    ]
    if products:
        lines.append("\n🏆 <b>Топ товаров:</b>")
        for product in products:
            title = escape(_short_text(str(product.get("title") or "—"), 55))
            lines.append(
                f"• {title}: {float(product.get('qty') or 0):g} шт. — "
                f"<b>{_format_money(float(product.get('revenue') or 0))}</b>"
            )
    lines.append("\nИз-за большого количества продаж бот объединил их в одно сообщение.")
    return "\n".join(lines)


def build_fbs_order_notification(
    item: dict[str, Any],
    *,
    shop_id: int,
    lang: str,
) -> str:
    order_id = escape(
        str(
            pick(
                item,
                "orderId",
                "id",
                "postingNumber",
                "number",
                default="—",
            )
        )
    )
    title = escape(
        _short_text(
            str(
                pick(
                    item,
                    "productTitle",
                    "title",
                    "productName",
                    default="—",
                )
            ),
            120,
        )
    )
    quantity = clean_num(
        _num_from_value(
            pick(
                item,
                "quantity",
                "amount",
                "count",
                default=1,
            )
        )
        or 0
    )
    if normalize_lang(lang) == "uz":
        return (
            "🔔 <b>Yangi FBS buyurtma</b>\n\n"
            f"🏪 Do‘kon: <code>{shop_id}</code>\n"
            f"🆔 Buyurtma: <code>{order_id}</code>\n"
            f"📦 Tovar: <b>{title}</b>\n"
            f"🔢 Soni: <b>{quantity}</b>\n\n"
            "Tafsilotlar: <b>📍 Bugun → Buyurtmalar</b>."
        )
    return (
        "🔔 <b>Новый FBS-заказ</b>\n\n"
        f"🏪 Магазин: <code>{shop_id}</code>\n"
        f"🆔 Заказ: <code>{order_id}</code>\n"
        f"📦 Товар: <b>{title}</b>\n"
        f"🔢 Количество: <b>{quantity}</b>\n\n"
        "Подробности: <b>📍 Сегодня → Заказы</b>."
    )


def _single_order_payload(data: Any) -> dict[str, Any] | None:
    if not isinstance(data, dict):
        return None
    for key in ("payload", "data", "result"):
        value = data.get(key)
        if isinstance(value, dict):
            nested = _single_order_payload(value)
            return nested or value
    return data


async def _enrich_cancel_item_from_fbs(
    telegram_id: int,
    item: dict[str, Any],
) -> dict[str, Any]:
    """Best-effort FBS/DBS detail lookup for exact scheme and cancel reason.

    Finance rows do not document a fulfilment scheme.  The one-order endpoint
    does, so cancellation alerts use it when available.  A 404 usually means
    the line is outside FBS/DBS; that must not delay the important alert.
    """
    order_id = _finance_order_id(item)
    try:
        numeric_order_id = int(str(order_id).strip())
    except (TypeError, ValueError):
        return item
    client = get_uzum_for_user(telegram_id)
    if client is None:
        return item
    try:
        detail_raw = await client.get_fbs_order(numeric_order_id)
        detail = _single_order_payload(detail_raw)
    except Exception as error:
        logging.info(
            "Cancellation detail unavailable user=%s order=%s: %s",
            telegram_id,
            order_id,
            str(error)[:160],
        )
        return item
    if not detail:
        return item
    return {**item, "_fbs_order_detail": detail}


async def _deliver_pending_notifications() -> None:
    rows = _pending_notifications(SALE_NOTIFICATION_BATCH_LIMIT)
    for row in rows:
        notification_id = int(row["id"])
        try:
            payload = json.loads(str(row.get("payload_json") or "{}"))
            telegram_id = int(row["telegram_id"])
            shop_id = int(row["shop_id"])
            event_type = str(row["event_type"])
            if not telegram_delivery_allowed(telegram_id):
                continue
            required_feature = None if event_type in {
                "access_issue",
                "system_message",
            } else (
                "sales_notifications"
                if event_type in {"sale", "sale_digest"}
                else "premium"
            )
            if (
                required_feature is not None
                and not feature_access_allowed(telegram_id, required_feature)
            ):
                # Do not retry an event that is no longer allowed after a
                # subscription transition.  The durable row remains auditable.
                _mark_notification_sent(notification_id)
                logging.info(
                    "Notification suppressed by access type=%s user=%s shop=%s",
                    event_type,
                    telegram_id,
                    shop_id,
                )
                continue

            if event_type == "sale_digest":
                summary = payload.get("summary")
                if not isinstance(summary, dict):
                    raise ValueError("Outbox digest payload has no summary")
                text = build_sale_digest_message(
                    summary,
                    shop_id=shop_id,
                    lang=get_user_language(telegram_id),
                )
            elif event_type == "access_issue":
                access_kind = str(payload.get("access_kind") or "forbidden")
                reported_shop_id = int(payload.get("reported_shop_id") or 0)
                text = build_uzum_access_issue_message(
                    access_kind,
                    shop_id=reported_shop_id,
                    next_retry_at=payload.get("next_retry_at"),
                    lang=get_user_language(telegram_id),
                    telegram_id=telegram_id,
                )
            elif event_type == "system_message":
                text = str(payload.get("text") or "").strip()
                if not text or len(text) > 4000:
                    raise ValueError(
                        "Outbox system notification must contain 1–4000 characters"
                    )
            elif event_type in {"supply_reminder", "return_pickup_reminder"}:
                text = str(payload.get("text") or "").strip()
                if not text:
                    raise ValueError("Outbox reminder payload has no text")
                if len(text) > 4000:
                    raise ValueError("Outbox reminder text is too long")
            else:
                item = payload.get("item")
                if not isinstance(item, dict):
                    raise ValueError("Outbox payload has no finance item")
                if event_type == "fbs_order":
                    text = build_fbs_order_notification(
                        item,
                        shop_id=shop_id,
                        lang=get_user_language(telegram_id),
                    )
                elif event_type == "sale":
                    text = build_new_sale_message(
                        item,
                        shop_id=shop_id,
                        lang=get_user_language(telegram_id),
                    )
                elif event_type == "cancel":
                    item = await _enrich_cancel_item_from_fbs(telegram_id, item)
                    text = build_cancel_message(
                        item,
                        shop_id=shop_id,
                        lang=get_user_language(telegram_id),
                        cancel_qty=float(payload.get("cancel_qty") or 0),
                    )
                else:
                    raise ValueError(f"Unknown outbox event type: {event_type}")

            await send_bot_message(
                telegram_id,
                text,
                reply_markup=main_menu_for_user(telegram_id),
            )
            _mark_notification_sent(notification_id)
            logging.info(
                "Notification sent type=%s user=%s shop=%s key=%s",
                event_type,
                telegram_id,
                shop_id,
                row.get("event_key"),
            )
            await asyncio.sleep(0.12)
        except TelegramForbiddenError as exc:
            telegram_id = int(row.get("telegram_id") or 0)
            mark_telegram_delivery_blocked(telegram_id, exc)
            logging.warning(
                "Notification outbox paused user=%s reason=bot_blocked",
                telegram_id,
            )
            continue
        except Exception as exc:
            delivery_status = _mark_notification_failed(
                notification_id,
                int(row.get("attempts") or 0),
                str(exc),
            )
            logging.exception(
                "Notification outbox delivery failed id=%s user=%s",
                notification_id,
                row.get("telegram_id"),
            )
            if delivery_status == "dead":
                for owner_id in sorted(all_owner_ids()):
                    try:
                        await send_bot_message(
                            owner_id,
                            "🛑 <b>Уведомление перенесено в dead-letter</b>\n\n"
                            f"ID: <code>{notification_id}</code>\n"
                            f"Тип: <code>{escape(str(row.get('event_type') or ''))}</code>\n"
                            f"Пользователь: <code>{int(row.get('telegram_id') or 0)}</code>\n\n"
                            "Проверить и повторить: <code>/dead_letters</code>",
                            reply_markup=admin_menu_for_user(owner_id),
                        )
                    except Exception:
                        logging.exception(
                            "Dead-letter alert failed owner=%s notification=%s",
                            owner_id,
                            notification_id,
                        )
            # Telegram/network outage usually affects subsequent messages too.
            break


async def _load_finance_watch_pages(
    client: UzumClient,
    shop_id: int,
    *,
    known_identities: set[str],
    baseline: bool,
) -> list[dict[str, Any]]:
    now = _utc_now()
    date_from_ms = int((now - timedelta(days=SALE_WATCH_LOOKBACK_DAYS)).timestamp() * 1000)
    date_to_ms = int(now.timestamp() * 1000)
    max_pages = SALE_WATCH_BASELINE_PAGES if baseline else SALE_WATCH_MAX_PAGES
    successful_attempts = 0
    first_error: Exception | None = None
    range_mismatch_seen = False

    for date_mode in ("compatibility", "milliseconds"):
        result: list[dict[str, Any]] = []
        seen_rows: set[str] = set()
        consecutive_known_pages = 0
        range_mismatch = False
        try:
            for page in range(max_pages):
                data = await _finance_orders_request(
                    client,
                    shop_id,
                    date_from_ms=date_from_ms,
                    date_to_ms=date_to_ms,
                    date_mode=date_mode,
                    page=page,
                    size=SALE_WATCH_PAGE_SIZE,
                )
                items = _deep_items(data)
                if not items:
                    break
                if _finance_rows_outside_requested_window(
                    items,
                    date_from_ms,
                    date_to_ms,
                ):
                    range_mismatch = True
                    logging.warning(
                        "Finance watcher timestamp mode rejected shop=%s mode=%s: rows outside requested range",
                        shop_id,
                        date_mode,
                    )
                    break

                page_ids: list[str] = []
                for item in items:
                    identity = finance_identity_key(item)
                    signature = (
                        f"{identity}|{_finance_status(item)}|"
                        f"{_finance_cancelled_qty(item)}|{_finance_return_qty(item)}"
                    )
                    if signature in seen_rows:
                        continue
                    seen_rows.add(signature)
                    page_ids.append(identity)
                    result.append(item)

                if known_identities and page_ids and all(
                    value in known_identities for value in page_ids
                ):
                    consecutive_known_pages += 1
                else:
                    consecutive_known_pages = 0

                if len(items) < SALE_WATCH_PAGE_SIZE:
                    break
                if not baseline and consecutive_known_pages >= 2:
                    break
                await asyncio.sleep(0.04)
        except Exception as error:
            if _uzum_access_error_kind(error) or _is_uzum_rate_limit_error(error):
                raise
            first_error = first_error or error
            logging.info(
                "Finance watcher timestamp attempt failed shop=%s mode=%s: %s",
                shop_id,
                date_mode,
                error,
            )
            continue

        if range_mismatch:
            range_mismatch_seen = True
            continue
        successful_attempts += 1
        if result:
            if len(result) >= max_pages * SALE_WATCH_PAGE_SIZE:
                logging.warning(
                    "Finance watcher reached safety limit shop=%s rows=%s pages=%s",
                    shop_id,
                    len(result),
                    max_pages,
                )
            return result

    if successful_attempts == 0 and first_error is not None:
        raise first_error
    if successful_attempts == 0 and range_mismatch_seen:
        raise RuntimeError("Finance watcher received rows outside the requested period")
    if successful_attempts < 2 and first_error is not None and "400" not in str(first_error):
        raise first_error
    return []


async def _load_cancel_status_rows(
    client: UzumClient,
    shop_id: int,
) -> list[dict[str, Any]]:
    """Periodically search older cancellations without optional filters.

    Loading ordinary Finance pages and filtering locally avoids incompatibility
    between status names used by different live deployments. The deep scan runs
    at most once per configured interval for each shop.
    """

    now_mono = time.monotonic()
    last_attempt = float(_CANCEL_DEEP_SCAN_LAST_ATTEMPT.get(int(shop_id), 0.0))
    if now_mono - last_attempt < CANCEL_WATCH_DEEP_SCAN_INTERVAL_SECONDS:
        return []

    # Record the attempt before network calls.  A temporary API failure should
    # not cause this expensive scan to repeat every minute.
    _CANCEL_DEEP_SCAN_LAST_ATTEMPT[int(shop_id)] = now_mono

    now = _utc_now()
    date_from_ms = int((now - timedelta(days=SALE_WATCH_LOOKBACK_DAYS)).timestamp() * 1000)
    date_to_ms = int(now.timestamp() * 1000)
    rows: list[dict[str, Any]] = []
    seen: set[str] = set()
    pages_loaded = 0

    try:
        finance_rows, _, source_info = await _load_finance_range_flexible(
            client,
            shop_id,
            date_from_ms,
            date_to_ms,
            max_pages=CANCEL_WATCH_DEEP_SCAN_MAX_PAGES,
            page_size=SALE_WATCH_PAGE_SIZE,
        )
        pages_loaded = max(
            1,
            min(
                CANCEL_WATCH_DEEP_SCAN_MAX_PAGES,
                math.ceil(len(finance_rows) / max(1, SALE_WATCH_PAGE_SIZE)),
            ),
        )
        for item in finance_rows:
            status = _finance_status(item)
            cancelled_qty = _finance_cancelled_qty(item)
            if not _has_cancel_event_status(status) and cancelled_qty <= 0:
                continue
            signature = (
                f"{finance_identity_key(item)}|{_status_upper(status)}|"
                f"{cancelled_qty:g}|{_finance_return_qty(item):g}"
            )
            if signature in seen:
                continue
            seen.add(signature)
            rows.append(item)
        logging.debug(
            "Cancel deep scan Finance source shop=%s source=%s",
            shop_id,
            source_info,
        )
    except Exception as exc:
        if _is_uzum_rate_limit_error(exc):
            logging.warning(
                "Cancel deep scan postponed by Uzum rate limit shop=%s pages=%s; "
                "recent cancellation monitoring remains active",
                shop_id,
                pages_loaded,
            )
        else:
            logging.warning(
                "Cancel deep scan failed shop=%s pages=%s: %s",
                shop_id,
                pages_loaded,
                exc,
            )
        return []

    logging.info(
        "Cancel deep scan completed shop=%s pages=%s cancellation_rows=%s next_in=%ss",
        shop_id,
        pages_loaded,
        len(rows),
        CANCEL_WATCH_DEEP_SCAN_INTERVAL_SECONDS,
    )
    return rows


def _minimal_stock_snapshot(rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    for row in rows:
        key = stock_row_key(row)
        result[key] = {
            # ``total`` remains the sellable counter for compatibility with
            # existing dashboard snapshots.  Physical movement is stored
            # separately and used only by the warehouse-change watcher.
            "total": int(stock_sellable_quantity(row)),
            "sellable_total": int(stock_sellable_quantity(row)),
            "physical_total": int(stock_physical_quantity(row)),
            "fbo": int(stock_physical_quantity(row, "fbo")),
            "fbs": int(stock_physical_quantity(row, "fbs")),
            "sale_eligible": bool(stock_sale_eligible(row)),
            "availability_state": str(
                row.get("availability_state") or "unknown"
            ),
        }
    return result


def _load_stock_watch_snapshot(
    telegram_id: int,
    shop_id: int,
    watch_type: str,
) -> dict[str, dict[str, Any]] | None:
    with db.connect() as conn:
        row = conn.execute(
            """
            SELECT snapshot_json
            FROM stock_watch_snapshot
            WHERE telegram_id = ? AND shop_id = ? AND watch_type = ?
            """,
            (int(telegram_id), int(shop_id), str(watch_type)),
        ).fetchone()
    if not row:
        return None
    try:
        value = json.loads(str(row["snapshot_json"] or "{}"))
        return value if isinstance(value, dict) else None
    except Exception:
        return None


def _save_stock_watch_snapshot(
    telegram_id: int,
    shop_id: int,
    watch_type: str,
    snapshot: dict[str, dict[str, Any]],
) -> None:
    now_text = _dt_to_db(_utc_now()) or ""
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO stock_watch_snapshot
                (telegram_id, shop_id, watch_type, snapshot_json, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(telegram_id, shop_id, watch_type) DO UPDATE SET
                snapshot_json = excluded.snapshot_json,
                updated_at = excluded.updated_at
            """,
            (
                int(telegram_id),
                int(shop_id),
                str(watch_type),
                json.dumps(snapshot, ensure_ascii=False),
                now_text,
            ),
        )
        conn.commit()


_STOCK_WATCH_FETCH_CACHE: dict[str, tuple[float, list[dict[str, Any]]]] = {}
_STOCK_WATCH_FETCH_LOCK = asyncio.Lock()


async def _stock_rows_for_watch(
    encrypted_token: str,
    shop_id: int,
    *,
    lang: str = "ru",
) -> list[dict[str, Any]]:
    normalized_language = normalize_lang(lang)
    cache_key = hashlib.sha1(
        f"{shop_id}:{encrypted_token}:{normalized_language}".encode("utf-8")
    ).hexdigest()
    now_mono = time.monotonic()
    cached = _STOCK_WATCH_FETCH_CACHE.get(cache_key)
    if cached and now_mono - cached[0] <= STOCK_WATCH_CACHE_SECONDS:
        return cached[1]

    async with _STOCK_WATCH_FETCH_LOCK:
        cached = _STOCK_WATCH_FETCH_CACHE.get(cache_key)
        now_mono = time.monotonic()
        if cached and now_mono - cached[0] <= STOCK_WATCH_CACHE_SECONDS:
            return cached[1]
        token = cipher.decrypt(encrypted_token)
        client = UzumClient(
            token,
            UZUM_API_BASE_URL,
            language=normalized_language,
        )
        rows = await load_sku_rows(client, shop_id, max_pages=50)
        _STOCK_WATCH_FETCH_CACHE[cache_key] = (time.monotonic(), rows)
        return rows


async def check_low_stock_once() -> None:
    watcher_name = "Stock watcher"
    for group in connected_watch_groups("notify_low_stock"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        lang = normalize_lang(str(group.get("lang") or "ru"))
        encrypted_token = group["uzum_token_encrypted"]
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        try:
            rows = await _stock_rows_for_watch(
                encrypted_token,
                shop_id,
                lang=str(group.get("lang") or "ru"),
            )
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        current = _minimal_stock_snapshot(rows)
        rows_by_key = {stock_row_key(row): row for row in rows}
        for telegram_id in telegram_ids:
            settings = ensure_product_settings(telegram_id)
            threshold = max(
                0,
                int(settings.get("low_stock_threshold") or LOW_STOCK_THRESHOLD),
            )
            previous = _load_stock_watch_snapshot(telegram_id, shop_id, "low")
            if previous is None:
                _save_stock_watch_snapshot(telegram_id, shop_id, "low", current)
                _set_watch_initialized(telegram_id, shop_id, "low")
                _low_stock_watch_initialized.add(telegram_id)
                logging.info(
                    "Low stock watcher baseline user=%s shop=%s skus=%s threshold=%s",
                    telegram_id,
                    shop_id,
                    len(current),
                    threshold,
                )
                continue

            event_rows: list[dict[str, Any]] = []
            for key, after in current.items():
                if not bool(after.get("sale_eligible")):
                    continue
                total = int(after.get("total") or 0)
                before_total = int((previous.get(key) or {}).get("total") or 0)
                if 0 < total <= threshold and (
                    key not in previous or before_total <= 0 or before_total > threshold
                ):
                    row = rows_by_key.get(key)
                    if row:
                        event_rows.append(row)

            delivered = True
            if event_rows:
                lines = [
                    format_sku_stock_line(row, mode="all", lang=lang)
                    for row in event_rows[:10]
                ]
                more = (
                    ""
                    if len(event_rows) <= 10
                    else (
                        f"\n\nYana: {len(event_rows) - 10} ta"
                        if lang == "uz"
                        else f"\n\nЕщё позиций: {len(event_rows) - 10}"
                    )
                )
                text = (
                    (
                        "📉 <b>Tovar tugab bormoqda</b>\n"
                        f"Do‘kon: <code>{shop_id}</code>\n"
                        f"Sotuvga mavjud qoldiq: 1 dan <b>{threshold}</b> donagacha\n"
                        f"Yangi pozitsiyalar: <b>{len(event_rows)}</b>\n\n"
                    )
                    if lang == "uz"
                    else (
                        "📉 <b>Товар заканчивается</b>\n"
                        f"Магазин: <code>{shop_id}</code>\n"
                        f"Доступный остаток: от 1 до <b>{threshold}</b> шт.\n"
                        f"Новых позиций: <b>{len(event_rows)}</b>\n\n"
                    )
                )
                text += "\n\n".join(lines) + more
                text += (
                    "\n\nBarcha pozitsiyalar: <b>📦 Ombor → 📦 Barcha qoldiq</b>"
                    if lang == "uz"
                    else "\n\nВсе позиции: <b>📦 Склад → 📦 Все остатки</b>"
                )
                try:
                    await send_bot_message(
                        telegram_id,
                        text,
                        reply_markup=main_menu_for_user(telegram_id),
                    )
                except TelegramForbiddenError:
                    delivered = False
                    logging.info(
                        "Low stock delivery paused user=%s shop=%s reason=bot_blocked",
                        telegram_id,
                        shop_id,
                    )
                except Exception:
                    delivered = False
                    logging.exception("Low stock watcher send failed user=%s shop=%s", telegram_id, shop_id)
            if delivered:
                _save_stock_watch_snapshot(telegram_id, shop_id, "low", current)
                _low_stock_watch_initialized.add(telegram_id)
        await asyncio.sleep(0.2)


async def check_out_of_stock_once() -> None:
    watcher_name = "Stock watcher"
    for group in connected_watch_groups("notify_out_of_stock"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        lang = normalize_lang(str(group.get("lang") or "ru"))
        encrypted_token = group["uzum_token_encrypted"]
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        try:
            rows = await _stock_rows_for_watch(
                encrypted_token,
                shop_id,
                lang=str(group.get("lang") or "ru"),
            )
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        current = _minimal_stock_snapshot(rows)
        rows_by_key = {stock_row_key(row): row for row in rows}
        for telegram_id in telegram_ids:
            previous = _load_stock_watch_snapshot(telegram_id, shop_id, "zero")
            if previous is None:
                _save_stock_watch_snapshot(telegram_id, shop_id, "zero", current)
                _set_watch_initialized(telegram_id, shop_id, "zero")
                _out_of_stock_watch_initialized.add(telegram_id)
                logging.info(
                    "Out-of-stock watcher baseline user=%s shop=%s skus=%s",
                    telegram_id,
                    shop_id,
                    len(current),
                )
                continue

            event_rows: list[dict[str, Any]] = []
            for key, after in current.items():
                if not bool(after.get("sale_eligible")):
                    continue
                total = int(after.get("total") or 0)
                before = previous.get(key)
                before_total = int((before or {}).get("total") or 0)
                if total == 0 and (before is None or before_total > 0):
                    row = rows_by_key.get(key)
                    if row:
                        event_rows.append(row)

            delivered = True
            if event_rows:
                lines = [
                    format_sku_stock_line(row, mode="all", lang=lang)
                    for row in event_rows[:10]
                ]
                more = (
                    ""
                    if len(event_rows) <= 10
                    else (
                        f"\n\nYana: {len(event_rows) - 10} ta"
                        if lang == "uz"
                        else f"\n\nЕщё позиций: {len(event_rows) - 10}"
                    )
                )
                text = (
                    (
                        "❌ <b>Tovar qoldig‘i tugadi</b>\n"
                        f"Do‘kon: <code>{shop_id}</code>\n"
                        f"Sotuvga mavjud qoldig‘i 0 bo‘lgan yangi pozitsiyalar: "
                        f"<b>{len(event_rows)}</b>\n\n"
                    )
                    if lang == "uz"
                    else (
                        "❌ <b>Товар закончился</b>\n"
                        f"Магазин: <code>{shop_id}</code>\n"
                        f"Новых позиций с доступным остатком 0: "
                        f"<b>{len(event_rows)}</b>\n\n"
                    )
                )
                text += "\n\n".join(lines) + more
                text += (
                    "\n\nQoldiq: <b>📦 Ombor → 📦 Barcha qoldiq</b>"
                    if lang == "uz"
                    else "\n\nОстатки: <b>📦 Склад → 📦 Все остатки</b>"
                )
                try:
                    await send_bot_message(
                        telegram_id,
                        text,
                        reply_markup=main_menu_for_user(telegram_id),
                    )
                except TelegramForbiddenError:
                    delivered = False
                    logging.info(
                        "Out-of-stock delivery paused user=%s shop=%s reason=bot_blocked",
                        telegram_id,
                        shop_id,
                    )
                except Exception:
                    delivered = False
                    logging.exception("Out-of-stock watcher send failed user=%s shop=%s", telegram_id, shop_id)
            if delivered:
                _save_stock_watch_snapshot(telegram_id, shop_id, "zero", current)
                _out_of_stock_watch_initialized.add(telegram_id)
        await asyncio.sleep(0.2)


async def check_stock_change_once() -> None:
    watcher_name = "Stock watcher"
    for group in connected_watch_groups("notify_stock_change"):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        lang = normalize_lang(str(group.get("lang") or "ru"))
        encrypted_token = group["uzum_token_encrypted"]
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        try:
            rows = await _stock_rows_for_watch(
                encrypted_token,
                shop_id,
                lang=str(group.get("lang") or "ru"),
            )
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            continue

        current = _minimal_stock_snapshot(rows)
        rows_by_key = {stock_row_key(row): row for row in rows}
        for telegram_id in telegram_ids:
            previous = _load_stock_watch_snapshot(telegram_id, shop_id, "change")
            if previous is None:
                _save_stock_watch_snapshot(telegram_id, shop_id, "change", current)
                _set_watch_initialized(telegram_id, shop_id, "change")
                _stock_change_watch_initialized.add(telegram_id)
                logging.info(
                    "Stock change watcher baseline user=%s shop=%s skus=%s",
                    telegram_id,
                    shop_id,
                    len(current),
                )
                continue

            decreased: list[tuple[str, dict[str, Any], dict[str, Any]]] = []
            for key, after in current.items():
                before = previous.get(key)
                if not before:
                    continue
                if _stock_change_requires_notice(before, after):
                    source_row = rows_by_key.get(key)
                    before_display = {
                        **before,
                        "title": _stock_row_title(source_row) if source_row else "—",
                    }
                    after_display = {
                        **after,
                        "title": before_display["title"],
                    }
                    decreased.append((key, before_display, after_display))

            delivered = True
            if decreased:
                lines = [
                    _format_stock_change_line(
                        key,
                        before,
                        after,
                        lang=lang,
                    )
                    for key, before, after in decreased[:10]
                ]
                more = (
                    ""
                    if len(decreased) <= 10
                    else (
                        f"\n\nYana o‘zgarishlar: {len(decreased) - 10}"
                        if lang == "uz"
                        else f"\n\nЕщё изменений: {len(decreased) - 10}"
                    )
                )
                text = (
                    (
                        "📦 <b>Qoldiq yoki sotuv holati o‘zgardi</b>\n"
                        f"Do‘kon: <code>{shop_id}</code>\n"
                        "Jismoniy qoldiq kamaydi yoki tovarning sotuv holati o‘zgardi.\n\n"
                    )
                    if lang == "uz"
                    else (
                        "📦 <b>Изменение остатка или доступности</b>\n"
                        f"Магазин: <code>{shop_id}</code>\n"
                        "Физический остаток уменьшился или изменился статус продажи.\n\n"
                    )
                )
                text += "\n\n".join(lines) + more
                text += (
                    "\n\nTekshirish: <b>📦 Ombor → 📦 Barcha qoldiq</b>"
                    if lang == "uz"
                    else "\n\nПроверить: <b>📦 Склад → 📦 Все остатки</b>"
                )
                try:
                    await send_bot_message(
                        telegram_id,
                        text,
                        reply_markup=main_menu_for_user(telegram_id),
                    )
                except TelegramForbiddenError:
                    delivered = False
                    logging.info(
                        "Stock change delivery paused user=%s shop=%s reason=bot_blocked",
                        telegram_id,
                        shop_id,
                    )
                except Exception:
                    delivered = False
                    logging.exception("Stock change watcher send failed user=%s shop=%s", telegram_id, shop_id)
            if delivered:
                _save_stock_watch_snapshot(telegram_id, shop_id, "change", current)
                _stock_change_watch_initialized.add(telegram_id)
        await asyncio.sleep(0.2)


_LOSS_REPORT_CACHE: dict[str, tuple[float, list[dict[str, Any]], list[str]]] = {}
_LOSS_REPORT_STATUS: dict[str, dict[str, Any]] = {}


def _loss_report_scan_status(client: UzumClient, shop_id: int) -> dict[str, Any]:
    return dict(
        _LOSS_REPORT_STATUS.get(_watch_stock_cache_key(client, shop_id)) or {}
    )


async def _load_all_time_loss_rows(
    client: UzumClient,
    shop_id: int,
    *,
    force_refresh: bool = False,
) -> tuple[list[dict[str, Any]], list[str]]:
    cache_key = _watch_stock_cache_key(client, shop_id)
    cached = _LOSS_REPORT_CACHE.get(cache_key)
    if (
        not force_refresh
        and cached
        and time.monotonic() - cached[0] <= LOSS_REPORT_CACHE_SECONDS
    ):
        import copy
        logging.info(
            "Loss report cache hit shop=%s rows=%s unavailable_filters=%s",
            shop_id,
            len(cached[1]),
            ",".join(cached[2]) or "none",
        )
        return copy.deepcopy(cached[1]), list(cached[2])

    merged: dict[str, dict[str, Any]] = {}
    history_products: list[Any] = []
    unavailable_filters: list[str] = []
    first_error: Exception | None = None
    successful_filters = 0
    filters = LOSS_REPORT_FILTERS
    pages_per_filter = min(
        LOSS_REPORT_MAX_PAGES,
        max(1, LOSS_REPORT_MAX_REQUESTS // max(1, len(filters))),
    )
    scan_status = new_loss_scan_status()

    for product_filter in filters:
        try:
            products = await load_products(
                client,
                shop_id,
                max_pages=pages_per_filter,
                page_size=100,
                product_filter=product_filter,
            )
            successful_filters += 1
            if len(products) >= pages_per_filter * 100:
                scan_status["truncated_filters"].append(product_filter)
            logging.info(
                "Loss report scan shop=%s source=seller_openapi filter=%s "
                "products=%s max_pages=%s",
                shop_id,
                product_filter,
                len(products),
                pages_per_filter,
            )
            history_products.extend(products)
        except Exception as exc:
            if _uzum_access_error_kind(exc) or _is_uzum_rate_limit_error(exc):
                raise
            first_error = first_error or exc
            unavailable_filters.append(product_filter)
            logging.warning(
                "Loss report filter unavailable filter=%s shop=%s: %s",
                product_filter,
                shop_id,
                exc,
            )
            continue
        merge_loss_products(
            products,
            product_filter,
            source="seller_openapi",
            language=getattr(client, "language", "ru"),
            merged=merged,
            scan_status=scan_status,
            row_key=_loss_row_key,
            quantity=_loss_qty,
        )

    if successful_filters == 0 and first_error is not None:
        raise first_error

    if not scan_status["missing_data_available"]:
        cabinet = get_fbo_cabinet_client()
        if cabinet is None:
            scan_status["cabinet_fallback_error"] = "manager_session_missing"
        else:
            scan_status["cabinet_fallback_attempted"] = True
            for cabinet_filter in ("ALL", "ARCHIVED"):
                try:
                    products = await load_cabinet_loss_products(
                        cabinet,
                        shop_id,
                        max_pages=pages_per_filter,
                        page_size=100,
                        product_filter=cabinet_filter,
                    )
                    if len(products) >= pages_per_filter * 100:
                        scan_status["truncated_filters"].append(
                            f"CABINET_{cabinet_filter}"
                        )
                    logging.info(
                        "Loss report scan shop=%s source=manager_cabinet filter=%s "
                        "products=%s max_pages=%s",
                        shop_id,
                        cabinet_filter,
                        len(products),
                        pages_per_filter,
                    )
                    merge_loss_products(
                        products,
                        cabinet_filter,
                        source="manager_cabinet",
                        language=getattr(client, "language", "ru"),
                        merged=merged,
                        scan_status=scan_status,
                        row_key=_loss_row_key,
                        quantity=_loss_qty,
                    )
                except CabinetApiError as error:
                    scan_status["cabinet_fallback_error"] = (
                        f"cabinet_{error.status}_{error.code or 'error'}"
                    )
                    unavailable_filter = f"CABINET_{cabinet_filter}"
                    if unavailable_filter not in unavailable_filters:
                        unavailable_filters.append(unavailable_filter)
                    logging.warning(
                        "Loss report cabinet fallback unavailable shop=%s "
                        "filter=%s status=%s code=%s",
                        shop_id,
                        cabinet_filter,
                        error.status,
                        error.code or "none",
                    )
                    if error.status in {401, 403, 404}:
                        break
                except Exception as error:
                    scan_status["cabinet_fallback_error"] = type(error).__name__
                    unavailable_filter = f"CABINET_{cabinet_filter}"
                    if unavailable_filter not in unavailable_filters:
                        unavailable_filters.append(unavailable_filter)
                    logging.warning(
                        "Loss report cabinet fallback failed shop=%s filter=%s "
                        "error_type=%s",
                        shop_id,
                        cabinet_filter,
                        type(error).__name__,
                    )
                    break
    if not scan_status["missing_data_available"]:
        history_result = await load_historical_fbo_losses(
            client,
            shop_id,
            history_products,
        )
        scan_status.update(history_result.status)
        if history_result.rows:
            scan_status["missing_data_available"] = True
            scan_status["missing_source"] = "historical_fbo_reconciliation"
            for row in history_result.rows:
                merged[_loss_row_key(row)] = row
    _LOSS_REPORT_STATUS[cache_key] = scan_status

    rows = list(merged.values())
    finalize_loss_scan(
        rows,
        scan_status=scan_status,
        shop_id=shop_id,
        filters=filters,
        unavailable_filters=unavailable_filters,
        force_refresh=force_refresh,
        quantity=_loss_qty,
    )
    # quantityMissing=0 is not cacheable proof of no losses because Uzum marks
    # that field as deprecated. Positive rows remain cacheable, while an empty
    # result is rechecked instead of becoming a long-lived false negative.
    if not unavailable_filters and rows:
        import copy
        _LOSS_REPORT_CACHE[cache_key] = (
            time.monotonic(),
            copy.deepcopy(rows),
            [],
        )
    else:
        _LOSS_REPORT_CACHE.pop(cache_key, None)
    return rows, unavailable_filters


def _attach_current_stock_to_losses(
    loss_rows: list[dict[str, Any]],
    current_stock_rows: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    by_key: dict[str, dict[str, Any]] = {}
    for stock_row in current_stock_rows:
        for key in _stock_match_keys(stock_row):
            by_key.setdefault(key, stock_row)

    result: list[dict[str, Any]] = []
    for loss_row in loss_rows:
        updated = dict(loss_row)
        current: dict[str, Any] | None = None
        for key in _stock_match_keys(loss_row):
            if key in by_key:
                current = by_key[key]
                break
        if current is not None:
            for field in (
                "total",
                "active",
                "fbo",
                "fbs",
                "physical_total",
                "physical_fbo",
                "physical_fbs",
                "sellable_total",
                "sellable_fbo",
                "sellable_fbs",
                "unavailable_total",
                "availability_state",
                "sale_eligible",
                "status",
                "product_status",
                "moderation_status",
                "sku_blocked",
                "archived",
                "blocking_reason",
                "sku_block_reason_title",
                "sku_block_reason_message",
            ):
                updated[field] = current.get(field)
            if current.get("price") not in (None, "", "—"):
                updated["price"] = current.get("price")
            updated["current_stock_found"] = True
        else:
            # The SKU is absent from the current ALL response.  Preserve any
            # physical counters returned by ARCHIVE/DEFECTED, but do not call
            # them sellable.
            updated["archived"] = True
            updated["current_stock_found"] = False
        annotate_stock_availability(updated)
        result.append(updated)
    return result


def _cleanup_release_state() -> None:
    cutoff = _dt_to_db(_utc_now() - timedelta(days=WATCH_STATE_RETENTION_DAYS)) or ""
    with db.connect() as conn:
        conn.execute(
            """
            DELETE FROM notification_outbox
            WHERE status IN ('sent', 'dead')
              AND updated_at < ?
              AND (
                    event_type <> 'access_issue'
                    OR NOT EXISTS (
                        SELECT 1
                        FROM uzum_access_pause AS access_state
                        WHERE access_state.incident_id = notification_outbox.event_key
                    )
                  )
            """,
            (cutoff,),
        )
        conn.execute(
            "DELETE FROM finance_watch_state WHERE updated_at < ?",
            (cutoff,),
        )
        conn.execute(
            "DELETE FROM uzum_access_pause WHERE updated_at < ?",
            (cutoff,),
        )
        conn.commit()


_cleanup_release_state()


# =============================================================================
# PREMIUM MERGE 2026-07-18
# Preserves per-user instant/hourly modes while using the durable outbox and
# adaptive Finance pagination from RELEASE_HARDENING.
# =============================================================================
PREMIUM_RELEASE_VERSION = "2026.08.06-premium-r46-loss-history"

UZUM_ACCESS_RECHECK_INTERVAL_SECONDS = max(
    3600,
    int(os.getenv("UZUM_ACCESS_RECHECK_INTERVAL_SECONDS", "43200") or "43200"),
)
UZUM_ACCESS_PROBE_LEASE_SECONDS = max(
    60,
    min(
        900,
        int(os.getenv("UZUM_ACCESS_PROBE_LEASE_SECONDS", "300") or "300"),
    ),
)


class BackgroundUzumAccessPaused(RuntimeError):
    """A scheduled report had no accessible shop and must not send false zeroes."""


def _watcher_token_fingerprint(group: dict[str, Any]) -> str:
    stored = str(group.get("token_fingerprint") or "").strip().lower()
    if len(stored) == 64 and all(char in "0123456789abcdef" for char in stored):
        return stored
    encrypted = str(group.get("uzum_token_encrypted") or "")
    if encrypted:
        try:
            token = cipher.decrypt(encrypted)
            return hashlib.sha256(token.encode("utf-8")).hexdigest()
        except Exception:
            return hashlib.sha256(encrypted.encode("utf-8")).hexdigest()
    return hashlib.sha256(b"missing-uzum-token").hexdigest()


def _access_scope_identity(
    scope_type: str,
    group: dict[str, Any],
) -> tuple[str, str, int]:
    normalized_scope = "token" if scope_type == "token" else "shop"
    return (
        normalized_scope,
        _watcher_token_fingerprint(group),
        0 if normalized_scope == "token" else int(group.get("shop_id") or 0),
    )


def _watcher_access_is_paused(watcher: str, group: dict[str, Any]) -> bool:
    """Return True while access is paused; lease one safe recheck when due.

    Token pauses are shared by every watcher, shop and interface language using
    that API key. Shop pauses are shared only by the same token + Shop ID.
    SQLite keeps this state across deploys and ensures only one background task
    can claim the recheck after the 12-hour interval.
    """
    del watcher  # Kept in the signature for compatibility with existing loops.
    now = _utc_now()
    now_text = _dt_to_db(now) or ""
    lease_until = _dt_to_db(
        now + timedelta(seconds=UZUM_ACCESS_PROBE_LEASE_SECONDS)
    ) or ""
    scopes = (
        _access_scope_identity("token", group),
        _access_scope_identity("shop", group),
    )

    selected_scope: tuple[str, str, int] | None = None
    selected_row: Any = None
    with db.connect() as conn:
        for scope_type, token_fingerprint, shop_id in scopes:
            row = conn.execute(
                """
                SELECT incident_id, next_retry_at
                FROM uzum_access_pause
                WHERE scope_type = ? AND token_fingerprint = ? AND shop_id = ?
                """,
                (scope_type, token_fingerprint, int(shop_id)),
            ).fetchone()
            if row is not None:
                selected_scope = (scope_type, token_fingerprint, int(shop_id))
                selected_row = row
                break

    if selected_scope is None or selected_row is None:
        return False
    retry_at = _dt_from_db(selected_row["next_retry_at"])
    if retry_at is not None and retry_at > now:
        return True

    scope_type, token_fingerprint, shop_id = selected_scope
    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        try:
            row = conn.execute(
                """
                SELECT incident_id, next_retry_at
                FROM uzum_access_pause
                WHERE scope_type = ? AND token_fingerprint = ? AND shop_id = ?
                """,
                (scope_type, token_fingerprint, int(shop_id)),
            ).fetchone()
            if row is None:
                conn.commit()
                return False
            retry_at = _dt_from_db(row["next_retry_at"])
            if retry_at is not None and retry_at > now:
                conn.commit()
                return True
            cursor = conn.execute(
                """
                UPDATE uzum_access_pause
                SET next_retry_at = ?, last_checked_at = ?, updated_at = ?
                WHERE scope_type = ? AND token_fingerprint = ? AND shop_id = ?
                  AND next_retry_at <= ?
                """,
                (
                    lease_until,
                    now_text,
                    now_text,
                    scope_type,
                    token_fingerprint,
                    int(shop_id),
                    now_text,
                ),
            )
            conn.commit()
            if cursor.rowcount:
                logging.info(
                    "Uzum access recheck claimed scope=%s shop=%s incident=%s",
                    scope_type,
                    int(shop_id) or "all",
                    row["incident_id"],
                )
                return False
            return True
        except Exception:
            conn.rollback()
            raise


def _watcher_access_pause(
    watcher: str,
    group: dict[str, Any],
    error: BaseException,
) -> dict[str, Any] | None:
    """Persist one access incident and return whether it needs a notice/log."""
    del watcher
    access_kind = _uzum_access_error_kind(error)
    if access_kind is None:
        return None
    scope_type = "token" if access_kind == "token_inactive" else "shop"
    scope_type, token_fingerprint, shop_id = _access_scope_identity(
        scope_type,
        group,
    )
    now = _utc_now()
    now_text = _dt_to_db(now) or ""
    next_retry_at = _dt_to_db(
        now + timedelta(seconds=UZUM_ACCESS_RECHECK_INTERVAL_SECONDS)
    ) or ""

    with db.connect() as conn:
        conn.execute("BEGIN IMMEDIATE")
        try:
            existing = conn.execute(
                """
                SELECT incident_id, paused_at, last_logged_at
                FROM uzum_access_pause
                WHERE scope_type = ? AND token_fingerprint = ? AND shop_id = ?
                """,
                (scope_type, token_fingerprint, int(shop_id)),
            ).fetchone()
            new_incident = existing is None
            incident_id = (
                hashlib.sha256(
                    (
                        f"{scope_type}:{token_fingerprint}:{shop_id}:"
                        f"{now_text}:{time.time_ns()}"
                    ).encode("utf-8")
                ).hexdigest()[:32]
                if new_incident
                else str(existing["incident_id"])
            )
            paused_at = now_text if new_incident else str(existing["paused_at"])
            previous_logged = (
                _dt_from_db(existing["last_logged_at"])
                if existing is not None
                else None
            )
            should_log = (
                new_incident
                or previous_logged is None
                or (now - previous_logged).total_seconds()
                >= UZUM_ACCESS_RECHECK_INTERVAL_SECONDS
            )
            last_logged_at = (
                now_text
                if should_log
                else str(existing["last_logged_at"])
            )

            # A shop-specific 403 proves that the key itself answered. Remove a
            # stale token-wide pause before saving the narrower shop pause.
            if access_kind == "shop_unavailable":
                resolved_token_incidents = [
                    str(row["incident_id"])
                    for row in conn.execute(
                        """
                        SELECT incident_id
                        FROM uzum_access_pause
                        WHERE scope_type = 'token' AND token_fingerprint = ?
                        """,
                        (token_fingerprint,),
                    ).fetchall()
                ]
                conn.execute(
                    """
                    DELETE FROM uzum_access_pause
                    WHERE scope_type = 'token' AND token_fingerprint = ?
                    """,
                    (token_fingerprint,),
                )
                _cancel_resolved_access_notifications(
                    conn,
                    resolved_token_incidents,
                )

            conn.execute(
                """
                INSERT INTO uzum_access_pause (
                    scope_type, token_fingerprint, shop_id, access_kind,
                    incident_id, paused_at, next_retry_at, last_checked_at,
                    last_logged_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(scope_type, token_fingerprint, shop_id) DO UPDATE SET
                    access_kind = excluded.access_kind,
                    incident_id = excluded.incident_id,
                    paused_at = excluded.paused_at,
                    next_retry_at = excluded.next_retry_at,
                    last_checked_at = excluded.last_checked_at,
                    last_logged_at = excluded.last_logged_at,
                    updated_at = excluded.updated_at
                """,
                (
                    scope_type,
                    token_fingerprint,
                    int(shop_id),
                    access_kind,
                    incident_id,
                    paused_at,
                    next_retry_at,
                    now_text,
                    last_logged_at,
                    now_text,
                ),
            )
            conn.commit()
        except Exception:
            conn.rollback()
            raise

    return {
        "scope_type": scope_type,
        "token_fingerprint": token_fingerprint,
        "shop_id": int(shop_id),
        "reported_shop_id": int(group.get("shop_id") or 0),
        "access_kind": access_kind,
        "incident_id": incident_id,
        "next_retry_at": next_retry_at,
        "new_incident": new_incident,
        "should_log": should_log,
    }


def _cancel_resolved_access_notifications(
    conn: sqlite3.Connection,
    incident_ids: Iterable[str],
) -> None:
    resolved = sorted({str(value) for value in incident_ids if str(value)})
    if not resolved:
        return
    placeholders = ",".join("?" for _ in resolved)
    now_text = _dt_to_db(_utc_now()) or ""
    conn.execute(
        f"""
        UPDATE notification_outbox
        SET status = 'dead',
            last_error = 'access_resolved_before_delivery',
            updated_at = ?
        WHERE event_type = 'access_issue'
          AND status = 'pending'
          AND event_key IN ({placeholders})
        """,
        (now_text, *resolved),
    )


def _watcher_access_resume(watcher: str, group: dict[str, Any]) -> None:
    del watcher
    token_fingerprint = _watcher_token_fingerprint(group)
    shop_id = int(group.get("shop_id") or 0)
    with db.connect() as conn:
        incident_ids = [
            str(row["incident_id"])
            for row in conn.execute(
                """
                SELECT incident_id
                FROM uzum_access_pause
                WHERE token_fingerprint = ?
                  AND (
                        scope_type = 'token'
                        OR (scope_type = 'shop' AND shop_id = ?)
                      )
                """,
                (token_fingerprint, shop_id),
            ).fetchall()
        ]
        cursor = conn.execute(
            """
            DELETE FROM uzum_access_pause
            WHERE token_fingerprint = ?
              AND (
                    scope_type = 'token'
                    OR (scope_type = 'shop' AND shop_id = ?)
                  )
            """,
            (token_fingerprint, shop_id),
        )
        _cancel_resolved_access_notifications(conn, incident_ids)
        conn.commit()
    if cursor.rowcount:
        logging.info(
            "Uzum background access resumed shop=%s cleared_scopes=%s",
            shop_id,
            cursor.rowcount,
        )


def _clear_verified_uzum_access(
    token: str,
    shops: Iterable[Any],
) -> int:
    """Resume a freshly verified key and every shop returned by Uzum."""
    token_fingerprint = hashlib.sha256(str(token).encode("utf-8")).hexdigest()
    shop_ids = {
        int(shop_id)
        for item in shops
        if (shop_id := _shop_id_from_obj(item)) is not None
    }
    with db.connect() as conn:
        incident_ids = [
            str(row["incident_id"])
            for row in conn.execute(
                """
                SELECT incident_id
                FROM uzum_access_pause
                WHERE token_fingerprint = ? AND scope_type = 'token'
                """,
                (token_fingerprint,),
            ).fetchall()
        ]
        if shop_ids:
            placeholders = ",".join("?" for _ in shop_ids)
            incident_ids.extend(
                str(row["incident_id"])
                for row in conn.execute(
                    f"""
                    SELECT incident_id
                    FROM uzum_access_pause
                    WHERE token_fingerprint = ?
                      AND scope_type = 'shop'
                      AND shop_id IN ({placeholders})
                    """,
                    (token_fingerprint, *sorted(shop_ids)),
                ).fetchall()
            )
        cleared = int(
            conn.execute(
                """
                DELETE FROM uzum_access_pause
                WHERE token_fingerprint = ? AND scope_type = 'token'
                """,
                (token_fingerprint,),
            ).rowcount
            or 0
        )
        if shop_ids:
            cleared += int(
                conn.execute(
                    f"""
                    DELETE FROM uzum_access_pause
                    WHERE token_fingerprint = ?
                      AND scope_type = 'shop'
                      AND shop_id IN ({placeholders})
                    """,
                    (token_fingerprint, *sorted(shop_ids)),
                ).rowcount
                or 0
            )
        _cancel_resolved_access_notifications(conn, incident_ids)
        conn.commit()
    if cleared:
        logging.info(
            "Verified Uzum connection resumed background access shops=%s cleared_scopes=%s",
            len(shop_ids),
            cleared,
        )
    return cleared


def _access_incident_users(
    state: dict[str, Any],
    group: dict[str, Any],
) -> list[int]:
    """Find every connected user affected by the same safe token scope."""
    target_fingerprint = str(state["token_fingerprint"])
    target_shop_id = int(state.get("reported_shop_id") or 0)
    affected = {int(value) for value in group.get("telegram_ids") or []}
    with db.connect() as conn:
        rows = conn.execute(
            """
            SELECT u.telegram_id, u.uzum_token_encrypted,
                   COALESCE(s.shop_id, u.default_shop_id) AS shop_id
            FROM users AS u
            LEFT JOIN shops AS s ON s.telegram_id = u.telegram_id
            WHERE u.uzum_token_encrypted IS NOT NULL
            """
        ).fetchall()
    for row in rows:
        encrypted = str(row["uzum_token_encrypted"] or "")
        try:
            fingerprint = hashlib.sha256(
                cipher.decrypt(encrypted).encode("utf-8")
            ).hexdigest()
        except Exception:
            continue
        if fingerprint != target_fingerprint:
            continue
        if (
            state.get("scope_type") == "shop"
            and int(row["shop_id"] or 0) != target_shop_id
        ):
            continue
        affected.add(int(row["telegram_id"]))
    return sorted(affected)


def build_uzum_access_issue_message(
    access_kind: str,
    *,
    shop_id: int,
    next_retry_at: Any,
    lang: str,
    telegram_id: int | None = None,
) -> str:
    uz = normalize_lang(lang) == "uz"
    retry_text = _fmt_dt(next_retry_at)
    if access_kind == "token_inactive":
        if uz:
            return (
                "🔐 <b>Uzum API-kaliti endi faol emas</b>\n\n"
                "Bildirishnomalar va avtomatik hisobotlarning fon tekshiruvlari "
                "vaqtincha to‘xtatildi.\n\n"
                "Yangi API-kalit yarating va quyidagi bo‘limni oching:\n"
                "<b>⚙️ Sozlamalar → 🔐 API va ulanish → 🔌 API-kalitni yangilash</b>\n\n"
                "Do‘konlar va sozlamalar saqlanadi. Yangi kalit muvaffaqiyatli "
                "tekshirilishi bilan bot ishni avtomatik davom ettiradi.\n\n"
                f"Kalit almashtirilmasa, keyingi avtomatik tekshiruv: <b>{retry_text}</b>."
            )
        return (
            "🔐 <b>API-ключ Uzum больше не активен</b>\n\n"
            "Фоновые проверки уведомлений и автоматических отчётов временно "
            "приостановлены.\n\n"
            "Создайте новый API-ключ и откройте:\n"
            "<b>⚙️ Настройки → 🔐 API и подключение → 🔌 Обновить API-ключ</b>\n\n"
            "Магазины и настройки сохранятся. Сразу после успешной проверки "
            "нового ключа бот автоматически возобновит работу.\n\n"
            f"Если ключ не заменить, следующая автоматическая проверка: <b>{retry_text}</b>."
        )

    if access_kind == "shop_unavailable":
        if uz:
            return (
                f"🏪 <b>{shop_id} do‘koni joriy API-kalit uchun mavjud emas</b>\n\n"
                "Fon tekshiruvlari faqat shu do‘kon uchun to‘xtatildi. Boshqa "
                "mavjud do‘konlar ishlashda davom etadi.\n\n"
                "API-kalitni yangilang yoki <b>⚙️ Sozlamalar → 🏪 Do‘konlar</b> "
                "bo‘limida mavjud do‘konlar ro‘yxatini yangilang.\n\n"
                "Kirish qayta paydo bo‘lsa, bot ishni avtomatik davom ettiradi.\n"
                f"Keyingi avtomatik tekshiruv: <b>{retry_text}</b>."
            )
        return (
            f"🏪 <b>Магазин {shop_id} недоступен текущему API-ключу</b>\n\n"
            "Фоновые проверки приостановлены только для этого магазина. Другие "
            "доступные магазины продолжат работать.\n\n"
            "Обновите API-ключ или откройте <b>⚙️ Настройки → 🏪 Магазины</b>, "
            "чтобы обновить список доступных магазинов.\n\n"
            "Когда доступ появится, бот автоматически возобновит работу.\n"
            f"Следующая автоматическая проверка: <b>{retry_text}</b>."
        )

    if uz:
        return (
            f"⛔ <b>Uzum {shop_id} do‘koniga fon kirishini taqiqladi</b>\n\n"
            "Tekshiruvlar faqat shu do‘kon uchun vaqtincha to‘xtatildi. API-kalit "
            "huquqlarini tekshiring yoki kalitni yangilang.\n\n"
            f"Keyingi avtomatik tekshiruv: <b>{retry_text}</b>."
        )
    return (
        f"⛔ <b>Uzum запретил фоновый доступ к магазину {shop_id}</b>\n\n"
        "Проверки временно приостановлены только для этого магазина. Проверьте "
        "права API-ключа или обновите ключ.\n\n"
        f"Следующая автоматическая проверка: <b>{retry_text}</b>."
    )


def _enqueue_access_issue_notifications(
    state: dict[str, Any],
    group: dict[str, Any],
) -> int:
    event_shop_id = (
        0
        if state.get("scope_type") == "token"
        else int(state.get("reported_shop_id") or 0)
    )
    created = 0
    for telegram_id in _access_incident_users(state, group):
        created += int(
            _enqueue_notification(
                "access_issue",
                telegram_id,
                event_shop_id,
                str(state["incident_id"]),
                {
                    "access_kind": str(state["access_kind"]),
                    "reported_shop_id": int(state.get("reported_shop_id") or 0),
                    "next_retry_at": str(state["next_retry_at"]),
                },
            )
        )
    return created


async def _handle_watcher_api_failure(
    watcher: str,
    group: dict[str, Any],
    error: BaseException,
) -> dict[str, Any] | None:
    shop_id = int(group.get("shop_id") or 0)
    telegram_ids = [int(value) for value in group.get("telegram_ids") or []]
    state = _watcher_access_pause(watcher, group, error)
    if state is None:
        _log_watcher_api_failure(
            watcher,
            error,
            shop_id=shop_id,
            telegram_ids=telegram_ids,
        )
        return None

    affected_users = _access_incident_users(state, group)
    if state.get("should_log"):
        scope_label = (
            "all-shops-for-token"
            if state["scope_type"] == "token"
            else f"shop:{int(state.get('reported_shop_id') or 0)}"
        )
        logging.warning(
            "Uzum background access paused scope=%s reason=%s users=%s "
            "next_recheck=%s; snapshots kept",
            scope_label,
            state["access_kind"],
            affected_users,
            state["next_retry_at"],
        )
    queued = _enqueue_access_issue_notifications(state, group)
    if queued:
        await _deliver_pending_notifications()
    return state


async def check_new_sales_once() -> None:
    hourly_users: set[int] = set()
    watcher_name = "Premium finance watcher"
    for group in connected_watch_groups(
        "notify_sales",
        "notify_cancellations",
        access_feature="sales_notifications",
    ):
        if _watcher_access_is_paused(watcher_name, group):
            continue
        shop_id = int(group["shop_id"])
        encrypted_token = group["uzum_token_encrypted"]
        telegram_ids = [int(value) for value in group["telegram_ids"]]
        hourly_users.update(
            telegram_id
            for telegram_id in telegram_ids
            if get_sales_notification_mode(telegram_id) == "hourly"
        )

        try:
            token = cipher.decrypt(encrypted_token)
            client = _uzum_client_for_group(token, group)
            state_by_user = {
                telegram_id: _load_finance_watch_state(telegram_id, shop_id)
                for telegram_id in telegram_ids
            }
            initialized_by_user = {
                telegram_id: _watch_is_initialized(telegram_id, shop_id, "finance")
                for telegram_id in telegram_ids
            }
            known_union: set[str] = set()
            for state in state_by_user.values():
                known_union.update(state.keys())
            baseline_group = not any(initialized_by_user.values())
            recent_rows = await _load_finance_watch_pages(
                client,
                shop_id,
                known_identities=known_union,
                baseline=baseline_group,
            )
            need_cancellations = any(
                has_paid_subscription(telegram_id)
                and product_setting_enabled(telegram_id, "notify_cancellations")
                for telegram_id in telegram_ids
            )
            cancel_rows = (
                await _load_cancel_status_rows(client, shop_id)
                if need_cancellations
                else []
            )

            merged: dict[str, dict[str, Any]] = {}
            for item in recent_rows + cancel_rows:
                identity = finance_identity_key(item)
                current = merged.get(identity)
                if current is None:
                    merged[identity] = item
                    continue
                current_score = (
                    _finance_cancelled_qty(current),
                    _finance_return_qty(current),
                    str(_finance_status(current)),
                )
                item_score = (
                    _finance_cancelled_qty(item),
                    _finance_return_qty(item),
                    str(_finance_status(item)),
                )
                if item_score > current_score:
                    merged[identity] = item
            rows = list(merged.values())
            _watcher_access_resume(watcher_name, group)
        except Exception as error:
            await _handle_watcher_api_failure(watcher_name, group, error)
            await asyncio.sleep(2)
            continue

        now = _utc_now()
        for telegram_id in telegram_ids:
            _save_dashboard_sales_cache(
                telegram_id,
                shop_id,
                recent_rows,
            )
            previous = state_by_user.get(telegram_id, {})
            initialized = initialized_by_user.get(telegram_id, False)
            sales_mode = get_sales_notification_mode(telegram_id)
            cancellations_enabled = (
                has_paid_subscription(telegram_id)
                and product_setting_enabled(
                    telegram_id,
                    "notify_cancellations",
                )
            )

            if not initialized:
                _save_finance_watch_rows(telegram_id, shop_id, rows)
                _set_watch_initialized(telegram_id, shop_id, "finance")
                mark_operational_watcher_initialized(telegram_id, shop_id, "sales")
                logging.info(
                    "Sales watcher initialized user=%s shop=%s rows=%s mode=%s",
                    telegram_id,
                    shop_id,
                    len(rows),
                    sales_mode,
                )
                continue

            new_sales: list[dict[str, Any]] = []
            for item in rows:
                identity = finance_identity_key(item)
                before = previous.get(identity)
                net_qty = _finance_qty(item)
                cancelled_qty = _finance_cancelled_qty(item)
                status = _finance_status(item)

                if before is None:
                    if net_qty > 0:
                        new_sales.append(item)
                    if cancellations_enabled and (
                        cancelled_qty > 0 or _has_cancel_event_status(status)
                    ):
                        _enqueue_notification(
                            "cancel",
                            telegram_id,
                            shop_id,
                            f"{identity}:cancel:{cancelled_qty:g}:{_status_upper(status)}",
                            {"item": item, "cancel_qty": cancelled_qty},
                        )
                    continue

                if cancellations_enabled:
                    previous_cancelled = float(before.get("cancelled_qty") or 0)
                    if cancelled_qty > previous_cancelled:
                        delta = cancelled_qty - previous_cancelled
                        _enqueue_notification(
                            "cancel",
                            telegram_id,
                            shop_id,
                            f"{identity}:cancel:{cancelled_qty:g}:{_status_upper(status)}",
                            {"item": item, "cancel_qty": delta},
                        )
                    elif (
                        _has_cancel_event_status(status)
                        and not _has_cancel_event_status(before.get("status"))
                    ):
                        fallback_qty = (
                            _finance_original_qty(item)
                            if _is_full_cancelled_status(status)
                            else 0.0
                        )
                        _enqueue_notification(
                            "cancel",
                            telegram_id,
                            shop_id,
                            f"{identity}:cancel-status:{_status_upper(status)}",
                            {"item": item, "cancel_qty": fallback_qty},
                        )

            if sales_mode == "hourly":
                enqueue_sales_digest_events(
                    telegram_id,
                    shop_id,
                    new_sales,
                    detected_at=now,
                )
            elif sales_mode == "instant":
                if len(new_sales) > INSTANT_SALE_BURST_LIMIT:
                    direct = new_sales[:INSTANT_SALE_BURST_LIMIT]
                    overflow = new_sales[INSTANT_SALE_BURST_LIMIT:]
                else:
                    direct = new_sales
                    overflow = []
                for item in direct:
                    _enqueue_notification(
                        "sale",
                        telegram_id,
                        shop_id,
                        finance_identity_key(item),
                        {"item": item},
                    )
                if overflow:
                    digest_ids = sorted(finance_identity_key(item) for item in overflow)
                    digest_hash = hashlib.sha256(
                        "|".join(digest_ids).encode("utf-8")
                    ).hexdigest()[:32]
                    _enqueue_notification(
                        "sale_digest",
                        telegram_id,
                        shop_id,
                        f"burst:{digest_hash}",
                        {"summary": _sale_digest_payload(overflow)},
                    )

            # State is written only after notification data is durably stored.
            _save_finance_watch_rows(telegram_id, shop_id, rows)

        await asyncio.sleep(0.2)

    digest_now = _utc_now()
    for telegram_id in sorted(hourly_users):
        await maybe_send_hourly_sales_digest_all_shops(
            telegram_id,
            now=digest_now,
        )

    await _deliver_pending_notifications()


async def _notify_worker_failure(
    name: str,
    error: str,
    restarts: int,
) -> None:
    if restarts not in {1, 3, 5, 10}:
        return
    for owner_id in sorted(all_owner_ids()):
        try:
            await send_bot_message(
                owner_id,
                "🚨 <b>Фоновая задача перезапущена</b>\n\n"
                f"Задача: <code>{escape(name)}</code>\n"
                f"Перезапусков: <b>{restarts}</b>\n"
                f"Ошибка: <code>{escape(redact_sensitive(error, limit=300))}</code>",
                reply_markup=admin_menu_for_user(owner_id),
            )
        except Exception:
            logging.exception(
                "Worker failure alert delivery failed worker=%s owner=%s",
                name,
                owner_id,
            )


async def _persist_worker_state_async(
    name: str,
    state: str,
    details: dict[str, Any],
) -> None:
    try:
        await asyncio.to_thread(
            persist_worker_state,
            db.connect,
            name,
            state,
            details,
        )
    except Exception as error:
        logging.error(
            "Worker state persistence failed worker=%s state=%s error=%s",
            name,
            state,
            type(error).__name__,
        )


def _worker_state_callback(
    name: str,
    state: str,
    details: dict[str, Any],
) -> None:
    try:
        loop = asyncio.get_running_loop()
    except RuntimeError:
        persist_worker_state(db.connect, name, state, details)
        return
    loop.create_task(
        _persist_worker_state_async(name, state, details),
        name=f"worker-state:{name}:{state}",
    )
    if state == "failed":
        loop.create_task(
                _notify_worker_failure(
                    name,
                    str(details.get("error") or "unknown"),
                    int(details.get("restarts") or 0),
                ),
                name=f"worker-alert:{name}",
        )


_BACKGROUND_SUPERVISOR = BackgroundSupervisor(
    state_callback=_worker_state_callback,
    min_backoff=2.0,
    max_backoff=300.0,
)


def _spawn_background_worker(
    factory: Any,
    name: str,
) -> asyncio.Task[Any]:
    return _BACKGROUND_SUPERVISOR.start(name, factory)


def _record_release_install() -> None:
    source_revision = (
        os.getenv("SOURCE_REVISION", "").strip()
        or os.getenv("GIT_COMMIT_SHA", "").strip()
        or "local-build"
    )
    artifact_sha256 = os.getenv("RELEASE_ARTIFACT_SHA256", "").strip() or None
    with db.connect() as conn:
        conn.execute(
            """
            INSERT INTO release_manifest (
                release_version, source_revision, artifact_sha256, installed_at
            ) VALUES (?, ?, ?, ?)
            ON CONFLICT (release_version) DO UPDATE SET
                source_revision = excluded.source_revision,
                artifact_sha256 = COALESCE(
                    excluded.artifact_sha256,
                    release_manifest.artifact_sha256
                )
            """,
            (
                PREMIUM_RELEASE_VERSION,
                source_revision[:200],
                artifact_sha256,
                _dt_to_db(_utc_now()) or "",
            ),
        )
        conn.commit()


async def main() -> None:
    owners = all_owner_ids()
    if not owners:
        raise RuntimeError(
            "No owner role configured. Set OWNER_IDS in BotHost before startup."
        )
    _record_release_install()
    logging.info(
        "PREMIUM_RELEASE_LOADED version=%s base=%s",
        PREMIUM_RELEASE_VERSION,
        APP_BUILD,
    )
    logging.info("DATABASE_READY path=%s wal=%s", DB_PATH, SQLITE_WAL)
    logging.info(
        "RELEASE_HARDENING_LOADED version=%s: finance math + persistent watchers + retry outbox",
        RELEASE_VERSION,
    )
    logging.info(
        "Premium config: sale_interval=%ss watch_pages=%s report_pages=%s drop_pending=%s "
        "API_min_interval=%.2fs cancel_deep_pages=%s cancel_deep_interval=%ss",
        SALE_CHECK_INTERVAL_SECONDS,
        SALE_WATCH_MAX_PAGES,
        FINANCE_REPORT_MAX_PAGES,
        DROP_PENDING_UPDATES,
        UZUM_API_MIN_INTERVAL_SECONDS,
        CANCEL_WATCH_DEEP_SCAN_MAX_PAGES,
        CANCEL_WATCH_DEEP_SCAN_INTERVAL_SECONDS,
    )
    logging.info("PREMIUM_UI_LOADED: compact main menu + guided sections + honest financial wording")
    logging.info("DEMO_FEATURE_GATING_LOADED: sales today + sale alerts + yesterday report")
    logging.info("MANAGEMENT_PDF_LOADED: sales + profit + stock + cancellations + returns + defects")
    logging.info(
        "REPORT_RELIABILITY_R35_LOADED: bundled Unicode fonts + "
        "validated PDF/XLSX + detailed profit PDF"
    )
    logging.info(
        "MENU_CATEGORIES_R36_LOADED: sales + stock + reports + more"
    )
    logging.info(
        "FBS_ORDER_WATCH_R37_LOADED: /v2/fbs/orders page size capped at %s",
        FBS_ORDER_WATCH_PAGE_SIZE,
    )
    logging.info(
        "REVIEW_CONTENT_LOCALE_R38_LOADED: sections + per-request language"
    )
    logging.info(
        "STOCK_AVAILABILITY_R39_LOADED: physical + sellable + unavailable"
    )
    logging.info(
        "ACTIVE_MODERATION_R40_LOADED: active unblocked SKUs remain sellable"
    )
    logging.info(
        "FBS_ORDER_UI_R41_LOADED: explicit FBS labels + client-facing status text"
    )
    logging.info(
        "FBO_EARLIER_SLOT_R42_LOADED: enabled=%s urgent_interval=%ss "
        "single_write_guard=True",
        FBO_RESCHEDULE_ENABLED,
        FBO_SLOT_URGENT_INTERVAL_SECONDS,
    )
    logging.info(
        "AUTO_REVIEW_R43_LOADED: manager_auto_approval=True "
        "review_auto_global=%s generator=local_rules external_ai=False "
        "shop_wide_guard=True",
        REVIEW_AUTO_REPLY_ENABLED,
    )
    logging.info(
        "LOSS_MONITOR_R46_LOADED: historical_fbo_reconciliation=True "
        "invoice_products=per_invoice seller_history_shop_scoped=True "
        "manager_cabinet_fallback=True zero_missing_is_not_authoritative=True "
        "report_pages=%s "
        "request_budget=%s",
        LOSS_REPORT_MAX_PAGES,
        LOSS_REPORT_MAX_REQUESTS,
    )
    logging.info("STABILITY_SECURITY_LOADED: stock routes + watcher settings + safe backup + bounded Excel import")
    logging.info("UZUM_FINANCE_LOADED: purchasePrice-only cost + expense ledger + IKPU audit")
    logging.info("REPORT_RECONCILIATION_LOADED: historical purchasePrice + issued-date + cancelled quantity + tax/ROI")
    logging.info("PROFIT_BRIDGE_LOADED: revenue -> payout -> cost -> tax/expenses -> result")
    logging.info("FINANCE_UI_R18_LOADED: compact renewals + direct tax + Uzum storage + localized expenses")
    logging.info("REPORTS_UI_R19_LOADED: guided dates + summary-first PDF/Excel + neutral branding")
    logging.info("PRODUCT_TITLE_R21_LOADED: Uzum productTitle canonical + distinct variant/SKU")
    logging.info("DELIVERY_GUARD_R21_LOADED: blocked users paused + API failures never shown as zero")
    logging.info("RELEASE_UI_R22_LOADED: sales/profit split + clear action center + compact menus")
    logging.info("CLAIMS_R22_LOADED: encrypted seller profile + automatic loss/defect PDF claims")
    logging.info("SIMPLE_REPORTS_R22_LOADED: neutral Excel/PDF + plain labels + no decorative charts")
    logging.info("DEMO_R23_LOADED: starts after verified connection + clear limits + one-time anti-abuse")
    logging.info("PRODUCT_LOCALE_R23_LOADED: ru-RU/uz-UZ product titles + language-isolated report caches")
    logging.info(
        "ACCESS_CIRCUIT_R24_LOADED: token-wide/shop-specific pause + one notice + %sh recheck",
        UZUM_ACCESS_RECHECK_INTERVAL_SECONDS // 3600,
    )
    logging.info(
        "FBO_PENDING_TOTALS_R25_LOADED: one notice + %smin recheck + exact follow-up",
        FBO_ACCEPTANCE_TOTALS_RECHECK_INTERVAL_SECONDS // 60,
    )
    logging.info(
        "DETAIL_PDF_R26_LOADED: expenses + cancellations/returns + unit economy"
    )
    logging.info(
        "CONNECTION_CHOICE_R34_LOADED: api=True full_requires_personal_api=True "
        "manager_enabled=%s service_phone=%s manager_session=%s approval_required=False",
        STAFF_CONNECT_ENABLED,
        bool(FBO_SERVICE_PHONE),
        bool(fbo_cabinet_session_info().get("configured")),
    )
    logging.info(
        "FBO_SLOT_BOOKING_R34_LOADED: enabled=%s live=%s manager_session=%s interval=%ss",
        FBO_BOOKING_ENABLED,
        FBO_BOOKING_LIVE_ENABLED,
        bool(fbo_cabinet_session_info().get("configured")),
        FBO_SLOT_CHECK_INTERVAL_SECONDS,
    )
    logging.info(
        "CABINET_REVIEWS_R34_LOADED: enabled=%s notifications=%s "
        "manager_session=%s auto_reply_global=%s generator=local_rules "
        "external_ai=False interval=%ss",
        CABINET_REVIEWS_ENABLED,
        REVIEW_NOTIFICATIONS,
        bool(fbo_cabinet_session_info().get("configured")),
        REVIEW_AUTO_REPLY_ENABLED,
        REVIEW_CHECK_INTERVAL_SECONDS,
    )
    logging.info(
        "CLIENT_UI_R34_LOADED: Today, Products, Reviews and More + "
        "priority review inbox + contextual reply variants"
    )
    logging.info("FBO_ACCEPTANCE_RECONCILIATION_LOADED: invoice/product totals + stale-zero guard")
    logging.info("SELLER_REPORTS_LOADED: daily PDF/Excel + loss/damage claim documents")
    logging.info("LOGISTICS_REMINDERS_LOADED: FBO slots + return paid-storage deadlines")
    logging.info("MULTI_SHOP_NOTIFICATIONS_LOADED: all connected shops + one combined hourly sales digest")
    logging.info("SALES_NOTIFICATION_DEFAULT_LOADED: hourly for all connected shops")
    try:
        pdf_regular_font, pdf_bold_font = _fbo_pdf_font_paths()
        logging.info(
            "PDF_FONT_READY: regular=%s bold=%s",
            pdf_regular_font,
            pdf_bold_font,
        )
    except RuntimeError as error:
        logging.warning("PDF_FONT_MISSING: %s", error)
    logging.info("LEGACY_CANCEL_STATUS_FILTER_SCAN_DISABLED: finance orders are scanned without optional status filters")
    logging.info("SKU_LABELS_INTERFACE_LOADED: official barcode types + PDF SKU labels")
    logging.info("STOCK_TRUTH_LOADED: SKU-level FBO/FBS totals + supply forecast")
    logging.info("PRODUCT_REPORTS_R20_LOADED: stock PDF + product-grouped sales ranking")

    init_language_tables()
    init_product_value_tables()
    init_fbo_booking_tables()
    init_cabinet_review_tables()
    await bot.delete_webhook(drop_pending_updates=DROP_PENDING_UPDATES)

    # Each loop is supervised and restarted with bounded exponential backoff.
    _spawn_background_worker(order_watch_loop, "order_watch")
    _spawn_background_worker(low_stock_watch_loop, "low_stock_watch")
    _spawn_background_worker(out_of_stock_watch_loop, "out_of_stock_watch")
    _spawn_background_worker(sales_watch_loop, "sales_watch")
    if STOCK_CHANGE_NOTIFICATIONS:
        _spawn_background_worker(stock_change_watch_loop, "stock_change_watch")
    _spawn_background_worker(loss_defect_watch_loop, "loss_defect_watch")
    _spawn_background_worker(fbo_acceptance_watch_loop, "fbo_acceptance_watch")
    _spawn_background_worker(
        logistics_reminder_watch_loop,
        "logistics_reminder_watch",
    )
    if FBO_BOOKING_ENABLED:
        _spawn_background_worker(fbo_slot_watch_loop, "fbo_slot_watch")
    _spawn_background_worker(daily_report_loop, "daily_report")
    _spawn_background_worker(trial_lifecycle_loop, "demo_lifecycle")
    if SUBSCRIPTION_REMINDERS:
        _spawn_background_worker(
            subscription_reminder_loop,
            "subscription_reminder",
        )
    _spawn_background_worker(reviews_watch_loop, "reviews_watch")
    _spawn_background_worker(
        broadcast_campaign_worker_loop,
        "broadcast_campaign",
    )
    try:
        await dp.start_polling(bot)
    finally:
        await _BACKGROUND_SUPERVISOR.shutdown()
        await UzumClient.aclose_shared_clients()
        await UzumCabinetClient.aclose_shared_clients()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
