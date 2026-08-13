from __future__ import annotations

import asyncio
import logging
import time
from collections.abc import Mapping, MutableMapping, Sequence
from contextlib import suppress
from html import escape
from io import BytesIO
from typing import Any

import aiogram.types as aiogram_types
from aiogram import Dispatcher, F
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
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


_DIAGNOSTIC_TIMEOUT_SECONDS = 5 * 60
_PROGRESS_INTERVAL_SECONDS = 30
_ADMIN_LOSS_DIAG_LOCKS: dict[tuple[int, int], asyncio.Lock] = {}
_ADMIN_LOSS_DIAG_TASKS: set[asyncio.Task[None]] = set()
_REGISTERED_DISPATCHERS: set[int] = set()
LOGGER = logging.getLogger("admin_loss_diagnostics")


def _integer(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def _safe_text(value: Any, *, limit: int = 180) -> str:
    normalized = " ".join(str(value or "").split())
    if not normalized:
        return "none"
    return escape(normalized[:limit])


def _yes_no(value: Any) -> str:
    return "✅ да" if bool(value) else "❌ нет"


def _items(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value] if value.strip() else []
    if isinstance(value, Sequence):
        return [str(item) for item in value if str(item).strip()]
    return []


def _counts(value: Any) -> str:
    if not isinstance(value, Mapping) or not value:
        return "none"
    parts = []
    for key, count in sorted(value.items(), key=lambda item: str(item[0])):
        normalized = _integer(count)
        if normalized > 0:
            parts.append(f"{key}={normalized}")
    return ", ".join(parts) or "none"


def loss_diagnostic_verdict(
    *,
    lost_skus: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
) -> tuple[str, str]:
    """Return a verdict based only on an authoritative Uzum loss field."""

    truncated = bool(_items(status.get("truncated_filters")))
    source_incomplete = bool(unavailable_filters) or truncated

    if int(lost_skus) > 0:
        if source_incomplete:
            return "warning", "Потери найдены, но проверка завершена частично"
        return "success", "Потери найдены"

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
    history_skip = _safe_text(status.get("history_scan_skipped_reason"))
    cabinet_error = _safe_text(status.get("cabinet_fallback_error"))
    missing_source = _safe_text(status.get("missing_source") or "unavailable")
    diagnostic_rows = status.get("stock_counter_diagnostics")
    snapshot_rows = len(diagnostic_rows) if isinstance(diagnostic_rows, list) else 0

    lines = [
        "🧪 <b>Администраторская диагностика потерь</b>",
        "",
        (
            f"🏪 Магазин: <b>{escape(str(shop_title or '—'))}</b> "
            f"(<code>{int(shop_id)}</code>)"
        ),
        (
            f"👤 Подключение: <code>{int(owner_id)}</code> · "
            f"{escape(str(owner_label or '—'))}"
        ),
        f"⏱ Время проверки: <b>{max(0.0, float(elapsed_seconds)):.1f} сек.</b>",
        "",
        f"{verdict_icon} <b>{escape(verdict)}</b>",
        (
            "• Подтверждено Uzum: "
            f"<b>{_integer(lost_skus)}</b> SKU · "
            f"<b>{_integer(lost_units)}</b> ед."
        ),
        f"• Строк клиентского результата: <b>{_integer(merged_rows)}</b>",
        "",
        "<b>Авторитетный источник:</b>",
        (
            "• Используется только положительный <code>quantityMissing</code>, "
            "полученный непосредственно от Uzum."
        ),
        (
            f"• Поле присутствует: {_yes_no(status.get('missing_field_present'))} · "
            f"пригодные значения: {_yes_no(status.get('missing_data_available'))} · "
            f"источник: <code>{missing_source}</code>"
        ),
        "",
        "<b>Отброшенные расчёты:</b>",
        (
            "• Текущие счётчики SKU: модель не поддерживается "
            f"{_yes_no(status.get('stock_balance_model_supported'))}."
        ),
        (
            "• Проверено строк счётчиков: "
            f"<b>{_integer(status.get('stock_balance_rows_scanned'))}</b> · "
            "несовместимых с формулой: "
            f"<b>{_integer(status.get('stock_balance_inconsistent_rows'))}</b>."
        ),
        (
            "• Расчётные разрывы исключены из потерь: "
            f"<b>{_integer(status.get('stock_balance_untrusted_gap_rows'))}</b> SKU · "
            f"<b>{_integer(status.get('stock_balance_untrusted_gap_units'))}</b> ед."
        ),
        (
            "• Причины несовместимости: <code>"
            + _safe_text(
                _counts(status.get("stock_balance_reason_counts")),
                limit=500,
            )
            + "</code>"
        ),
        (
            "• Историческая формула: модель не поддерживается "
            f"{_yes_no(status.get('history_model_supported'))} · "
            f"скан пропущен: <code>{history_skip}</code>"
        ),
        (
            "• Причина: принятые накладные и текущие счётчики Uzum "
            "не являются сопоставимым пожизненным балансом."
        ),
        "",
        "<b>Автономный снимок:</b>",
        (
            f"• SKU в приложенном Excel: <b>{snapshot_rows}</b>. "
            "Файл содержит идентификаторы, исходные счётчики и причины "
            "отбраковки формулы."
        ),
        (
            "• Менеджерский режим: "
            f"{_yes_no(status.get('manager_connection_enabled'))}"
        ),
        "",
        f"Код ограничения истории: <code>{history_error}</code>",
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
    if isinstance(value, (int, float)):
        return value
    text = str(value)
    if text.startswith(("=", "+", "-", "@")):
        return "'" + text
    return text


def build_admin_loss_diagnostic_workbook(
    *,
    shop_id: int,
    shop_title: str,
    owner_id: int,
    status: Mapping[str, Any],
) -> bytes:
    """Build an admin-only, formula-free per-SKU source snapshot."""

    workbook = Workbook()
    worksheet = workbook.active
    if worksheet is None:  # pragma: no cover - openpyxl always creates one
        worksheet = workbook.create_sheet("SKU audit")
    worksheet.title = "SKU audit"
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
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.row_dimensions[1].height = 30
    widths = {
        "A": 24,
        "B": 14,
        "C": 14,
        "D": 20,
        "E": 20,
        "F": 42,
        "G": 28,
        "X": 34,
        "Z": 22,
    }
    for column, width in widths.items():
        worksheet.column_dimensions[column].width = width
    for column in range(8, 26):
        letter = get_column_letter(column)
        if letter not in widths:
            worksheet.column_dimensions[letter].width = 18

    metadata = workbook.create_sheet("Статус")
    metadata.append(["Параметр", "Значение"])
    metadata_rows = [
        ("Shop ID", int(shop_id)),
        ("Магазин", shop_title or "—"),
        ("Владелец подключения", int(owner_id)),
        ("SKU в снимке", len(rows)),
        ("Источник потерь", "positive quantityMissing only"),
        (
            "quantityMissing пригоден",
            bool(status.get("missing_data_available")),
        ),
        (
            "Модель текущего баланса поддерживается",
            bool(status.get("stock_balance_model_supported")),
        ),
        (
            "Историческая модель поддерживается",
            bool(status.get("history_model_supported")),
        ),
        (
            "Исторический скан пропущен",
            status.get("history_scan_skipped_reason") or "",
        ),
        ("Код истории", status.get("history_error") or ""),
        (
            "Важно",
            (
                "Расчётные gap/accounted приведены только для диагностики и "
                "не являются потерями."
            ),
        ),
    ]
    for key, value in metadata_rows:
        metadata.append([key, _excel_cell(value)])
    for cell in metadata[1]:
        cell.fill = header_fill
        cell.font = header_font
    metadata.column_dimensions["A"].width = 44
    metadata.column_dimensions["B"].width = 90
    metadata.freeze_panes = "A2"

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def _allowed(runtime: Mapping[str, Any], actor_id: int) -> bool:
    has_permission = runtime["has_admin_permission"]
    return bool(
        has_permission(actor_id, "health.view")
        and has_permission(actor_id, "connections.view")
    )


def _targets(
    runtime: Mapping[str, Any],
    shop_id: int,
    *,
    owner_id: int | None = None,
) -> list[dict[str, Any]]:
    with runtime["db"].connect() as connection:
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


def _owner_label(target: Mapping[str, Any]) -> str:
    username = str(target.get("username") or "").strip().lstrip("@")
    first_name = str(target.get("first_name") or "").strip()
    parts = [f"@{username}"] if username else []
    if first_name:
        parts.append(first_name)
    return " · ".join(parts) or "без имени"


def _retry_markup(shop_id: int, owner_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🔄 Повторить диагностику",
                    callback_data=f"admin_loss_diag:{int(shop_id)}:{int(owner_id)}",
                )
            ]
        ]
    )


async def _send_snapshot(
    message: Any,
    *,
    shop_id: int,
    content: bytes,
) -> bool:
    answer_document: Any = getattr(message, "answer_document", None)
    if not callable(answer_document):
        return False
    buffered_input_file = getattr(aiogram_types, "BufferedInputFile", None)
    if not callable(buffered_input_file):
        return False
    filename = f"loss_diagnostic_{int(shop_id)}.xlsx"
    delivery: Any = answer_document(
        buffered_input_file(content, filename=filename),
        caption=(
            "📎 Исходный снимок SKU для администратора. Расчётные колонки "
            "помечены как диагностические и не считаются потерями."
        ),
    )
    await delivery
    return True


async def _prompt(
    runtime: Mapping[str, Any],
    message: Message,
    state: FSMContext,
    actor_id: int,
) -> None:
    await state.set_state(AdminLossDiagnosticStates.waiting_for_shop_id)
    await runtime["answer_message"](
        message,
        "🧪 <b>Диагностика потерь</b>\n\n"
        "Отправьте Shop ID цифрами, например: <code>41000</code>.\n"
        "Бот проверит подтверждённые поля Uzum и приложит Excel со всеми "
        "исходными счётчиками SKU. Клиенту ничего не отправляется.",
        reply_markup=runtime["cancel_input_menu_for_user"](actor_id),
    )


async def _progress(
    runtime: Mapping[str, Any],
    message: Any,
    *,
    actor_id: int,
    owner_id: int,
    shop_id: int,
    started: float,
) -> None:
    while True:
        await asyncio.sleep(_PROGRESS_INTERVAL_SECONDS)
        elapsed_seconds = max(0.0, time.monotonic() - started)
        elapsed_label = (
            f"{int(elapsed_seconds)} сек."
            if elapsed_seconds < 60
            else f"{max(1, int(elapsed_seconds // 60))} мин."
        )
        LOGGER.info(
            "Admin loss diagnostic in progress actor=%s owner=%s shop=%s "
            "elapsed_seconds=%.1f stage=catalog_source_audit",
            actor_id,
            owner_id,
            shop_id,
            elapsed_seconds,
        )
        try:
            await runtime["answer_message"](
                message,
                f"⏳ Диагностика магазина <code>{int(shop_id)}</code> "
                f"продолжается уже <b>{elapsed_label}</b>\n"
                "Сейчас завершается проверка каталога и менеджерского "
                "источника. Результат и Excel-снимок придут сюда "
                "автоматически.\n\n"
                "Клиенту сообщения не отправляются.",
            )
        except asyncio.CancelledError:
            raise
        except Exception:
            LOGGER.warning(
                "Admin loss diagnostic progress notice failed "
                "actor=%s owner=%s shop=%s",
                actor_id,
                owner_id,
                shop_id,
                exc_info=True,
            )
            return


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
    message: Any,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
) -> None:
    task = asyncio.create_task(
        _run(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=shop_id,
            requested_owner_id=requested_owner_id,
        ),
        name=f"admin-loss-diagnostic-{int(actor_id)}-{int(shop_id)}",
    )
    _ADMIN_LOSS_DIAG_TASKS.add(task)
    task.add_done_callback(_finish_scheduled)


async def _run(
    runtime: Mapping[str, Any],
    message: Any,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
) -> None:
    answer_message = runtime["answer_message"]
    admin_menu = runtime["admin_menu_for_user"]
    targets = _targets(runtime, int(shop_id), owner_id=requested_owner_id)

    if not targets:
        suffix = (
            f" у пользователя <code>{int(requested_owner_id)}</code>"
            if requested_owner_id is not None
            else ""
        )
        await answer_message(
            message,
            f"❌ Магазин <code>{int(shop_id)}</code>{suffix} не найден "
            "среди сохранённых API-подключений.",
            reply_markup=admin_menu(actor_id),
        )
        return

    if len(targets) > 1 and requested_owner_id is None:
        choices = []
        for target in targets[:20]:
            target_owner_id = int(target["telegram_id"])
            choices.append(
                f"• <code>{target_owner_id}</code> · "
                f"{escape(_owner_label(target))}\n"
                f"  <code>/loss_diag {int(shop_id)} {target_owner_id}</code>"
            )
        await answer_message(
            message,
            "⚠️ Этот Shop ID сохранён у нескольких пользователей. "
            "Выберите нужное подключение:\n\n"
            + "\n".join(choices),
            reply_markup=admin_menu(actor_id),
        )
        return

    target = targets[0]
    owner_id = int(target["telegram_id"])
    lock_key = (owner_id, int(shop_id))
    lock = _ADMIN_LOSS_DIAG_LOCKS.setdefault(lock_key, asyncio.Lock())
    if lock.locked():
        await answer_message(
            message,
            "⏳ Диагностика этого магазина уже выполняется. Дождитесь результата.",
            reply_markup=admin_menu(actor_id),
        )
        return

    async with lock:
        await answer_message(
            message,
            f"⏳ Проверка магазина <code>{int(shop_id)}</code> запущена "
            "в фоновом режиме. Можно продолжать пользоваться ботом.\n\n"
            "Обычно проверка занимает меньше минуты; предельное время — "
            "5 минут. Итог и Excel-снимок появятся здесь автоматически.",
            reply_markup=admin_menu(actor_id),
        )
        started = time.monotonic()
        progress_task = asyncio.create_task(
            _progress(
                runtime,
                message,
                actor_id=actor_id,
                owner_id=owner_id,
                shop_id=int(shop_id),
                started=started,
            ),
            name=f"admin-loss-progress-{actor_id}-{owner_id}-{int(shop_id)}",
        )
        try:
            client = runtime["get_uzum_for_user"](owner_id)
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
            lost_rows = [row for row in rows if quantity(row, "missing") > 0]
            lost_units = sum(quantity(row, "missing") for row in lost_rows)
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
            snapshot = build_admin_loss_diagnostic_workbook(
                shop_id=int(shop_id),
                shop_title=str(target.get("shop_title") or "—"),
                owner_id=owner_id,
                status=status,
            )
            snapshot_rows_value = status.get("stock_counter_diagnostics")
            snapshot_rows = (
                len(snapshot_rows_value)
                if isinstance(snapshot_rows_value, list)
                else 0
            )
            runtime["access_control"].audit(
                actor_id=actor_id,
                action="loss.diagnostic",
                target_type="shop",
                target_id=str(int(shop_id)),
                details={
                    "owner_id": owner_id,
                    "lost_skus": len(lost_rows),
                    "lost_units": lost_units,
                    "history_authoritative": bool(
                        status.get("history_authoritative")
                    ),
                    "history_error": str(status.get("history_error") or ""),
                    "snapshot_rows": snapshot_rows,
                    "unavailable_filters": list(unavailable_filters),
                },
            )
            LOGGER.info(
                "Admin loss diagnostic completed actor=%s owner=%s shop=%s "
                "lost_skus=%s lost_units=%s snapshot_rows=%s "
                "stock_model_supported=%s history_model_supported=%s "
                "balance_reasons=%s history_error=%s",
                actor_id,
                owner_id,
                shop_id,
                len(lost_rows),
                lost_units,
                snapshot_rows,
                bool(status.get("stock_balance_model_supported")),
                bool(status.get("history_model_supported")),
                _counts(status.get("stock_balance_reason_counts")),
                str(status.get("history_error") or "none"),
            )
            await answer_message(
                message,
                text,
                reply_markup=_retry_markup(int(shop_id), owner_id),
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
                "Admin loss diagnostic timed out actor=%s owner=%s shop=%s",
                actor_id,
                owner_id,
                shop_id,
            )
            await answer_message(
                message,
                "❌ Диагностика не завершилась за 5 минут. "
                "Клиенту сообщения не отправлялись. Повторите проверку позже.",
                reply_markup=_retry_markup(int(shop_id), owner_id),
            )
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
            safe_error = escape(runtime["redact_sensitive"](error, limit=180))
            await answer_message(
                message,
                "❌ <b>Диагностика не выполнена</b>\n\n"
                f"Ошибка: <code>{escape(type(error).__name__)}</code>"
                f"{status_text}\n"
                f"Детали: <code>{safe_error}</code>\n\n"
                "Клиенту сообщения не отправлялись.",
                reply_markup=_retry_markup(int(shop_id), owner_id),
            )
        finally:
            progress_task.cancel()
            with suppress(asyncio.CancelledError):
                await progress_task
            _ADMIN_LOSS_DIAG_LOCKS.pop(lock_key, None)


def register_admin_loss_diagnostics(
    runtime: MutableMapping[str, Any],
) -> None:
    """Register handlers early while resolving later main.py functions lazily."""

    dispatcher = runtime["dp"]
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    dispatcher_key = id(dispatcher)
    if dispatcher_key in _REGISTERED_DISPATCHERS:
        return
    _REGISTERED_DISPATCHERS.add(dispatcher_key)
    LOGGER.info(
        "LOSS_DIAGNOSTICS_R62_LOADED: explicit quantityMissing only + "
        "unsupported ledger formulas disabled + admin SKU workbook"
    )

    @dispatcher.message(Command("loss_diag"))
    async def command(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        if not _allowed(runtime, actor_id):
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return

        args = runtime["parse_args"](message.text or "").split()
        if not args:
            await _prompt(runtime, message, state, actor_id)
            return
        if (
            len(args) > 2
            or not args[0].isdigit()
            or (len(args) == 2 and not args[1].isdigit())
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

    @dispatcher.message(
        F.text.in_({"🧪 Диагностика потерь", "🧪 Yo‘qotish diagnostikasi"})
    )
    async def button(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        if not _allowed(runtime, actor_id):
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return
        await _prompt(runtime, message, state, actor_id)

    @dispatcher.message(AdminLossDiagnosticStates.waiting_for_shop_id, F.text)
    async def shop_input(message: Message, state: FSMContext) -> None:
        actor_id = runtime["upsert_from_message"](message)
        if not _allowed(runtime, actor_id):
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
    async def retry(callback: CallbackQuery) -> None:
        actor_id = int(callback.from_user.id) if callback.from_user else 0
        if not _allowed(runtime, actor_id):
            await callback.answer("Недостаточно прав", show_alert=True)
            return
        parts = str(callback.data or "").split(":")
        if len(parts) != 3 or not parts[1].isdigit() or not parts[2].isdigit():
            await callback.answer("Некорректная команда", show_alert=True)
            return
        await callback.answer("Запускаю диагностику")
        if callback.message:
            _schedule(
                runtime,
                callback.message,
                actor_id=actor_id,
                shop_id=int(parts[1]),
                requested_owner_id=int(parts[2]),
            )
