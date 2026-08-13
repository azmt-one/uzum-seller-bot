from __future__ import annotations

import asyncio
import logging
import time
from collections.abc import Mapping, MutableMapping, Sequence
from contextlib import suppress
from html import escape
from typing import Any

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


class AdminLossDiagnosticStates(StatesGroup):
    waiting_for_shop_id = State()


_DIAGNOSTIC_TIMEOUT_SECONDS = 30 * 60
_PROGRESS_INTERVAL_SECONDS = 2 * 60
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


def _error_present(value: Any) -> bool:
    return str(value or "").strip().lower() not in {"", "none", "null"}


def loss_diagnostic_verdict(
    *,
    lost_skus: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
) -> tuple[str, str]:
    """Return a conservative verdict: an incomplete zero is never called healthy."""

    truncated = bool(_items(status.get("truncated_filters")))
    source_incomplete = bool(unavailable_filters) or truncated
    balance_rows = _integer(status.get("stock_balance_rows_scanned"))
    balance_complete = _integer(status.get("stock_balance_complete_rows"))
    balance_inconsistent = _integer(
        status.get("stock_balance_inconsistent_rows")
    )
    balance_conflicts = _integer(
        status.get("stock_balance_duplicate_conflicts")
    )
    balance_full = bool(
        balance_rows > 0
        and balance_complete == balance_rows
        and balance_inconsistent == 0
        and balance_conflicts == 0
    )
    history_accepted = _integer(
        status.get("history_accepted_skus")
        or status.get("history_current_skus")
    )
    history_complete = _integer(status.get("history_complete_skus"))
    history_scope_complete = bool(
        status.get("history_scope_complete")
        if "history_scope_complete" in status
        else history_accepted > 0 and history_complete >= history_accepted
    )
    history_full = bool(
        status.get("history_authoritative")
        and history_scope_complete
        and not _error_present(status.get("history_error"))
        and history_accepted > 0
        and history_complete >= history_accepted
    )

    if int(lost_skus) > 0:
        if source_incomplete:
            return "warning", "Потери найдены, но проверка завершена частично"
        return "success", "Потери найдены"

    if (
        _integer(status.get("history_diagnostic_rows")) > 0
        or _integer(status.get("stock_balance_candidate_rows")) > 0
    ):
        return (
            "warning",
            "Расчётные расхождения найдены, но подтверждение неполное",
        )

    if (balance_full or history_full) and not source_incomplete:
        return "success", "Полная проверка завершена: потери не обнаружены"

    return (
        "failure",
        "Нулевой результат недостоверен: проверка охватывает не все SKU",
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
    cabinet_error = _safe_text(status.get("cabinet_fallback_error"))
    missing_source = _safe_text(status.get("missing_source") or "unavailable")
    unmatched_samples = _items(status.get("history_unmatched_samples"))
    invoice_unmatched_samples = _items(
        status.get("history_invoice_unmatched_samples")
    )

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
        f"• Потерянных SKU: <b>{_integer(lost_skus)}</b>",
        f"• Потерянных единиц: <b>{_integer(lost_units)}</b>",
        f"• Строк после объединения: <b>{_integer(merged_rows)}</b>",
        "",
        "<b>Источники и полнота:</b>",
        (
            "• Формула баланса: <code>created − (sold − returned + stock)</code> "
            f"· версия <b>{_integer(status.get('stock_balance_formula_version'))}</b>"
        ),
        (
            f"• quantityMissing: <b>{missing_source}</b> · "
            f"доступен {_yes_no(status.get('missing_data_available'))}"
        ),
        (
            "• Источники истории загружены "
            f"{_yes_no(status.get('history_sources_loaded'))} · "
            f"полная сверка {_yes_no(status.get('history_authoritative'))}"
        ),
        (
            "• Движения: накладных "
            f"<b>{_integer(status.get('history_invoices'))}</b> · возвратов "
            f"<b>{_integer(status.get('history_returns'))}</b> · FBS/DBS "
            f"<b>{_integer(status.get('history_fbs_orders'))}</b> · финансы "
            f"<b>{_integer(status.get('history_finance_orders'))}</b>"
        ),
        (
            "• Текущий каталог: SKU "
            f"<b>{_integer(status.get('history_current_skus'))}</b> · "
            "принято по FBO <b>"
            f"{_integer(status.get('history_accepted_skus'))}</b> · "
            "полностью сверено <b>"
            f"{_integer(status.get('history_complete_skus'))}</b>"
        ),
        (
            "• SKU из принятых накладных без сопоставления: "
            f"<b>{_integer(status.get('history_missing_invoice_skus'))}</b> · "
            "старых удалённых SKU <b>"
            f"{_integer(status.get('history_orphan_invoice_skus'))}</b>"
        ),
        (
            "• Подтверждённые кандидаты: "
            f"<b>{_integer(status.get('history_candidate_rows'))}</b> SKU · "
            f"<b>{_integer(status.get('history_candidate_units'))}</b> ед."
        ),
        (
            "• Расчётные расхождения до проверки полноты: "
            f"<b>{_integer(status.get('history_diagnostic_rows'))}</b> SKU · "
            f"<b>{_integer(status.get('history_diagnostic_units'))}</b> ед."
        ),
        (
            "• Несопоставленных актуальных списаний: "
            f"<b>{_integer(status.get('history_unmatched_outbound_rows'))}</b> · "
            "старых SKU пропущено "
            f"<b>{_integer(status.get('history_orphan_outbound_rows'))}</b>"
        ),
        (
            "• Баланс FBO: строк "
            f"<b>{_integer(status.get('stock_balance_rows_scanned'))}</b> · "
            f"полных <b>{_integer(status.get('stock_balance_complete_rows'))}</b> · "
            "расхождений "
            f"<b>{_integer(status.get('stock_balance_inconsistent_rows'))}</b>"
        ),
        (
            "• Причины баланса: <code>"
            + _safe_text(
                _counts(status.get("stock_balance_reason_counts")),
                limit=500,
            )
            + "</code>"
        ),
        (
            "• Кандидаты по балансу FBO: "
            f"<b>{_integer(status.get('stock_balance_candidate_rows'))}</b> SKU · "
            f"<b>{_integer(status.get('stock_balance_candidate_units'))}</b> ед."
        ),
        (
            "• Менеджерский режим: "
            f"{_yes_no(status.get('manager_connection_enabled'))}"
        ),
        "",
        f"Ошибка истории: <code>{history_error}</code>",
        "Причины исторической сверки: <code>"
        + _safe_text(
            _counts(status.get("history_balance_reason_counts")),
            limit=500,
        )
        + "</code>",
        "Примеры накладных без сопоставления: <code>"
        + _safe_text(
            "; ".join(invoice_unmatched_samples)
            if invoice_unmatched_samples
            else "none",
            limit=500,
        )
        + "</code>",
        "Примеры несопоставленных: <code>"
        + _safe_text(
            "; ".join(unmatched_samples) if unmatched_samples else "none",
            limit=500,
        )
        + "</code>",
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
        "Проверка выполняется от имени сохранённого подключения, "
        "но клиенту ничего не отправляется.",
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
        elapsed_minutes = max(1, int(elapsed_seconds // 60))
        LOGGER.info(
            "Admin loss diagnostic in progress actor=%s owner=%s shop=%s "
            "elapsed_seconds=%.1f stage=full_fbo_history",
            actor_id,
            owner_id,
            shop_id,
            elapsed_seconds,
        )
        try:
            await runtime["answer_message"](
                message,
                f"⏳ Диагностика магазина <code>{int(shop_id)}</code> "
                f"продолжается уже <b>{elapsed_minutes} мин.</b>\n"
                "Сейчас загружается полная история FBO: накладные, возвраты, "
                "FBS/DBS и финансы. Результат придёт сюда автоматически.\n\n"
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
            "Полная история может загружаться до 30 минут; каждые 2 минуты "
            "я буду присылать статус, а итог появится здесь автоматически.",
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
                    "unavailable_filters": list(unavailable_filters),
                },
            )
            LOGGER.info(
                "Admin loss diagnostic completed actor=%s owner=%s shop=%s "
                "lost_skus=%s lost_units=%s authoritative=%s "
                "balance_formula_version=%s balance_reasons=%s "
                "history_accepted=%s history_complete=%s history_inconsistent=%s "
                "invoice_unmatched=%s invoice_orphans=%s history_error=%s",
                actor_id,
                owner_id,
                shop_id,
                len(lost_rows),
                lost_units,
                bool(status.get("history_authoritative")),
                _integer(status.get("stock_balance_formula_version")),
                _counts(status.get("stock_balance_reason_counts")),
                _integer(status.get("history_accepted_skus")),
                _integer(status.get("history_complete_skus")),
                _integer(status.get("history_inconsistent_skus")),
                _integer(status.get("history_missing_invoice_skus")),
                _integer(status.get("history_orphan_invoice_skus")),
                str(status.get("history_error") or "none"),
            )
            await answer_message(
                message,
                text,
                reply_markup=_retry_markup(int(shop_id), owner_id),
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
                "❌ Диагностика не завершилась за 30 минут. "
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
