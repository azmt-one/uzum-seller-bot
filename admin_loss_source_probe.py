from __future__ import annotations

"""Admin-only command registration for R102-R107 historical source probes."""

import asyncio
import logging
from collections.abc import Mapping
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.admin_warehouse_expenses_probe import register_admin_warehouse_expenses_probe
from app.fbo_cancel_reason_probe import (
    probe_fbo_cancel_reasons,
    render_fbo_cancel_reason_probe,
)
from app.finance_expense_probe import (
    probe_finance_expenses,
    render_finance_expenses,
)
from app.left_out_report_reader import (
    inspect_ready_left_out_reports,
    render_left_out_structure,
)
from app.loss_report_link_probe import (
    probe_left_out_file_metadata,
    render_left_out_file_metadata,
)
from app.loss_source_probe import probe_existing_historical_sources, render_probe_text

LOGGER = logging.getLogger("admin_loss_source_probe")
_REGISTERED_DISPATCHERS: set[int] = set()


async def _allowed(runtime: Mapping[str, Any], actor_id: int) -> bool:
    access_check = runtime.get("loss_diag_allowed")
    if callable(access_check):
        value = access_check(int(actor_id))
        if hasattr(value, "__await__"):
            return bool(await value)
        return bool(value)
    access = runtime.get("admin_access")
    if access is not None and hasattr(access, "has"):
        return bool(await asyncio.to_thread(access.has, int(actor_id)))
    admin_ids = runtime.get("ADMIN_IDS") or runtime.get("admin_ids") or ()
    return int(actor_id) in {int(value) for value in admin_ids if str(value).isdigit()}


def _candidate_owner_ids(runtime: Mapping[str, Any], shop_id: int) -> list[int]:
    resolver = runtime.get("loss_diag_targets")
    if not callable(resolver):
        return []
    try:
        targets = resolver(int(shop_id), manager_only=True)
    except TypeError:
        targets = resolver(int(shop_id))
    except Exception:
        return []
    result: list[int] = []
    for row in targets or ():
        if not isinstance(row, Mapping):
            continue
        try:
            owner_id = int(row.get("telegram_id") or 0)
        except (TypeError, ValueError, OverflowError):
            continue
        if owner_id > 0:
            result.append(owner_id)
    return list(dict.fromkeys(result))


def _manager_access_owner(runtime: Mapping[str, Any], shop_id: int) -> int | None:
    checker = runtime.get("cabinet_loss_access_enabled_for_shop")
    if not callable(checker):
        return None
    for owner_id in _candidate_owner_ids(runtime, int(shop_id)):
        try:
            if checker(int(owner_id), int(shop_id)):
                return int(owner_id)
        except Exception:
            continue
    return None


async def _resolve_context(
    runtime: Mapping[str, Any],
    message: Message,
    *,
    command_name: str,
) -> tuple[Any, Any, int, int, int] | None:
    upsert = runtime.get("upsert_from_message")
    answer = runtime.get("answer_message")
    if not callable(upsert) or not callable(answer):
        return None

    actor_id = int(await asyncio.to_thread(upsert, message))
    if not await _allowed(runtime, actor_id):
        await answer(message, "Недостаточно прав.")
        return None

    raw_text = str(message.text or "").strip()
    args = raw_text.split()[1:]
    if len(args) != 1 or not args[0].isdigit() or int(args[0]) <= 0:
        await answer(message, f"Формат: <code>/{command_name} SHOP_ID</code>.")
        return None

    shop_id = int(args[0])
    owner_id = await asyncio.to_thread(_manager_access_owner, runtime, shop_id)
    if owner_id is None:
        await answer(
            message,
            "❌ Для этого магазина нет подтверждённого manager-доступа.",
        )
        return None

    get_cabinet = runtime.get("get_fbo_cabinet_client")
    cabinet = get_cabinet() if callable(get_cabinet) else None
    if cabinet is None:
        await answer(message, "❌ Менеджерская сессия Uzum недоступна.")
        return None

    return answer, cabinet, actor_id, shop_id, owner_id


def register_admin_loss_source_probe(runtime: Mapping[str, Any]) -> None:
    dispatcher = runtime.get("dp")
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    marker = id(dispatcher)
    if marker in _REGISTERED_DISPATCHERS:
        return
    _REGISTERED_DISPATCHERS.add(marker)

    @dispatcher.message(Command("loss_source_probe"))
    async def loss_source_probe_command(message: Message) -> None:
        resolved = await _resolve_context(runtime, message, command_name="loss_source_probe")
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "🔎 Проверяю исторические FBO-источники Uzum: LEFT_OUT reports, "
            "возвраты/вывозы и finance. FBS/DBS не запрашиваются.",
        )
        try:
            result = await probe_existing_historical_sources(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_SOURCE_PROBE_R102_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Probe не завершён: один из источников Uzum недоступен. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Нулевой результат не сформирован.",
            )
            return
        LOGGER.info(
            "LOSS_SOURCE_PROBE_R102 shop=%s owner=%s left_out=%s returns=%s "
            "finance=%s fbs_dbs_requests=0 read_only=True",
            shop_id,
            owner_id,
            int(result.get("reports", {}).get("matched_rows") or 0),
            int(result.get("returns", {}).get("headers") or 0),
            int(result.get("finance", {}).get("rows") or 0),
        )
        await answer(message, render_probe_text(result))

    @dispatcher.message(Command("loss_source_report_host"))
    async def loss_source_report_host_command(message: Message) -> None:
        resolved = await _resolve_context(runtime, message, command_name="loss_source_report_host")
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "🧾 Проверяю только метаданные готовых LEFT_OUT-файлов Uzum. "
            "Файлы не скачиваются, signed URL не выводятся.",
        )
        try:
            result = await probe_left_out_file_metadata(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_REPORT_HOST_R103_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Метаданные LEFT_OUT-файла получить не удалось. "
                f"Тип ошибки: <code>{type(error).__name__}</code>.",
            )
            return
        LOGGER.info(
            "LOSS_REPORT_HOST_R103 shop=%s owner=%s reports=%s downloads=0 "
            "signed_links_exposed=False",
            shop_id,
            owner_id,
            len(result.get("reports") or []),
        )
        await answer(message, render_left_out_file_metadata(result))

    @dispatcher.message(Command("loss_source_report_read"))
    async def loss_source_report_read_command(message: Message) -> None:
        resolved = await _resolve_context(runtime, message, command_name="loss_source_report_read")
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "📦 Читаю структуру готовых LEFT_OUT XLSX только с подтверждённого "
            "хранилища Uzum. Manager Authorization/Cookie в файловый запрос не "
            "передаются; строки товаров и signed URL не выводятся.",
        )
        try:
            result = await inspect_ready_left_out_reports(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_REPORT_READ_R104_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ LEFT_OUT XLSX не удалось безопасно прочитать. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Клиентский реестр потерь не изменён.",
            )
            return
        LOGGER.info(
            "LOSS_REPORT_READ_R104 shop=%s owner=%s ready=%s downloaded=%s "
            "host_allowlisted=True auth_forwarded=False redirects=False "
            "row_values_exposed=False fbs_dbs_requests=0 client_state_changed=False",
            shop_id,
            owner_id,
            int(result.get("ready_reports") or 0),
            int(result.get("downloaded_reports") or 0),
        )
        await answer(message, render_left_out_structure(result))

    @dispatcher.message(Command("loss_source_cancel_probe"))
    async def loss_source_cancel_probe_command(message: Message) -> None:
        resolved = await _resolve_context(runtime, message, command_name="loss_source_cancel_probe")
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "🧭 Проверяю историю отмен finance на признаки отсутствия/недостачи. "
            "FBS/DBS order API не вызывается; строки без доказанной схемы FBO "
            "останутся недоказанными.",
        )
        try:
            result = await probe_fbo_cancel_reasons(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_CANCEL_REASON_R105_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Историю причин отмены проверить не удалось. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Клиентский реестр потерь не изменён.",
            )
            return
        LOGGER.info(
            "LOSS_CANCEL_REASON_R105 shop=%s owner=%s rows=%s explicit_fbo=%s "
            "unknown_scheme=%s ignored_non_fbo=%s fbs_dbs_order_requests=0 "
            "client_state_changed=False",
            shop_id,
            owner_id,
            int(result.get("total_rows") or 0),
            int(result.get("explicit_fbo_rows") or 0),
            int(result.get("unknown_scheme_rows") or 0),
            int(result.get("ignored_non_fbo_rows") or 0),
        )
        await answer(message, render_fbo_cancel_reason_probe(result))

    @dispatcher.message(Command("loss_source_expense_probe"))
    async def loss_source_expense_probe_command(message: Message) -> None:
        resolved = await _resolve_context(runtime, message, command_name="loss_source_expense_probe")
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "💳 Проверяю manager finance/expenses на складские списания, недостачи "
            "и компенсации. FBS/DBS order API не вызывается; клиентский реестр "
            "не меняется.",
        )
        try:
            result = await probe_finance_expenses(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_EXPENSE_PROBE_R106_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Finance expenses проверить не удалось. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Клиентский реестр потерь не изменён.",
            )
            return
        LOGGER.info(
            "LOSS_EXPENSE_PROBE_R106 shop=%s owner=%s rows=%s explicit_fbo=%s "
            "unknown_scheme=%s ignored_non_fbo=%s fbs_dbs_order_requests=0 "
            "client_state_changed=False",
            shop_id,
            owner_id,
            int(result.get("total_rows") or 0),
            int(result.get("explicit_fbo_rows") or 0),
            int(result.get("unknown_scheme_rows") or 0),
            int(result.get("ignored_non_fbo_rows") or 0),
        )
        await answer(message, render_finance_expenses(result))

    register_admin_warehouse_expenses_probe(
        runtime,
        resolve_context=_resolve_context,
    )

    LOGGER.info(
        "LOSS_SOURCE_PROBE_R102_LOADED: admin_only=True read_only=True "
        "left_out_reports=True fbo_returns=True finance=True fbs=False dbs=False"
    )
    LOGGER.info(
        "LOSS_REPORT_HOST_R103_LOADED: admin_only=True read_only=True "
        "downloads=0 signed_links_exposed=False"
    )
    LOGGER.info(
        "LOSS_REPORT_READ_R104_LOADED: admin_only=True structural_only=True "
        "allowed_host=um-seller-docs-prod.storage.yandexcloud.net "
        "auth_forwarded=False redirects=False client_state_changed=False"
    )
    LOGGER.info(
        "LOSS_CANCEL_REASON_R105_LOADED: admin_only=True finance_only=True "
        "fbs_dbs_order_requests=0 explicit_fbo_required=True "
        "unknown_scheme_unproven=True client_state_changed=False"
    )
    LOGGER.info(
        "LOSS_EXPENSE_PROBE_R106_LOADED: admin_only=True finance_expenses=True "
        "fbs_dbs_order_requests=0 explicit_fbo_required=True "
        "free_text_exposed=False client_state_changed=False"
    )


__all__ = ["register_admin_loss_source_probe"]
