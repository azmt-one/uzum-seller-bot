from __future__ import annotations

"""Admin-only registration for the R107 warehouse EXPENSES_REPORT probe."""

import logging
from collections.abc import Awaitable, Callable, Mapping
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.admin_openapi_fbo_cancel_candidates import (
    register_admin_openapi_fbo_cancel_candidates,
)
from app.warehouse_expenses_report_probe import (
    inspect_warehouse_expenses_report,
    render_warehouse_expenses_report,
)

LOGGER = logging.getLogger("admin_warehouse_expenses_probe")
_REGISTERED: set[int] = set()


def register_admin_warehouse_expenses_probe(
    runtime: Mapping[str, Any],
    *,
    resolve_context: Callable[..., Awaitable[tuple[Any, Any, int, int, int] | None]],
) -> None:
    # R108 is registered from the same packaged app path. Call it before the
    # R107 idempotency guard so a repeated registration attempt can still heal
    # a missing R108 command in a long-lived process.
    register_admin_openapi_fbo_cancel_candidates(
        runtime,
        resolve_context=resolve_context,
    )

    dispatcher = runtime.get("dp")
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    marker = id(dispatcher)
    if marker in _REGISTERED:
        return
    _REGISTERED.add(marker)

    @dispatcher.message(Command("loss_source_warehouse_report"))
    async def loss_source_warehouse_report_command(message: Message) -> None:
        resolved = await resolve_context(
            runtime,
            message,
            command_name="loss_source_warehouse_report",
        )
        if resolved is None:
            return
        answer, cabinet, _actor_id, shop_id, owner_id = resolved
        await answer(
            message,
            "🏭 Проверяю официальный EXPENSES_REPORT только по источнику «Склад» "
            "за 30 дней. Если готового файла нет, создаётся только document-export "
            "request; товары, остатки и клиентский реестр не изменяются.",
        )
        try:
            result = await inspect_warehouse_expenses_report(cabinet, shop_id)
        except Exception as error:
            LOGGER.exception(
                "LOSS_WAREHOUSE_REPORT_R107_FAILED shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Складской EXPENSES_REPORT проверить не удалось. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Клиентский реестр потерь не изменён.",
            )
            return

        LOGGER.info(
            "LOSS_WAREHOUSE_REPORT_R107 shop=%s owner=%s created=%s ready=%s "
            "sku=%s quantity=%s evidence=%s fbs_dbs_order_requests=0 "
            "client_state_changed=False",
            shop_id,
            owner_id,
            bool(result.get("created_request")),
            bool(result.get("ready")),
            bool(result.get("has_sku")),
            bool(result.get("has_quantity")),
            bool(result.get("has_evidence")),
        )
        await answer(message, render_warehouse_expenses_report(result))

    LOGGER.info(
        "LOSS_WAREHOUSE_REPORT_R107_LOADED: admin_only=True "
        "job_type=EXPENSES_REPORT source=warehouse xlsx_structure_only=True "
        "fbs_dbs_order_requests=0 client_state_changed=False"
    )


__all__ = ["register_admin_warehouse_expenses_probe"]
