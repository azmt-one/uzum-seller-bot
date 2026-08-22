from __future__ import annotations

"""Admin-only command registration for the R102 historical source probe."""

import asyncio
import logging
from collections.abc import Mapping
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.loss_source_probe import probe_existing_historical_sources, render_probe_text

LOGGER = logging.getLogger("admin_loss_source_probe")
_REGISTERED_DISPATCHERS: set[int] = set()


async def _allowed(runtime: Mapping[str, Any], actor_id: int) -> bool:
    access = runtime.get("admin_access")
    if access is not None and hasattr(access, "has"):
        return bool(await asyncio.to_thread(access.has, int(actor_id)))
    admin_ids = runtime.get("ADMIN_IDS") or runtime.get("admin_ids") or ()
    return int(actor_id) in {int(value) for value in admin_ids if str(value).isdigit()}


def _candidate_owner_ids(runtime: Mapping[str, Any], shop_id: int) -> list[int]:
    database = runtime.get("db")
    if database is None or not hasattr(database, "connect"):
        return []
    connection = database.connect()
    try:
        rows = connection.execute(
            """
            SELECT DISTINCT telegram_id
            FROM shop_connections
            WHERE shop_id = ?
            ORDER BY telegram_id
            """,
            (int(shop_id),),
        ).fetchall()
    except Exception:  # schema compatibility: fall back to the legacy resolver
        resolver = runtime.get("loss_diag_targets")
        if not callable(resolver):
            return []
        try:
            targets = resolver(int(shop_id), manager_only=True)
        except Exception:
            return []
        return [
            int(row.get("telegram_id"))
            for row in targets
            if isinstance(row, Mapping) and str(row.get("telegram_id") or "").isdigit()
        ]
    finally:
        connection.close()
    result: list[int] = []
    for row in rows:
        try:
            value = row[0]
            result.append(int(value))
        except (TypeError, ValueError, IndexError):
            continue
    return result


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
        upsert = runtime.get("upsert_from_message")
        answer = runtime.get("answer_message")
        if not callable(upsert) or not callable(answer):
            return

        actor_id = int(await asyncio.to_thread(upsert, message))
        if not await _allowed(runtime, actor_id):
            await answer(message, "Недостаточно прав.")
            return

        raw_text = str(message.text or "").strip()
        args = raw_text.split()[1:]
        if len(args) != 1 or not args[0].isdigit() or int(args[0]) <= 0:
            await answer(
                message,
                "Формат: <code>/loss_source_probe SHOP_ID</code>.\n"
                "Команда только читает исторические источники manager-cabinet; "
                "потери и уведомления не изменяет.",
            )
            return

        shop_id = int(args[0])
        owner_id = await asyncio.to_thread(_manager_access_owner, runtime, shop_id)
        if owner_id is None:
            await answer(
                message,
                "❌ Для этого магазина нет подтверждённого manager-доступа.",
            )
            return

        get_cabinet = runtime.get("get_fbo_cabinet_client")
        cabinet = get_cabinet() if callable(get_cabinet) else None
        if cabinet is None:
            await answer(message, "❌ Менеджерская сессия Uzum недоступна.")
            return

        await answer(
            message,
            "🔎 Проверяю исторические FBO-источники Uzum: "
            "LEFT_OUT reports, возвраты/вывозы и finance. FBS/DBS не запрашиваются.",
        )
        try:
            result = await probe_existing_historical_sources(cabinet, shop_id)
        except Exception as error:  # external API must fail closed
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
            "LOSS_SOURCE_PROBE_R102 shop=%s left_out=%s returns=%s finance=%s "
            "fbs_dbs_requests=0 read_only=True",
            shop_id,
            int(result.get("reports", {}).get("matched_rows") or 0),
            int(result.get("returns", {}).get("headers") or 0),
            int(result.get("finance", {}).get("rows") or 0),
        )
        await answer(message, render_probe_text(result))

    LOGGER.info(
        "LOSS_SOURCE_PROBE_R102_LOADED: admin_only=True read_only=True "
        "left_out_reports=True fbo_returns=True finance=True fbs=False dbs=False"
    )


__all__ = ["register_admin_loss_source_probe"]
