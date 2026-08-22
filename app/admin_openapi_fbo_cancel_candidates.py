from __future__ import annotations

"""Admin command for strict FBO cancellation candidates via existing Seller OpenAPI loader."""

import asyncio
import logging
from collections.abc import Awaitable, Callable, Mapping
from datetime import datetime, timedelta, timezone
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.openapi_fbo_cancel_candidates import (
    collect_fbo_cancel_candidates,
    render_fbo_cancel_candidates,
)

LOGGER = logging.getLogger("admin_openapi_fbo_cancel_candidates")
_REGISTERED: set[int] = set()
LOOKBACK_DAYS = 365
WINDOW_DAYS = 30


async def _load_openapi_history(
    runtime: Mapping[str, Any],
    *,
    client: Any,
    owner_id: int,
    shop_id: int,
) -> tuple[list[dict[str, Any]], bool, int, str | None]:
    loader = runtime.get("_load_finance_range_flexible")
    if not callable(loader):
        return [], False, 0, "runtime_loader_unavailable"

    now = datetime.now(timezone.utc)
    limit = now - timedelta(days=LOOKBACK_DAYS)
    end = now
    rows: list[dict[str, Any]] = []
    windows = 0
    complete = True
    first_error: str | None = None
    consecutive_errors = 0

    while end > limit:
        start = max(limit, end - timedelta(days=WINDOW_DAYS))
        windows += 1
        start_ms = int(start.timestamp() * 1000)
        end_ms = int(end.timestamp() * 1000)
        try:
            batch, _first_response, _source_info = await loader(
                client,
                int(shop_id),
                start_ms,
                end_ms,
            )
            rows.extend(
                dict(item) for item in (batch or []) if isinstance(item, Mapping)
            )
            consecutive_errors = 0
        except Exception as error:
            complete = False
            consecutive_errors += 1
            if first_error is None:
                first_error = type(error).__name__
            LOGGER.warning(
                "LOSS_FBO_CANCEL_OPENAPI_WINDOW_FAILED shop=%s owner=%s error_type=%s",
                shop_id,
                owner_id,
                type(error).__name__,
            )
            # Fail closed instead of hammering an invalid/inaccessible token
            # through all 13 windows. A transient single-window failure may still
            # allow a partial diagnostic from the next window.
            if consecutive_errors >= 2 and not rows:
                break
        end = start - timedelta(milliseconds=1)
        await asyncio.sleep(0.03)

    return rows, complete, windows, first_error


def register_admin_openapi_fbo_cancel_candidates(
    runtime: Mapping[str, Any],
    *,
    resolve_context: Callable[..., Awaitable[tuple[Any, Any, int, int, int] | None]],
) -> None:
    dispatcher = runtime.get("dp")
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    marker = id(dispatcher)
    if marker in _REGISTERED:
        return
    _REGISTERED.add(marker)

    @dispatcher.message(Command("loss_fbo_cancel_candidates"))
    async def loss_fbo_cancel_candidates_command(message: Message) -> None:
        resolved = await resolve_context(
            runtime,
            message,
            command_name="loss_fbo_cancel_candidates",
        )
        if resolved is None:
            return
        answer, _cabinet, _actor_id, shop_id, owner_id = resolved

        get_client = runtime.get("get_uzum_for_user")
        if not callable(get_client):
            await answer(
                message,
                "❌ Seller OpenAPI client недоступен в runtime. Нулевой результат не сформирован.",
            )
            return
        try:
            client = get_client(int(owner_id))
        except Exception as error:
            LOGGER.exception(
                "LOSS_FBO_CANCEL_OPENAPI_CLIENT_FAILED shop=%s owner=%s error_type=%s",
                shop_id,
                owner_id,
                type(error).__name__,
            )
            await answer(
                message,
                "❌ Персональный Seller API-токен не удалось прочитать. "
                f"Тип ошибки: <code>{type(error).__name__}</code>. "
                "Нулевой результат не сформирован.",
            )
            return
        if client is None:
            await answer(
                message,
                "❌ Для этого подключения нет персонального Seller API-токена Uzum. "
                "Кандидаты по официальному /v1/finance/orders недоступны; нулевой "
                "результат не сформирован.",
            )
            return

        await answer(
            message,
            "🔍 Проверяю тот же Seller OpenAPI finance-контур, который использует "
            "дневной отчёт: только scheme=FBO, сильный SKU, отменённое количество "
            "и причины отсутствия товара. FBS/DBS order API не вызывается.",
        )

        rows, complete, windows, error_type = await _load_openapi_history(
            runtime,
            client=client,
            owner_id=int(owner_id),
            shop_id=int(shop_id),
        )
        if not complete and not rows:
            await answer(
                message,
                "❌ Seller OpenAPI history не удалось доказанно загрузить. "
                f"Тип первой ошибки: <code>{error_type or 'unknown'}</code>. "
                "Нулевой результат не сформирован.",
            )
            return

        scheme_fn = runtime.get("_finance_scheme")
        reason_fn = runtime.get("_finance_cancel_reason")
        cancelled_qty_fn = runtime.get("_finance_cancelled_qty")
        if not callable(scheme_fn) or not callable(reason_fn) or not callable(cancelled_qty_fn):
            await answer(
                message,
                "❌ Боевые finance-нормализаторы недоступны в runtime. "
                "Нулевой результат не сформирован.",
            )
            return

        result = collect_fbo_cancel_candidates(
            rows,
            scheme_fn=scheme_fn,
            reason_fn=reason_fn,
            cancelled_qty_fn=cancelled_qty_fn,
        )
        result.update(
            {
                "shop_id": int(shop_id),
                "lookback_days": LOOKBACK_DAYS,
                "windows": windows,
                "history_complete": complete,
                "history_error_type": error_type,
            }
        )

        LOGGER.info(
            "LOSS_FBO_CANCEL_OPENAPI_R108 shop=%s owner=%s rows=%s fbo=%s "
            "cancelled_fbo=%s matched=%s units=%s complete=%s "
            "fbs_dbs_order_requests=0 client_state_changed=False",
            shop_id,
            owner_id,
            int(result.get("scanned_rows") or 0),
            int(result.get("explicit_fbo_rows") or 0),
            int(result.get("fbo_cancelled_rows") or 0),
            int(result.get("matched_rows") or 0),
            float(result.get("matched_units") or 0),
            complete,
        )

        text = render_fbo_cancel_candidates(result)
        prefix = (
            f"🏪 Shop: <code>{int(shop_id)}</code> · период: <b>{LOOKBACK_DAYS} дней</b> "
            f"· окон: <b>{windows}</b> · полнота: {'✅ да' if complete else '⚠️ частично'}\n\n"
        )
        if not complete:
            text += (
                "\n\n⚠️ История загружена частично; отсутствие дополнительных "
                "кандидатов нельзя трактовать как ноль."
            )
        await answer(message, prefix + text)

    LOGGER.info(
        "LOSS_FBO_CANCEL_OPENAPI_R108_LOADED: admin_only=True seller_openapi=True "
        "explicit_fbo_required=True strong_sku_required=True cancelled_qty_required=True "
        "shortage_reason_required=True fbs_dbs_order_requests=0 confirmed_losses=0"
    )


__all__ = ["register_admin_openapi_fbo_cancel_candidates"]
