from __future__ import annotations

"""Admin command for strict FBO cancellation candidates via production finance loader."""

import asyncio
import logging
from collections.abc import Awaitable, Callable, Mapping
from datetime import datetime, timedelta, timezone
from typing import Any, cast

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.openapi_fbo_cancel_candidates import (
    collect_fbo_cancel_candidates,
    render_fbo_cancel_candidates,
)
from uzum_client import UzumApiError

LOGGER = logging.getLogger("admin_openapi_fbo_cancel_candidates")
_REGISTERED: set[int] = set()
LOOKBACK_DAYS = 365
WINDOW_DAYS = 30
AUTH_REJECTED_STATUSES = {401, 403}


def _safe_http_status(error: BaseException | None) -> int | None:
    """Extract only an HTTP status; never expose an exception body or secret."""

    current: BaseException | None = error
    seen: set[int] = set()
    for _ in range(3):
        if current is None or id(current) in seen:
            break
        seen.add(id(current))
        raw = getattr(current, "status", None)
        try:
            status = int(raw) if raw is not None else 0
        except (TypeError, ValueError, OverflowError):
            status = 0
        if 100 <= status <= 599:
            return status
        current = getattr(current, "__cause__", None) or getattr(
            current, "__context__", None
        )
    return None


def _safe_failure_verdict(source_mode: str, status: int | None) -> str:
    if source_mode != "manager_session":
        if status in AUTH_REJECTED_STATUSES:
            return "Seller API авторизация отклонена Uzum."
        if status == 429:
            return "Uzum временно ограничил частоту запросов."
        if status is not None and status >= 500:
            return "Uzum временно вернул серверную ошибку."
        return "Причина доступа не доказана по одному типу исключения."

    if status in AUTH_REJECTED_STATUSES:
        return (
            "Manager Bearer отклонён Seller OpenAPI. Этот способ авторизации "
            "для /v1/finance/orders считаем закрытым."
        )
    if status == 404:
        return (
            "Seller OpenAPI endpoint не найден по этому маршруту. Это ошибка "
            "маршрута/контракта, а не доказанный отказ manager-авторизации."
        )
    if status in {400, 422}:
        return (
            "Seller OpenAPI отклонил параметры/контракт запроса. Manager-доступ "
            "ещё нельзя считать закрытым."
        )
    if status == 429:
        return (
            "Uzum ограничил частоту запросов. Это временная ошибка; manager-доступ "
            "не считаем закрытым."
        )
    if status is not None and status >= 500:
        return (
            "Uzum вернул серверную ошибку. Это временный сбой; manager-доступ "
            "не считаем закрытым."
        )
    return (
        "HTTP-статус не удалось безопасно определить. По одному типу исключения "
        "manager-доступ не закрываем."
    )


def _should_retry_with_manager(
    *,
    source_mode: str,
    rows: list[dict[str, Any]],
    complete: bool,
    error_status: int | None,
) -> bool:
    """Retry only a clean personal auth rejection through the manager session."""

    return (
        source_mode == "personal_seller_api"
        and not complete
        and not rows
        and error_status in AUTH_REJECTED_STATUSES
    )


class _ManagerSellerOpenApiProxy:
    """Expose the tiny client surface expected by the production finance loader.

    Authentication remains inside ``UzumCabinetClient``. The manager access token
    is never copied, logged or surfaced. Only Seller OpenAPI ``/v1/finance/orders``
    GET requests are allowed through this adapter.
    """

    def __init__(self, cabinet: Any, *, shop_id: int, owner_id: int) -> None:
        self._cabinet = cabinet
        self._shop_id = int(shop_id)
        # The production request scheduler only needs a stable non-secret token
        # bucket. Never expose the real manager Authorization header here.
        self.headers = {"Authorization": f"ManagerProxy:{int(owner_id)}"}

    async def _request(self, method: str, path: str, *args: Any, **kwargs: Any) -> Any:
        normalized_method = str(method or "GET").upper()
        raw_path = str(path or "").strip()
        if normalized_method != "GET":
            raise RuntimeError("manager_openapi_proxy_read_only")
        if not raw_path.startswith("/v1/finance/orders"):
            raise RuntimeError("manager_openapi_proxy_endpoint_not_allowed")
        mapped_path = "/seller-openapi" + raw_path
        try:
            return await self._cabinet.request(
                "GET",
                mapped_path,
                audit_shop_id=self._shop_id,
                accept_language="ru",
            )
        except Exception as error:
            # Normalize only the numeric status into the same safe error type used
            # by Seller OpenAPI. Never forward cabinet response bodies/messages.
            status = _safe_http_status(error)
            if status is not None:
                raise UzumApiError(status, "Manager request failed") from None
            raise


async def _load_openapi_history(
    runtime: Mapping[str, Any],
    *,
    client: Any,
    owner_id: int,
    shop_id: int,
) -> tuple[list[dict[str, Any]], bool, int, str | None, int | None]:
    loader = runtime.get("_load_finance_range_flexible")
    if not callable(loader):
        return [], False, 0, "runtime_loader_unavailable", None
    finance_loader = cast(Callable[..., Awaitable[Any]], loader)

    now = datetime.now(timezone.utc)
    limit = now - timedelta(days=LOOKBACK_DAYS)
    end = now
    rows: list[dict[str, Any]] = []
    windows = 0
    complete = True
    first_error: str | None = None
    first_error_status: int | None = None
    consecutive_errors = 0

    while end > limit:
        start = max(limit, end - timedelta(days=WINDOW_DAYS))
        windows += 1
        start_ms = int(start.timestamp() * 1000)
        end_ms = int(end.timestamp() * 1000)
        try:
            batch, _first_response, _source_info = await finance_loader(
                client,
                int(shop_id),
                start_ms,
                end_ms,
            )
            rows.extend(
                dict(item) for item in (batch or []) if isinstance(item, Mapping)
            )
            consecutive_errors = 0
        except Exception as error:  # noqa: BLE001 -- diagnostic boundary; completeness and safe status preserved
            complete = False
            consecutive_errors += 1
            status = _safe_http_status(error)
            if first_error is None:
                first_error = type(error).__name__
                first_error_status = status
            LOGGER.warning(
                "LOSS_FBO_CANCEL_OPENAPI_WINDOW_FAILED shop=%s owner=%s "
                "error_type=%s http_status=%s",
                shop_id,
                owner_id,
                type(error).__name__,
                status if status is not None else "unknown",
            )
            # Authentication failures cannot become valid in the next date window.
            # Stop immediately instead of repeating an already rejected credential.
            if status in AUTH_REJECTED_STATUSES and not rows:
                break
            # Fail closed instead of hammering an inaccessible/transient credential
            # through all 13 windows. A transient single-window failure may still
            # allow a partial diagnostic from the next window.
            if consecutive_errors >= 2 and not rows:
                break
        end = start - timedelta(milliseconds=1)
        await asyncio.sleep(0.03)

    return rows, complete, windows, first_error, first_error_status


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
        answer, cabinet, _actor_id, shop_id, owner_id = resolved

        client = None
        source_mode = "manager_session"
        get_client = runtime.get("get_uzum_for_user")
        if callable(get_client):
            try:
                client = get_client(int(owner_id))
            except Exception as error:  # noqa: BLE001 -- optional client resolution; safe failure logged
                LOGGER.warning(
                    "LOSS_FBO_CANCEL_PERSONAL_CLIENT_UNAVAILABLE shop=%s owner=%s "
                    "error_type=%s fallback=manager_session",
                    shop_id,
                    owner_id,
                    type(error).__name__,
                )
                client = None
        if client is not None:
            source_mode = "personal_seller_api"
        else:
            client = _ManagerSellerOpenApiProxy(
                cabinet,
                shop_id=int(shop_id),
                owner_id=int(owner_id),
            )

        await answer(
            message,
            (
                "🔍 Проверяю Seller OpenAPI finance-контур через персональный Seller API: "
                if source_mode == "personal_seller_api"
                else "🔍 Персонального Seller API-токена нет. Проверяю тот же Seller OpenAPI finance-контур через уже подключённую manager-сессию: "
            )
            + "только scheme=FBO, сильный SKU, отменённое количество и причины отсутствия товара. FBS/DBS order API не вызывается.",
        )

        rows, complete, windows, error_type, error_status = await _load_openapi_history(
            runtime,
            client=client,
            owner_id=int(owner_id),
            shop_id=int(shop_id),
        )

        personal_failure: tuple[str | None, int | None] | None = None
        if _should_retry_with_manager(
            source_mode=source_mode,
            rows=rows,
            complete=complete,
            error_status=error_status,
        ):
            personal_failure = (error_type, error_status)
            await answer(
                message,
                "⚠️ Персональный Seller API отклонён Uzum "
                f"(<code>{error_status}</code>). Проверяю тот же read-only "
                "finance-запрос через manager-сессию. Это отдельная авторизация; "
                "FBS/DBS order API не вызывается.",
            )
            source_mode = "manager_session"
            manager_client = _ManagerSellerOpenApiProxy(
                cabinet,
                shop_id=int(shop_id),
                owner_id=int(owner_id),
            )
            rows, complete, windows, error_type, error_status = await _load_openapi_history(
                runtime,
                client=manager_client,
                owner_id=int(owner_id),
                shop_id=int(shop_id),
            )

        if not complete and not rows:
            status_text = str(error_status) if error_status is not None else "unknown"
            verdict = _safe_failure_verdict(source_mode, error_status)
            if personal_failure is not None:
                personal_error_type, personal_status = personal_failure
                personal_status_text = (
                    str(personal_status) if personal_status is not None else "unknown"
                )
                await answer(
                    message,
                    "❌ Оба Seller OpenAPI пути не дали доказанную историю.\n"
                    "• Персональный Seller API: "
                    f"<code>{personal_status_text}</code> · "
                    f"<code>{personal_error_type or 'unknown'}</code> · авторизация отклонена Uzum\n"
                    "• Manager-сессия → Seller OpenAPI: "
                    f"<code>{status_text}</code> · <code>{error_type or 'unknown'}</code>\n"
                    f"• Вывод по manager-сессии: {verdict}\n\n"
                    "Нулевой результат не сформирован. Тело ответа, токены и URL-параметры не выводятся.",
                )
            else:
                await answer(
                    message,
                    "❌ Seller OpenAPI history не удалось доказанно загрузить.\n"
                    f"• Источник: <code>{source_mode}</code>\n"
                    f"• Тип первой ошибки: <code>{error_type or 'unknown'}</code>\n"
                    f"• HTTP status: <code>{status_text}</code>\n"
                    f"• Вывод: {verdict}\n\n"
                    "Нулевой результат не сформирован. Тело ответа, токены и URL-параметры не выводятся.",
                )
            return

        scheme_fn = runtime.get("_finance_scheme")
        reason_fn = runtime.get("_finance_cancel_reason")
        cancelled_qty_fn = runtime.get("_finance_cancelled_qty")
        if not callable(scheme_fn) or not callable(reason_fn) or not callable(cancelled_qty_fn):
            await answer(
                message,
                "❌ Боевые finance-нормализаторы недоступны в runtime. Нулевой результат не сформирован.",
            )
            return

        result = collect_fbo_cancel_candidates(
            rows,
            scheme_fn=cast(Callable[[dict[str, Any]], str], scheme_fn),
            reason_fn=cast(Callable[[dict[str, Any]], str], reason_fn),
            cancelled_qty_fn=cast(Callable[[dict[str, Any]], float], cancelled_qty_fn),
        )
        result.update(
            {
                "shop_id": int(shop_id),
                "lookback_days": LOOKBACK_DAYS,
                "windows": windows,
                "history_complete": complete,
                "history_error_type": error_type,
                "history_error_status": error_status,
                "source_mode": source_mode,
                "personal_auth_rejected_status": (
                    personal_failure[1] if personal_failure is not None else None
                ),
            }
        )

        LOGGER.info(
            "LOSS_FBO_CANCEL_OPENAPI_R109 shop=%s owner=%s source=%s rows=%s "
            "fbo=%s cancelled_fbo=%s matched=%s units=%s complete=%s "
            "personal_auth_rejected_status=%s fbs_dbs_order_requests=0 "
            "client_state_changed=False",
            shop_id,
            owner_id,
            source_mode,
            int(result.get("scanned_rows") or 0),
            int(result.get("explicit_fbo_rows") or 0),
            int(result.get("fbo_cancelled_rows") or 0),
            int(result.get("matched_rows") or 0),
            float(result.get("matched_units") or 0),
            complete,
            (
                personal_failure[1]
                if personal_failure is not None
                else "none"
            ),
        )

        text = render_fbo_cancel_candidates(result)
        source_label = (
            "персональный Seller API"
            if source_mode == "personal_seller_api"
            else "manager-сессия → Seller OpenAPI"
        )
        fallback_note = ""
        if personal_failure is not None:
            fallback_note = (
                f"\nПерсональный Seller API ранее отклонён: <code>{personal_failure[1] or 'unknown'}</code>; "
                "результат ниже получен только через manager-сессию.\n"
            )
        prefix = (
            f"🏪 Shop: <code>{int(shop_id)}</code> · источник: <b>{source_label}</b> · период: <b>{LOOKBACK_DAYS} дней</b> "
            f"· окон: <b>{windows}</b> · полнота: {'✅ да' if complete else '⚠️ частично'}\n"
            f"{fallback_note}\n"
        )
        if not complete:
            text += (
                "\n\n⚠️ История загружена частично; отсутствие дополнительных кандидатов нельзя трактовать как ноль."
            )
        await answer(message, prefix + text)

    LOGGER.info(
        "LOSS_FBO_CANCEL_OPENAPI_R109_LOADED: admin_only=True seller_openapi=True "
        "personal_auth_reject_manager_retry=True manager_session_fallback=True "
        "safe_http_status=True explicit_fbo_required=True strong_sku_required=True "
        "cancelled_qty_required=True shortage_reason_required=True "
        "fbs_dbs_order_requests=0 confirmed_losses=0"
    )


__all__ = ["register_admin_openapi_fbo_cancel_candidates"]
