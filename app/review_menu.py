"""Cache-first review menu with bounded, coalesced background refreshes."""
from __future__ import annotations

import asyncio
import logging
from collections.abc import Awaitable, Callable, Mapping
from typing import Any

from aiogram.exceptions import TelegramBadRequest

from uzum_reviews import (
    review_menu_failure_text,
    review_menu_summary_text,
    review_partial_window_available,
    review_stored_window_available,
)

LOGGER = logging.getLogger(__name__)
ReviewResult = tuple[list[dict[str, Any]], str | None]


class ReviewMenuRefresh:
    def __init__(self, *, wait_seconds: float = 5.0, timeout_seconds: float = 120.0,
                 max_inflight: int = 50) -> None:
        self.wait_seconds = wait_seconds
        self.timeout_seconds = timeout_seconds
        self.max_inflight = max_inflight
        self.tasks: dict[tuple[Any, ...], asyncio.Task[ReviewResult]] = {}

    async def _run(self, loader: Callable[[], Awaitable[ReviewResult]]) -> ReviewResult:
        try:
            return await asyncio.wait_for(loader(), timeout=self.timeout_seconds)
        except TimeoutError:
            return [], "review_refresh_timeout"
        except Exception as error:  # noqa: BLE001 -- isolate managed refresh task, never expose raw bodies
            LOGGER.warning("Review menu refresh failed error_type=%s", type(error).__name__)
            return [], "review_refresh_transient"

    async def load(self, scope: tuple[Any, ...], loader: Callable[[], Awaitable[ReviewResult]],
                   *, cached: bool, force: bool) -> ReviewResult:
        key = (asyncio.get_running_loop(), *scope)
        task = self.tasks.get(key)
        if task is None:
            if len(self.tasks) >= self.max_inflight:
                return [], "review_refresh_busy"
            task = asyncio.create_task(self._run(loader), name="review-menu-refresh")
            self.tasks[key] = task
            task.add_done_callback(lambda _task: self.tasks.pop(key, None))
        # Cached navigation does not wait for the cabinet, including Retry-After.
        if cached and not force:
            return [], "review_refresh_pending"
        try:
            return await asyncio.wait_for(asyncio.shield(task), timeout=self.wait_seconds)
        except TimeoutError:
            return [], "review_refresh_pending"

    async def close(self) -> None:
        tasks = list(self.tasks.values())
        for task in tasks:
            task.cancel()
        await asyncio.gather(*tasks, return_exceptions=True)
        self.tasks.clear()


async def render_reviews_menu(
    runtime: Mapping[str, Any], refresh: ReviewMenuRefresh, target: Any,
    telegram_id: int, shop_id: int, *, edit: bool = False, force_refresh: bool = False,
) -> None:
    lang = runtime["get_user_language"](telegram_id)
    uz = lang == "uz"
    stored_records = runtime["_review_records_for_shop"](telegram_id, shop_id, limit=200)
    records, error = await refresh.load(
        (telegram_id, shop_id, lang),
        lambda: runtime["_load_and_store_reviews"](
            telegram_id, shop_id,
            mark_seen=not runtime["_cabinet_review_scope_initialized"](telegram_id, shop_id),
            size=20, max_pages=1,
            force_refresh=force_refresh,
        ), cached=bool(stored_records), force=force_refresh,
    )
    pending = error == "review_refresh_pending"
    partial_window = review_partial_window_available(records, error)
    stored_records = runtime["_review_records_for_shop"](telegram_id, shop_id, limit=200)
    stored_window = review_stored_window_available(stored_records, error)
    if error and not partial_window and not stored_window and not pending:
        error_summary = ""
        if "manager_session_missing" not in error and "403" not in error:
            error_summary = runtime["client_error_summary"](
                error, action="reviews_menu", user_id=telegram_id, shop_id=shop_id, lang=lang,
            )
        text = review_menu_failure_text(lang, error, error_summary=error_summary)
        if edit:
            await target.edit_text(text)
        else:
            await runtime["answer_message"](target, text, reply_markup=runtime["menu_for_message"](target))
        return
    pending_records = runtime["_review_queue_records"](stored_records, "pending")
    if not edit and pending_records and not (pending or partial_window or stored_window):
        placeholder = await runtime["answer_message"](
            target, "⭐ Eng muhim javobsiz sharh ochilmoqda..." if uz
            else "⭐ Открываю самый важный отзыв без ответа...",
        )
        await runtime["_render_review_queue"](placeholder, telegram_id, shop_id, "pending")
        return
    if pending and not stored_records:
        text = (
            "⏳ Sharhlar yangilanmoqda. Uzum javobini kutyapman; birozdan so‘ng «Yangilash»ni bosing."
            if uz else "⏳ Отзывы обновляются. Ожидаю ответ Uzum; чуть позже нажмите «Обновить»."
        )
    elif not stored_records:
        text = "⭐ <b>Sharhlar</b>\n\nHozir sharhlar topilmadi." if uz else "⭐ <b>Отзывы</b>\n\nОтзывы пока не найдены."
    else:
        preferences = runtime["_review_reply_preferences"](telegram_id, shop_id)
        text = review_menu_summary_text(
            lang=lang, shop_id=shop_id, pending_count=len(pending_records),
            critical_count=len(runtime["_review_queue_records"](stored_records, "critical")),
            answered_count=len(runtime["_review_queue_records"](stored_records, "answered")),
            auto_enabled=bool(int(preferences.get("auto_reply_enabled") or 0)),
            partial_window=partial_window, stored_window=stored_window and not pending,
            refresh_pending=pending,
        )
    markup = runtime["_reviews_menu_markup"](telegram_id, stored_records)
    if edit:
        try:
            await target.edit_text(text, reply_markup=markup)
        except TelegramBadRequest as error:
            if "message is not modified" not in str(error).lower():
                raise
    else:
        await runtime["answer_message"](target, text, reply_markup=markup)
