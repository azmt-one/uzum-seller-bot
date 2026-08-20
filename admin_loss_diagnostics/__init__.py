from __future__ import annotations

"""R95 exact manager-only loss diagnostic.

The legacy admin diagnostic remains intact in ``admin_loss_diagnostics.py``.
This package wrapper shadows that module import narrowly and changes only the
manager-only command path: it requests the cabinet's own LEFT_OUT_REPORT and
returns the original XLSX. Hybrid/Seller diagnostic behavior is delegated to
the unchanged legacy module.
"""

import asyncio
import importlib.util
import logging
import sys
import time
from html import escape
from pathlib import Path
from typing import Any

from aiogram.types import BufferedInputFile, Message

from uzum_left_out_report import fetch_left_out_report


_LEGACY_NAME = "_sellerpro_admin_loss_diagnostics_legacy_r95"
_LEGACY_PATH = Path(__file__).resolve().parents[1] / "admin_loss_diagnostics.py"
_spec = importlib.util.spec_from_file_location(_LEGACY_NAME, _LEGACY_PATH)
if _spec is None or _spec.loader is None:  # pragma: no cover
    raise ImportError("Unable to load legacy admin loss diagnostics")
_legacy = importlib.util.module_from_spec(_spec)
sys.modules[_LEGACY_NAME] = _legacy
_spec.loader.exec_module(_legacy)

for _name in dir(_legacy):
    if not _name.startswith("__"):
        globals()[_name] = getattr(_legacy, _name)

_ORIGINAL_RUN = _legacy._run
_ORIGINAL_REGISTER = _legacy.register_admin_loss_diagnostics
LOGGER = logging.getLogger("admin_loss_diagnostics")


def _sync_legacy_overrides() -> None:
    """Preserve legacy tests/patches and hybrid behavior when delegating."""

    for name in (
        "_targets",
        "_load_manager_only_loss_rows",
        "build_admin_loss_diagnostic_workbook",
        "_send_snapshot",
        "build_admin_loss_diagnostic_text",
    ):
        if name in globals():
            setattr(_legacy, name, globals()[name])


async def _delegate_original(*args: Any, **kwargs: Any) -> None:
    _sync_legacy_overrides()
    await _ORIGINAL_RUN(*args, **kwargs)


def _schedule(
    runtime: dict[str, Any] | Any,
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
    """Keep legacy task ownership while resolving this wrapper's R95 _run."""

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
        name=(
            f"deep-loss-diagnostic:{normalized_mode}:{int(shop_id)}:"
            f"{int(requested_owner_id or 0)}"
        ),
    )
    _ADMIN_LOSS_DIAG_TASKS.add(task)
    task.add_done_callback(_finish_scheduled)


async def _run_exact_manager_report(
    runtime: Any,
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None,
) -> None:
    answer_message = runtime["answer_message"]
    admin_menu = runtime["admin_menu_for_user"]
    targets = await asyncio.to_thread(
        _targets,
        runtime,
        int(shop_id),
        owner_id=requested_owner_id,
        manager_only=True,
    )
    if not targets:
        suffix = (
            f" у пользователя <code>{int(requested_owner_id)}</code>"
            if requested_owner_id is not None
            else ""
        )
        await answer_message(
            message,
            f"❌ Магазин <code>{int(shop_id)}</code>{suffix} не найден среди "
            "подтверждённых менеджерских подключений.",
            reply_markup=admin_menu(actor_id),
        )
        return

    if len(targets) > 1 and requested_owner_id is None:
        choices: list[str] = []
        for target in targets[:20]:
            target_owner_id = int(target["telegram_id"])
            choices.append(
                f"• <code>{target_owner_id}</code> · {escape(_owner_label(target))}\n"
                f"  <code>/loss_diag_manager {int(shop_id)} {target_owner_id}</code>"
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
    lock = _ADMIN_LOSS_DIAG_LOCKS.setdefault(int(shop_id), asyncio.Lock())
    if lock.locked():
        await answer_message(
            message,
            "⏳ Точный отчёт этого магазина уже формируется.",
            reply_markup=admin_menu(actor_id),
        )
        return

    try:
        async with lock:
            await answer_message(
                message,
                f"⏳ Запрашиваю точный отчёт Uzum по потерям магазина "
                f"<code>{int(shop_id)}</code>.\n\n"
                "Источник: <code>LEFT_OUT_REPORT</code> из подтверждённой "
                "менеджерской сессии. R75 и расчётный баланс для точного "
                "результата не используются.",
                reply_markup=admin_menu(actor_id),
            )
            started = time.monotonic()
            try:
                if not runtime["cabinet_loss_access_enabled_for_shop"](
                    owner_id, int(shop_id)
                ):
                    raise RuntimeError("manager_connection_required_for_shop")
                cabinet = runtime["get_fbo_cabinet_client"]()
                if cabinet is None:
                    raise RuntimeError("manager_session_missing")

                report = await asyncio.wait_for(
                    fetch_left_out_report(cabinet, int(shop_id)),
                    timeout=min(float(_DIAGNOSTIC_TIMEOUT_SECONDS), 240.0),
                )
                elapsed = time.monotonic() - started

                await asyncio.to_thread(
                    runtime["access_control"].audit,
                    actor_id=actor_id,
                    action="loss.diagnostic.left_out_report",
                    target_type="shop",
                    target_id=str(int(shop_id)),
                    details={
                        "owner_id": owner_id,
                        "source_mode": "manager",
                        "source": "LEFT_OUT_REPORT",
                        "request_id": report.request_id,
                        "bytes": len(report.content),
                    },
                )

                await answer_message(
                    message,
                    "\n".join(
                        [
                            "✅ <b>Точный отчёт потерь Uzum получен</b>",
                            "",
                            (
                                f"🏪 Магазин: <b>{escape(str(target.get('shop_title') or '—'))}</b> "
                                f"(<code>{int(shop_id)}</code>)"
                            ),
                            (
                                f"👤 Подключение: <code>{owner_id}</code> · "
                                f"{escape(_owner_label(target))}"
                            ),
                            f"⏱ Получено за <b>{elapsed:.1f} сек.</b>",
                            "",
                            "• Источник: встроенный документ кабинета Uzum "
                            "<code>LEFT_OUT_REPORT</code>.",
                            "• Это оригинальный Excel Uzum; бот не пересчитывал "
                            "количество потерь по R75.",
                            "• Seller API не использовался.",
                            f"• Request ID: <code>{escape(report.request_id)}</code>",
                            "",
                            "Клиенту сообщения не отправлялись.",
                        ]
                    ),
                    reply_markup=_retry_markup(
                        int(shop_id), owner_id, source_mode=_SOURCE_MODE_MANAGER
                    ),
                )
                await message.answer_document(
                    BufferedInputFile(report.content, filename=report.file_name),
                    caption=(
                        "📎 Оригинальный Uzum LEFT_OUT_REPORT — точный источник "
                        "потерянных товаров для этого магазина."
                    ),
                )
                LOGGER.info(
                    "R95 LEFT_OUT_REPORT delivered actor=%s owner=%s shop=%s "
                    "request_id=%s bytes=%s file=%s",
                    actor_id,
                    owner_id,
                    shop_id,
                    report.request_id,
                    len(report.content),
                    report.file_name,
                )
            except asyncio.TimeoutError:
                await answer_message(
                    message,
                    "❌ Uzum не успел сформировать <code>LEFT_OUT_REPORT</code>. "
                    "Расчётный ноль не подставлен; точный реестр не сформирован.",
                    reply_markup=_retry_markup(
                        int(shop_id), owner_id, source_mode=_SOURCE_MODE_MANAGER
                    ),
                )
            except asyncio.CancelledError:
                raise
            except Exception as error:
                LOGGER.exception(
                    "R95 LEFT_OUT_REPORT failed actor=%s owner=%s shop=%s",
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
                safe_error = escape(runtime["redact_sensitive"](error, limit=220))
                await answer_message(
                    message,
                    "❌ <b>Точный Uzum LEFT_OUT_REPORT не получен</b>\n\n"
                    f"Ошибка: <code>{escape(type(error).__name__)}</code>"
                    f"{status_text}\n"
                    f"Детали: <code>{safe_error}</code>\n\n"
                    "R75 не использован как замена и нулевой результат не "
                    "сформирован. Клиенту сообщения не отправлялись.",
                    reply_markup=_retry_markup(
                        int(shop_id), owner_id, source_mode=_SOURCE_MODE_MANAGER
                    ),
                )
    finally:
        current = _ADMIN_LOSS_DIAG_LOCKS.get(int(shop_id))
        if current is lock and not lock.locked():
            _ADMIN_LOSS_DIAG_LOCKS.pop(int(shop_id), None)


async def _run(
    runtime: Any,
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
    normalized_mode = _source_mode(source_mode)
    if normalized_mode != _SOURCE_MODE_MANAGER:
        await _delegate_original(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=shop_id,
            requested_owner_id=requested_owner_id,
            source_mode=source_mode,
        )
        return

    # Old unit tests and deliberately minimal embedded runtimes can continue to
    # exercise the untouched R94 manager path. Production main exposes both
    # manager-session capability functions below, so it takes the exact report.
    if (
        "cabinet_loss_access_enabled_for_shop" not in runtime
        or "get_fbo_cabinet_client" not in runtime
    ):
        await _delegate_original(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=shop_id,
            requested_owner_id=requested_owner_id,
            source_mode=source_mode,
        )
        return

    await _run_exact_manager_report(
        runtime,
        message,
        actor_id=actor_id,
        shop_id=shop_id,
        requested_owner_id=requested_owner_id,
    )


def register_admin_loss_diagnostics(runtime: Any) -> None:
    # The unchanged legacy decorators resolve _schedule through their module
    # globals at call time. Point only that hook at R95 before registering.
    _legacy._schedule = _schedule
    _legacy._run = _run
    _ORIGINAL_REGISTER(runtime)
    LOGGER.info(
        "LOSS_DIAGNOSTICS_R95_LOADED: manager_exact_source=LEFT_OUT_REPORT "
        "manager_r75_exact_disabled=True seller_hybrid_unchanged=True"
    )


# Keep wrapper-visible legacy task/state objects identical to the original.
_legacy._schedule = _schedule
_legacy._run = _run

__all__ = [
    name
    for name in globals()
    if not name.startswith("__")
]
