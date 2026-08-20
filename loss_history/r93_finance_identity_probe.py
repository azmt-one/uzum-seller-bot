from __future__ import annotations

"""R93 bounded Finance identity diagnostics.

The production Finance loader intentionally keeps its existing JSON-payload
fingerprint deduplication until live evidence proves that a stronger line
identity is safe. ``/debug_finance SHOP_ID [TELEGRAM_ID]`` inspects raw paged
Finance rows for the current Uzbekistan day and reports whether the same strong
``order/sale + SKU`` identity appears with multiple different payloads.

No customer-visible totals are changed by this module. It exists to distinguish
an ordinary page duplicate from a legitimate multi-operation Finance history
before any deduplication rule is tightened.
"""

import asyncio
import hashlib
import json
import logging
from collections.abc import Callable, Mapping
from html import escape
from pathlib import Path
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.security import redact_sensitive
from .r93_debug_data import _target_connections

POLICY_VERSION = 93
LOGGER = logging.getLogger("data_truth.finance.r93")
_REGISTERED_DISPATCHERS: set[int] = set()
_INSTALLED = False
_MAX_PAGES = 10
_PAGE_SIZE = 100


def _payload_digest(row: Mapping[str, Any]) -> str:
    raw = json.dumps(
        row,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
        default=str,
    )
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _strong_identity(value: Any) -> bool:
    text = str(value or "")
    if not text or text.startswith("hash:"):
        return False
    labels = {part.split(":", 1)[0] for part in text.split("|") if ":" in part}
    return "sku" in labels and bool(labels & {"order", "sale"})


def _error_status(error: BaseException) -> int | None:
    for candidate in (
        getattr(error, "status", None),
        getattr(error, "status_code", None),
        getattr(getattr(error, "response", None), "status_code", None),
    ):
        try:
            if candidate is not None:
                return int(candidate)
        except (TypeError, ValueError, OverflowError):
            continue
    return None


def analyze_finance_rows(
    rows: list[dict[str, Any]],
    identity_func: Callable[[dict[str, Any]], str],
    *,
    status_func: Callable[[dict[str, Any]], Any] | None = None,
    qty_func: Callable[[dict[str, Any]], Any] | None = None,
    gross_func: Callable[[dict[str, Any]], Any] | None = None,
) -> dict[str, Any]:
    """Describe exact duplicates and strong-identity payload collisions."""

    exact_payloads: set[str] = set()
    strong_groups: dict[str, dict[str, Any]] = {}
    weak_rows = 0

    for row in rows:
        digest = _payload_digest(row)
        exact_payloads.add(digest)
        identity = str(identity_func(row) or "")
        if not _strong_identity(identity):
            weak_rows += 1
            continue
        group = strong_groups.setdefault(
            identity,
            {
                "payloads": set(),
                "rows": [],
            },
        )
        group["payloads"].add(digest)
        group["rows"].append(row)

    collision_groups = {
        key: value
        for key, value in strong_groups.items()
        if len(value["payloads"]) > 1
    }
    collision_rows = sum(
        max(0, len(group["payloads"]) - 1)
        for group in collision_groups.values()
    )

    samples: list[dict[str, Any]] = []
    for identity, group in list(collision_groups.items())[:8]:
        source_rows = list(group["rows"])
        sample: dict[str, Any] = {
            "identity_hash": hashlib.sha256(identity.encode("utf-8")).hexdigest()[:12],
            "distinct_payloads": len(group["payloads"]),
        }
        if status_func is not None:
            sample["statuses"] = sorted(
                {str(status_func(row) or "")[:60] for row in source_rows}
            )[:8]
        if qty_func is not None:
            sample["quantities"] = sorted(
                {str(qty_func(row) or 0)[:40] for row in source_rows}
            )[:8]
        if gross_func is not None:
            sample["gross_values"] = sorted(
                {str(gross_func(row) or 0)[:40] for row in source_rows}
            )[:8]
        samples.append(sample)

    return {
        "raw_rows": len(rows),
        "exact_unique_rows": len(exact_payloads),
        "exact_duplicate_rows": max(0, len(rows) - len(exact_payloads)),
        "strong_identity_keys": len(strong_groups),
        "weak_identity_rows": weak_rows,
        "strong_collision_keys": len(collision_groups),
        "strong_collision_extra_payloads": collision_rows,
        "collision_samples": samples,
    }


async def _load_raw_finance_today(
    runtime: Mapping[str, Any],
    client: Any,
    shop_id: int,
) -> dict[str, Any]:
    date_from, date_to = runtime["_today_range_ms"]()
    request = runtime["_finance_orders_request_extra"]
    deep_items = runtime["_deep_items"]
    outside_window = runtime["_finance_rows_outside_requested_window"]

    accepted_empty: dict[str, Any] | None = None
    compatibility_errors: list[str] = []
    for mode in ("compatibility", "milliseconds"):
        rows: list[dict[str, Any]] = []
        complete = False
        rejected = False
        pages = 0
        try:
            for page in range(_MAX_PAGES):
                payload = await request(
                    client,
                    int(shop_id),
                    date_from_ms=int(date_from),
                    date_to_ms=int(date_to),
                    date_mode=mode,
                    page=page,
                    size=_PAGE_SIZE,
                )
                pages += 1
                page_rows = [
                    dict(row)
                    for row in deep_items(payload)
                    if isinstance(row, Mapping)
                ]
                if not page_rows:
                    complete = True
                    break
                if outside_window(page_rows, int(date_from), int(date_to)):
                    rejected = True
                    break
                rows.extend(page_rows)
                if len(page_rows) < _PAGE_SIZE:
                    complete = True
                    break
                await asyncio.sleep(0.03)
        except Exception as error:  # diagnostic path must report, never zero
            status = _error_status(error)
            # The two date modes exist only because some Uzum deployments reject
            # one request shape with HTTP 400. Any other transport/access/server
            # failure is not evidence of an empty sales period and must surface.
            if status != 400:
                raise
            compatibility_errors.append(f"{mode}:{type(error).__name__}:400")
            continue

        result = {
            "mode": mode,
            "rows": rows,
            "pages": pages,
            "complete": complete,
            "rejected": rejected,
            "safety_limit_hit": bool(pages >= _MAX_PAGES and not complete),
            "errors": list(compatibility_errors),
        }
        if rejected:
            continue
        if rows:
            return result
        accepted_empty = accepted_empty or result

    if accepted_empty is not None:
        return accepted_empty
    raise RuntimeError(
        "finance_debug_no_accepted_timestamp_mode"
        + (
            ":" + ",".join(compatibility_errors)
            if compatibility_errors
            else ""
        )
    )


def _runtime_identity(runtime: Mapping[str, Any]) -> dict[str, str]:
    try:
        import loss_history

        loss_path = Path(str(getattr(loss_history, "__file__", "") or "")).as_posix()
    except Exception:
        loss_path = "unavailable"
    return {
        "release": str(runtime.get("PREMIUM_RELEASE_VERSION") or "unknown"),
        "loss_history": loss_path,
    }


def _format_collision_samples(samples: list[dict[str, Any]]) -> str:
    if not samples:
        return "none"
    parts: list[str] = []
    for sample in samples[:5]:
        parts.append(
            "#"
            + escape(str(sample.get("identity_hash") or "?"))
            + " payloads="
            + escape(str(sample.get("distinct_payloads") or 0))
            + " statuses="
            + escape(",".join(sample.get("statuses") or []) or "none")
            + " qty="
            + escape(",".join(sample.get("quantities") or []) or "none")
            + " gross="
            + escape(",".join(sample.get("gross_values") or []) or "none")
        )
    return "\n".join(parts)


def register_finance_truth_diagnostics(runtime: Mapping[str, Any]) -> None:
    dispatcher = runtime.get("dp")
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    dispatcher_id = id(dispatcher)
    if dispatcher_id in _REGISTERED_DISPATCHERS:
        return

    @dispatcher.message(Command("debug_finance"))
    async def debug_finance(message: Message) -> None:
        actor_id = int(
            await asyncio.to_thread(runtime["upsert_from_message"], message)
        )
        allowed = await asyncio.to_thread(
            lambda: bool(
                runtime["has_admin_permission"](actor_id, "health.view")
                and runtime["has_admin_permission"](actor_id, "connections.view")
            )
        )
        if not allowed:
            await runtime["answer_message"](message, "⛔ Недостаточно прав.")
            return

        args = runtime["parse_args"](message.text or "").split()
        if (
            not args
            or len(args) > 2
            or not args[0].isdigit()
            or int(args[0]) <= 0
            or (len(args) == 2 and (not args[1].isdigit() or int(args[1]) <= 0))
        ):
            await runtime["answer_message"](
                message,
                "Формат: <code>/debug_finance SHOP_ID</code> или "
                "<code>/debug_finance SHOP_ID TELEGRAM_ID</code>.",
            )
            return

        shop_id = int(args[0])
        requested_owner = int(args[1]) if len(args) == 2 else None
        targets = await asyncio.to_thread(
            _target_connections,
            runtime,
            shop_id,
            requested_owner,
        )
        if not targets:
            await runtime["answer_message"](
                message,
                f"❌ Shop ID <code>{shop_id}</code> не найден в подключениях.",
            )
            return
        if len(targets) > 1 and requested_owner is None:
            choices = "\n".join(
                f"• <code>/debug_finance {shop_id} {int(item['telegram_id'])}</code>"
                for item in targets[:20]
            )
            await runtime["answer_message"](
                message,
                "⚠️ Shop ID есть у нескольких подключений. Выберите одно:\n\n"
                + choices,
            )
            return

        owner_id = int(targets[0]["telegram_id"])
        client = await asyncio.to_thread(runtime["get_uzum_for_user"], owner_id)
        if client is None:
            await runtime["answer_message"](
                message,
                "❌ Сохранённый Seller API token недоступен.",
            )
            return

        try:
            raw = await _load_raw_finance_today(runtime, client, shop_id)
            analysis = analyze_finance_rows(
                list(raw.get("rows") or []),
                runtime["finance_identity_key"],
                status_func=runtime.get("_finance_status"),
                qty_func=runtime.get("_finance_qty"),
                gross_func=runtime.get("_finance_gross_revenue"),
            )
        except Exception as error:
            safe_error = escape(redact_sensitive(str(error), limit=220))
            await runtime["answer_message"](
                message,
                "❌ <b>FINANCE DATA_UNAVAILABLE</b>\n\n"
                f"Shop ID: <code>{shop_id}</code>\n"
                f"Ошибка: <code>{escape(type(error).__name__)}</code>\n"
                f"Детали: <code>{safe_error}</code>",
            )
            return

        runtime_id = _runtime_identity(runtime)
        samples = _format_collision_samples(analysis["collision_samples"])
        collision_state = (
            "REVIEW_REQUIRED"
            if int(analysis["strong_collision_keys"]) > 0
            else "NO_STRONG_COLLISIONS_IN_PROBE"
        )
        await runtime["answer_message"](
            message,
            "🧪 <b>FINANCE IDENTITY DEBUG</b>\n\n"
            f"SHOP ID: <code>{shop_id}</code>\n"
            f"Подключение: <code>{owner_id}</code>\n"
            f"Runtime release: <code>{escape(runtime_id['release'])}</code>\n"
            f"loss_history: <code>{escape(runtime_id['loss_history'][-180:])}</code>\n\n"
            "<b>RAW FINANCE PAGINATION</b>\n"
            f"Date mode: <code>{escape(str(raw.get('mode') or 'unknown'))}</code>\n"
            f"Pages: <b>{int(raw.get('pages') or 0)}</b>\n"
            f"Complete: <b>{bool(raw.get('complete'))}</b>\n"
            f"Safety limit hit: <b>{bool(raw.get('safety_limit_hit'))}</b>\n"
            f"Raw rows: <b>{int(analysis['raw_rows'])}</b>\n"
            f"Exact JSON duplicates: <b>{int(analysis['exact_duplicate_rows'])}</b>\n"
            f"Exact JSON unique: <b>{int(analysis['exact_unique_rows'])}</b>\n\n"
            "<b>STRONG LINE IDENTITY</b>\n"
            "Rule: <code>(order OR sale) + SKU</code>\n"
            f"Strong identity keys: <b>{int(analysis['strong_identity_keys'])}</b>\n"
            f"Weak/fallback rows: <b>{int(analysis['weak_identity_rows'])}</b>\n"
            f"Same identity + different payload keys: <b>{int(analysis['strong_collision_keys'])}</b>\n"
            f"Extra distinct payloads inside collisions: <b>{int(analysis['strong_collision_extra_payloads'])}</b>\n"
            f"State: <b>{collision_state}</b>\n"
            f"Samples:\n<code>{samples}</code>\n\n"
            "⚠️ Этот режим ничего не дедуплицирует по strong identity. Если "
            "коллизии есть, сначала нужно доказать, являются ли они обновлениями "
            "одной строки или отдельными финансовыми операциями.",
        )

    _REGISTERED_DISPATCHERS.add(dispatcher_id)
    LOGGER.info(
        "FINANCE_IDENTITY_DEBUG_R93_LOADED: command=/debug_finance raw_pagination=True"
    )


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    # r93_debug_data wraps the already-imported admin registration entry point.
    # Wrap that combined binding once more so both diagnostic commands register
    # from the same late main.py call.
    for module_name in ("__main__", "main"):
        module = __import__("sys").modules.get(module_name)
        if module is None:
            continue
        original = getattr(module, "register_admin_loss_diagnostics", None)
        if not callable(original) or getattr(original, "_r93_finance_wrapped", False):
            continue

        def combined(runtime: Mapping[str, Any], _original=original) -> None:
            _original(runtime)
            register_finance_truth_diagnostics(runtime)

        combined._r93_finance_wrapped = True  # type: ignore[attr-defined]
        module.register_admin_loss_diagnostics = combined
    _INSTALLED = True


__all__ = [
    "POLICY_VERSION",
    "analyze_finance_rows",
    "register_finance_truth_diagnostics",
    "install",
]
