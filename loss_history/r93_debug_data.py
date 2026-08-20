from __future__ import annotations

"""R93 administrator data-truth probe.

``/debug_data SHOP_ID [TELEGRAM_ID]`` compares the current seller-facing Product
API stock model with the raw structure returned by the dedicated
``/v3/fbs/sku/stocks`` endpoint. The v3 payload is intentionally not interpreted
until its live schema is proven. Diagnostics expose bounded field names and
allow-listed primitive stock/identity values only; authorization headers and
manager-session secrets are never included.
"""

import asyncio
import logging
import re
import sys
from collections.abc import Mapping, Sequence
from html import escape
from typing import Any

from aiogram import Dispatcher
from aiogram.filters import Command
from aiogram.types import Message

from app.security import redact_sensitive

POLICY_VERSION = 93
LOGGER = logging.getLogger("data_truth.debug.r93")
_REGISTERED_DISPATCHERS: set[int] = set()
_INSTALLED = False
_MAX_PAGES = 20
_PAGE_SIZE = 50

_SAFE_VALUE_NAME = re.compile(
    r"(?:^|_)(?:sku|product|shop|warehouse|stock|place|amount|quantity|available|"
    r"reserved|scheme|barcode|article|selleritemcode)(?:$|_)",
    re.IGNORECASE,
)


def _safe_keys(value: Any, *, limit: int = 40) -> list[str]:
    if not isinstance(value, Mapping):
        return []
    return sorted(str(key)[:80] for key in value.keys())[:limit]


def _bounded_primitive(value: Any) -> str | None:
    if value is None or isinstance(value, bool):
        return str(value).lower() if isinstance(value, bool) else None
    if isinstance(value, (int, float)):
        return str(value)[:80]
    if isinstance(value, str):
        clean = " ".join(value.split())
        return clean[:100] if clean else None
    return None


def _safe_row_sample(row: Any) -> dict[str, str]:
    if not isinstance(row, Mapping):
        return {}
    sample: dict[str, str] = {}
    for raw_key, value in row.items():
        key = str(raw_key)
        compact_key = re.sub(r"(?<!^)(?=[A-Z])", "_", key).lower()
        if not _SAFE_VALUE_NAME.search(compact_key):
            continue
        primitive = _bounded_primitive(value)
        if primitive is None:
            continue
        sample[key[:80]] = primitive
        if len(sample) >= 20:
            break
    return sample


def _find_row_list(value: Any, *, depth: int = 0) -> list[dict[str, Any]]:
    if depth > 5:
        return []
    if isinstance(value, list):
        rows = [dict(item) for item in value if isinstance(item, Mapping)]
        return rows
    if not isinstance(value, Mapping):
        return []
    preferred = (
        "items",
        "content",
        "stocks",
        "skuStocks",
        "sku_stocks",
        "productList",
        "data",
        "payload",
        "result",
    )
    for key in preferred:
        if key not in value:
            continue
        rows = _find_row_list(value.get(key), depth=depth + 1)
        if rows:
            return rows
    for nested in value.values():
        if isinstance(nested, (Mapping, list)):
            rows = _find_row_list(nested, depth=depth + 1)
            if rows:
                return rows
    return []


def _target_connections(
    runtime: Mapping[str, Any],
    shop_id: int,
    owner_id: int | None = None,
) -> list[dict[str, Any]]:
    connection = runtime["db"].connect()
    try:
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
    finally:
        connection.close()


async def probe_fbs_v3(client: Any) -> dict[str, Any]:
    """Fetch bounded v3 pages and report structure without inventing semantics."""

    if not callable(getattr(client, "get_fbs_sku_stocks", None)):
        return {
            "available": False,
            "error": "client_method_missing",
            "pages": 0,
            "rows": 0,
            "top_keys": [],
            "row_keys": [],
            "sample": {},
            "complete": False,
        }

    row_count = 0
    pages = 0
    top_keys: set[str] = set()
    row_keys: set[str] = set()
    sample: dict[str, str] = {}
    complete = False
    for page in range(_MAX_PAGES):
        payload = await client.get_fbs_sku_stocks(page=page, size=_PAGE_SIZE)
        pages += 1
        top_keys.update(_safe_keys(payload))
        rows = _find_row_list(payload)
        if rows:
            row_count += len(rows)
            row_keys.update(_safe_keys(rows[0]))
            if not sample:
                sample = _safe_row_sample(rows[0])
            if len(rows) < _PAGE_SIZE:
                complete = True
                break
            await asyncio.sleep(0.03)
            continue

        # If the endpoint returned a structured mapping but no recognizable
        # row list, one page is enough to expose the shape for the next parser
        # patch. Do not spin through 20 identical unknown envelopes.
        complete = bool(page == 0 and not payload)
        break

    return {
        "available": True,
        "error": "",
        "pages": pages,
        "rows": row_count,
        "top_keys": sorted(top_keys)[:40],
        "row_keys": sorted(row_keys)[:60],
        "sample": sample,
        "complete": complete,
        "safety_limit_hit": bool(pages >= _MAX_PAGES and not complete),
    }


def _current_stock_summary(rows: Sequence[Mapping[str, Any]]) -> dict[str, int]:
    def integer(value: Any) -> int:
        try:
            return max(0, int(float(value or 0)))
        except (TypeError, ValueError, OverflowError):
            return 0

    return {
        "rows": len(rows),
        "fbo": sum(integer(row.get("fbo")) for row in rows),
        "fbs": sum(integer(row.get("fbs")) for row in rows),
        "total": sum(integer(row.get("total")) for row in rows),
    }


def _format_mapping(mapping: Mapping[str, Any]) -> str:
    if not mapping:
        return "none"
    return ", ".join(
        f"{escape(str(key))}=<code>{escape(str(value))}</code>"
        for key, value in mapping.items()
    )


def register_data_truth_diagnostics(runtime: Mapping[str, Any]) -> None:
    dispatcher = runtime.get("dp")
    if not isinstance(dispatcher, Dispatcher):
        raise TypeError("dp must be an aiogram Dispatcher")
    dispatcher_id = id(dispatcher)
    if dispatcher_id in _REGISTERED_DISPATCHERS:
        return

    @dispatcher.message(Command("debug_data"))
    async def debug_data(message: Message) -> None:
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
                "Формат: <code>/debug_data SHOP_ID</code> или "
                "<code>/debug_data SHOP_ID TELEGRAM_ID</code>.",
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
                f"• <code>/debug_data {shop_id} {int(item['telegram_id'])}</code>"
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
            current_rows, v3 = await asyncio.gather(
                runtime["load_sku_rows"](client, shop_id, max_pages=100),
                probe_fbs_v3(client),
            )
        except Exception as error:
            safe_error = escape(redact_sensitive(str(error), limit=220))
            await runtime["answer_message"](
                message,
                "❌ <b>DATA_UNAVAILABLE</b>\n\n"
                f"Shop ID: <code>{shop_id}</code>\n"
                f"Ошибка: <code>{escape(type(error).__name__)}</code>\n"
                f"Детали: <code>{safe_error}</code>",
            )
            return

        current = _current_stock_summary(current_rows)
        top_keys = ", ".join(v3.get("top_keys") or []) or "none"
        row_keys = ", ".join(v3.get("row_keys") or []) or "none"
        sample = _format_mapping(v3.get("sample") or {})
        v3_state = (
            "PAGINATION_COMPLETE"
            if v3.get("complete")
            else "SCHEMA_UNRESOLVED"
        )
        await runtime["answer_message"](
            message,
            "🧪 <b>DATA TRUTH DEBUG</b>\n\n"
            f"SHOP ID: <code>{shop_id}</code>\n"
            f"Подключение: <code>{owner_id}</code>\n\n"
            "<b>CURRENT DISPLAY SOURCE</b>\n"
            "Endpoint/model: <code>Product API → quantityActive + quantityFbs</code>\n"
            f"SKU rows: <b>{current['rows']}</b>\n"
            f"FBO calculated: <b>{current['fbo']}</b>\n"
            f"FBS calculated: <b>{current['fbs']}</b>\n"
            f"TOTAL calculated: <b>{current['total']}</b>\n\n"
            "<b>DEDICATED FBS/DBS SOURCE</b>\n"
            "Endpoint: <code>/v3/fbs/sku/stocks</code>\n"
            f"State: <b>{v3_state}</b>\n"
            f"Pages received: <b>{int(v3.get('pages') or 0)}</b>\n"
            f"Rows recognized: <b>{int(v3.get('rows') or 0)}</b>\n"
            f"Top-level keys: <code>{escape(top_keys[:1000])}</code>\n"
            f"Row keys: <code>{escape(row_keys[:1400])}</code>\n"
            f"RAW safe sample: {sample}\n\n"
            "⚠️ V3-поля пока намеренно не суммируются: сначала нужно доказать "
            "их живую схему. Это диагностический raw/structure слой, а не "
            "подмена цифр.",
        )

    _REGISTERED_DISPATCHERS.add(dispatcher_id)
    LOGGER.info("DATA_TRUTH_DEBUG_R93_LOADED: command=/debug_data v3_probe=True")


def _patch_registration_binding(module: Any) -> bool:
    original = getattr(module, "register_admin_loss_diagnostics", None)
    if not callable(original):
        return False
    if getattr(original, "_r93_debug_wrapped", False):
        return True

    def combined(runtime: Mapping[str, Any]) -> None:
        original(runtime)
        register_data_truth_diagnostics(runtime)

    combined._r93_debug_wrapped = True  # type: ignore[attr-defined]
    module.register_admin_loss_diagnostics = combined
    return True


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    for module_name in ("__main__", "main"):
        module = sys.modules.get(module_name)
        if module is not None:
            _patch_registration_binding(module)
    _INSTALLED = True


__all__ = [
    "POLICY_VERSION",
    "probe_fbs_v3",
    "register_data_truth_diagnostics",
    "install",
]
