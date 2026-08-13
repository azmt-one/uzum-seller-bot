from __future__ import annotations

import logging
from html import escape
from typing import Any, Mapping

from aiogram.filters import Command
from aiogram.types import Message

LOGGER = logging.getLogger(__name__)

_MAX_DEBUG_ROWS = 8
_HISTORICAL_SOURCE = "historical_fbo_reconciliation"
_BALANCE_SOURCE = "seller_openapi_stock_balance"


def parse_loss_debug_shop_id(text: str | None) -> int | None:
    """Parse ``/loss_debug SHOP_ID`` without accepting ambiguous input."""

    raw = str(text or "").strip()
    if not raw:
        return None
    parts = raw.split()
    if len(parts) != 2:
        return None
    command = parts[0].split("@", 1)[0].lower()
    if command != "/loss_debug" or not parts[1].isdigit():
        return None
    value = int(parts[1])
    return value if value > 0 else None


def _int(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def _bool_word(value: Any) -> str:
    return "да" if bool(value) else "нет"


def _source_name(value: Any) -> str:
    source = str(value or "").strip()
    labels = {
        "seller_openapi": "Uzum OpenAPI",
        "manager_cabinet": "manager cabinet",
        _HISTORICAL_SOURCE: "полная FBO-сверка",
        _BALANCE_SOURCE: "SKU balance",
        "last_known_snapshot": "последний подтверждённый snapshot",
        "mixed": "смешанный",
        "unavailable": "нет",
    }
    return labels.get(source, source or "нет")


def _row_source(row: Mapping[str, Any]) -> str:
    return str(
        row.get("data_source")
        or row.get("missing_source")
        or row.get("evidence_level")
        or "unknown"
    )


def _row_identity(row: Mapping[str, Any]) -> str:
    for key in ("barcode", "sku_id", "skuId", "seller_item_code", "sku_key"):
        value = row.get(key)
        if value not in (None, ""):
            return str(value)
    return "—"


def _row_title(row: Mapping[str, Any]) -> str:
    value = row.get("sku_title") or row.get("product_title") or row.get("title")
    text = " ".join(str(value or "").split())
    if not text:
        return "—"
    return text[:70] + ("…" if len(text) > 70 else "")


def _unique_text(values: list[Any]) -> list[str]:
    result: list[str] = []
    seen: set[str] = set()
    for value in values:
        text = str(value or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        result.append(text)
    return result


def format_loss_debug(
    *,
    shop_id: int,
    shop_title: str,
    source_user_id: int,
    rows: list[dict[str, Any]],
    unavailable_filters: list[str],
    status: Mapping[str, Any] | None,
    max_rows: int = _MAX_DEBUG_ROWS,
) -> str:
    """Build a compact, fail-closed owner diagnostic for one shop."""

    state = dict(status or {})
    loss_rows = [row for row in rows if _int(row.get("missing")) > 0]
    total_units = sum(_int(row.get("missing")) for row in loss_rows)
    historical_rows = [row for row in loss_rows if _row_source(row) == _HISTORICAL_SOURCE]
    balance_rows = [row for row in loss_rows if _row_source(row) == _BALANCE_SOURCE]
    explicit_rows = [
        row
        for row in loss_rows
        if _row_source(row) not in {_HISTORICAL_SOURCE, _BALANCE_SOURCE}
    ]

    history_attempted = bool(state.get("history_attempted"))
    history_authoritative = bool(state.get("history_authoritative"))
    missing_available = bool(state.get("missing_data_available"))
    source_gaps = _unique_text(
        list(unavailable_filters) + list(state.get("truncated_filters") or [])
    )
    incomplete = (
        bool(source_gaps)
        or (history_attempted and not history_authoritative)
        or (not missing_available and not history_authoritative)
    )
    verdict = (
        "⚠️ НЕПОЛНАЯ СВЕРКА — нулевой результат нельзя считать отсутствием потерь"
        if incomplete
        else "✅ Сверка завершена без признаков неполных источников"
    )

    lines = [
        "🔎 <b>Loss debug</b>",
        f"Магазин: <b>{escape(str(shop_title or '—'))}</b> · <code>{int(shop_id)}</code>",
        f"Подключение пользователя: <code>{int(source_user_id)}</code>",
        "",
        verdict,
        f"Строк потерь: <b>{len(loss_rows)}</b> · единиц: <b>{total_units}</b>",
        (
            "Источники строк: "
            f"explicit={len(explicit_rows)}, history={len(historical_rows)}, "
            f"sku_balance={len(balance_rows)}"
        ),
        f"missing_source: <b>{escape(_source_name(state.get('missing_source')))}</b>",
        f"quantityMissing доступен: <b>{_bool_word(state.get('missing_field_present'))}</b>",
        f"missing_data_available: <b>{_bool_word(missing_available)}</b>",
        "",
        "<b>FBO history</b>",
        f"attempted: <b>{_bool_word(history_attempted)}</b>",
        f"authoritative: <b>{_bool_word(history_authoritative)}</b>",
        f"error: <code>{escape(str(state.get('history_error') or '—'))}</code>",
        (
            "invoices={invoices}, returns={returns}, fbs={fbs}, finance={finance}".format(
                invoices=_int(state.get("history_invoices")),
                returns=_int(state.get("history_returns")),
                fbs=_int(state.get("history_fbs_orders")),
                finance=_int(state.get("history_finance_orders")),
            )
        ),
        (
            "SKU: current={current}, complete={complete}, inconsistent={bad}, "
            "missing_invoice={missing_invoice}".format(
                current=_int(state.get("history_current_skus")),
                complete=_int(state.get("history_complete_skus")),
                bad=_int(state.get("history_inconsistent_skus")),
                missing_invoice=_int(state.get("history_missing_invoice_skus")),
            )
        ),
        (
            "movements: unmatched={unmatched}, ambiguous={ambiguous}, invalid={invalid}".format(
                unmatched=_int(state.get("history_unmatched_outbound_rows")),
                ambiguous=_int(state.get("history_ambiguous_movements")),
                invalid=_int(state.get("history_invalid_movements")),
            )
        ),
        (
            "history candidates: rows={rows}, units={units}".format(
                rows=_int(state.get("history_candidate_rows")),
                units=_int(state.get("history_candidate_units")),
            )
        ),
        "",
        "<b>SKU stock balance</b>",
        (
            "scanned={scanned}, complete={complete}, inconsistent={bad}, duplicates={duplicates}".format(
                scanned=_int(state.get("stock_balance_rows_scanned")),
                complete=_int(state.get("stock_balance_complete_rows")),
                bad=_int(state.get("stock_balance_inconsistent_rows")),
                duplicates=_int(state.get("stock_balance_duplicate_conflicts")),
            )
        ),
        (
            "candidates: rows={rows}, units={units}".format(
                rows=_int(state.get("stock_balance_candidate_rows")),
                units=_int(state.get("stock_balance_candidate_units")),
            )
        ),
    ]

    if source_gaps:
        lines.extend(
            [
                "",
                "Недоступные/обрезанные источники: <code>"
                + escape(", ".join(source_gaps))
                + "</code>",
            ]
        )

    row_limit = max(0, min(int(max_rows), 20))
    if loss_rows and row_limit:
        lines.extend(["", f"<b>Первые {min(len(loss_rows), row_limit)} расхождения</b>"])
        for index, row in enumerate(loss_rows[:row_limit], start=1):
            source = _source_name(_row_source(row))
            gap = _int(row.get("missing") or row.get("gap"))
            created = row.get("created")
            accounted = row.get("accounted")
            balance = ""
            if created is not None or accounted is not None:
                balance = f" · {_int(created)}→{_int(accounted)}"
            lines.append(
                f"{index}. <code>{escape(_row_identity(row))}</code> · "
                f"<b>{gap}</b> шт. · {escape(source)}{balance}\n"
                f"   {escape(_row_title(row))}"
            )
    elif not loss_rows and not incomplete:
        lines.extend(["", "Положительных строк потерь после полной сверки нет."])

    return "\n".join(lines)[:3900]


def _shop_connections(app: Any, shop_id: int) -> list[dict[str, Any]]:
    """Return token-bearing connections for a shop, preferring full-access scope."""

    with app.db.connect() as connection:
        rows = connection.execute(
            """
            SELECT s.telegram_id, s.shop_id, s.title, u.uzum_token_encrypted,
                   u.default_shop_id
            FROM shops AS s
            JOIN users AS u ON u.telegram_id = s.telegram_id
            WHERE s.shop_id = ?
              AND u.uzum_token_encrypted IS NOT NULL
              AND u.uzum_token_encrypted <> ''
            ORDER BY s.telegram_id
            """,
            (int(shop_id),),
        ).fetchall()
    result: list[dict[str, Any]] = []
    for source in rows:
        item = dict(source)
        telegram_id = int(item["telegram_id"])
        try:
            full_access = bool(
                app.cabinet_loss_access_enabled_for_shop(telegram_id, int(shop_id))
            )
        except Exception:  # noqa: BLE001 - diagnostics must still allow API-only scan
            full_access = False
        item["full_access"] = full_access
        result.append(item)
    result.sort(
        key=lambda row: (
            not bool(row.get("full_access")),
            int(row.get("default_shop_id") or 0) != int(shop_id),
            int(row.get("telegram_id") or 0),
        )
    )
    return result


def register_loss_debug(app: Any) -> None:
    """Register owner-only diagnostics after the legacy monolith is imported."""

    if bool(getattr(app.dp, "_sellerpro_loss_debug_registered", False)):
        return

    @app.dp.message(Command("loss_debug"))
    async def loss_debug_command(message: Message) -> None:
        actor_id = app.upsert_from_message(message)
        if not app.owner_only(actor_id):
            await app.answer_message(message, "⛔ Команда доступна только владельцу бота.")
            return

        shop_id = parse_loss_debug_shop_id(message.text)
        if shop_id is None:
            await app.answer_message(message, "Формат: <code>/loss_debug SHOP_ID</code>")
            return

        connections = _shop_connections(app, shop_id)
        if not connections:
            await app.answer_message(
                message,
                f"❌ Магазин <code>{shop_id}</code> не найден среди API-подключений бота.",
            )
            return

        source = connections[0]
        source_user_id = int(source["telegram_id"])
        shop_title = str(source.get("title") or "—")
        await app.answer_message(
            message,
            f"⏳ Проверяю полную историю потерь магазина <code>{shop_id}</code> без кэша…",
        )

        try:
            token = app.cipher.decrypt(str(source["uzum_token_encrypted"]))
            client = app.UzumClient(
                token,
                app.UZUM_API_BASE_URL,
                language=app.normalize_lang(app.get_user_language(source_user_id)),
            )
            rows, unavailable_filters = await app._load_all_time_loss_rows(
                client,
                int(shop_id),
                telegram_id=source_user_id,
                force_refresh=True,
            )
            cache_key = app._loss_report_cache_key(client, int(shop_id), source_user_id)
            status = dict(app._LOSS_REPORT_STATUS.get(cache_key) or {})
            text = format_loss_debug(
                shop_id=int(shop_id),
                shop_title=shop_title,
                source_user_id=source_user_id,
                rows=list(rows or []),
                unavailable_filters=list(unavailable_filters or []),
                status=status,
            )
            app.access_control.audit(
                actor_id=int(actor_id),
                action="loss.debug",
                target_type="shop",
                target_id=str(int(shop_id)),
                details={
                    "source_user_id": source_user_id,
                    "rows": len(rows or []),
                    "units": sum(_int(row.get("missing")) for row in (rows or [])),
                    "history_authoritative": bool(status.get("history_authoritative")),
                    "history_error": str(status.get("history_error") or ""),
                },
            )
            await app.answer_message(message, text)
        except Exception as error:  # noqa: BLE001 - owner diagnostics must not crash polling
            LOGGER.exception(
                "Loss debug failed shop=%s error_type=%s",
                shop_id,
                type(error).__name__,
            )
            await app.answer_message(
                message,
                "❌ Диагностика не завершена. "
                f"Ошибка: <code>{escape(type(error).__name__)}</code>. "
                "Нулевой результат не зафиксирован.",
            )

    setattr(app.dp, "_sellerpro_loss_debug_registered", True)
