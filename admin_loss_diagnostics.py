from __future__ import annotations

from collections.abc import Mapping, Sequence
from html import escape
from typing import Any


def _integer(value: Any) -> int:
    try:
        return max(0, int(value or 0))
    except (TypeError, ValueError):
        return 0


def _safe_text(value: Any, *, limit: int = 180) -> str:
    normalized = " ".join(str(value or "").split())
    if not normalized:
        return "none"
    return escape(normalized[:limit])


def _yes_no(value: Any) -> str:
    return "✅ да" if bool(value) else "❌ нет"


def _items(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value] if value.strip() else []
    if isinstance(value, Sequence):
        return [str(item) for item in value if str(item).strip()]
    return []


def _error_present(value: Any) -> bool:
    return str(value or "").strip().lower() not in {"", "none", "null"}


def loss_diagnostic_verdict(
    *,
    lost_skus: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
) -> tuple[str, str]:
    """Return a conservative verdict: an incomplete zero is never called healthy."""

    history_error = _error_present(status.get("history_error"))
    truncated = bool(_items(status.get("truncated_filters")))
    incomplete = bool(unavailable_filters) or history_error or truncated

    if int(lost_skus) > 0:
        if incomplete:
            return "warning", "Потери найдены, но проверка завершена частично"
        return "success", "Потери найдены"

    if bool(status.get("history_authoritative")) and not incomplete:
        return "success", "Полная проверка завершена: потери не обнаружены"

    return (
        "failure",
        "Нулевой результат недостоверен: один из источников недоступен",
    )


def build_admin_loss_diagnostic_text(
    *,
    shop_id: int,
    shop_title: str,
    owner_id: int,
    owner_label: str,
    lost_skus: int,
    lost_units: int,
    merged_rows: int,
    status: Mapping[str, Any],
    unavailable_filters: Sequence[str],
    elapsed_seconds: float,
) -> str:
    verdict_code, verdict = loss_diagnostic_verdict(
        lost_skus=lost_skus,
        status=status,
        unavailable_filters=unavailable_filters,
    )
    verdict_icon = {
        "success": "✅",
        "warning": "⚠️",
        "failure": "❌",
    }[verdict_code]

    truncated = _items(status.get("truncated_filters"))
    unavailable = [str(item) for item in unavailable_filters if str(item).strip()]
    history_error = _safe_text(status.get("history_error"))
    cabinet_error = _safe_text(status.get("cabinet_fallback_error"))
    missing_source = _safe_text(status.get("missing_source") or "unavailable")

    lines = [
        "🧪 <b>Администраторская диагностика потерь</b>",
        "",
        f"🏪 Магазин: <b>{escape(str(shop_title or '—'))}</b> "
        f"(<code>{int(shop_id)}</code>)",
        f"👤 Подключение: <code>{int(owner_id)}</code> · "
        f"{escape(str(owner_label or '—'))}",
        f"⏱ Время проверки: <b>{max(0.0, float(elapsed_seconds)):.1f} сек.</b>",
        "",
        f"{verdict_icon} <b>{escape(verdict)}</b>",
        f"• Потерянных SKU: <b>{_integer(lost_skus)}</b>",
        f"• Потерянных единиц: <b>{_integer(lost_units)}</b>",
        f"• Строк после объединения: <b>{_integer(merged_rows)}</b>",
        "",
        "<b>Источники и полнота:</b>",
        f"• quantityMissing: <b>{missing_source}</b> · "
        f"доступен {_yes_no(status.get('missing_data_available'))}",
        f"• История FBO: доступна {_yes_no(status.get('history_available'))} · "
        f"полная {_yes_no(status.get('history_authoritative'))}",
        f"• SKU в истории: <b>{_integer(status.get('history_skus'))}</b> · "
        f"кандидатов <b>{_integer(status.get('history_candidates'))}</b> · "
        f"единиц <b>{_integer(status.get('history_candidate_units'))}</b>",
        f"• Несопоставленных списаний: "
        f"<b>{_integer(status.get('history_unmatched_outbound'))}</b>",
        f"• Баланс FBO: строк <b>{_integer(status.get('stock_balance_rows'))}</b> · "
        f"полных <b>{_integer(status.get('stock_balance_complete_rows'))}</b> · "
        f"расхождений <b>{_integer(status.get('stock_balance_inconsistent_rows'))}</b>",
        f"• Менеджерский режим: "
        f"{_yes_no(status.get('manager_connection_enabled'))}",
        "",
        f"Ошибка истории: <code>{history_error}</code>",
        f"Ошибка кабинета: <code>{cabinet_error}</code>",
        "Недоступные фильтры: <code>"
        + _safe_text(",".join(unavailable) if unavailable else "none")
        + "</code>",
        "Обрезанные фильтры: <code>"
        + _safe_text(",".join(truncated) if truncated else "none")
        + "</code>",
        "",
        "Клиенту сообщения не отправлялись.",
    ]
    return "\n".join(lines)
