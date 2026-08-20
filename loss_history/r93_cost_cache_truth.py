from __future__ import annotations

"""R93 reader-side cost identity guard for pre-R93 SQLite cache rows.

R93 already stops writing mutable SKU titles as cost aliases. Existing
``uzum_sku_financials`` rows, however, can survive a deploy and remain in use
when the next Uzum catalogue refresh is temporarily unavailable. The legacy
reader exposed ``aliases_json`` and ``sku_title`` as cost-map keys, so an old
cache could still attribute a plausible purchase price by title.

This module filters the reader output against explicit persisted SKU identity
columns only: ``sku_id``, ``barcode`` and ``seller_item_code``. Historical
Finance ``purchasePrice`` is unaffected because it does not use this cache map.
Rows without a stable identifier simply lose cost coverage instead of guessing.
"""

import logging
import sys
from collections.abc import Mapping
from typing import Any, Callable

POLICY_VERSION = 93
LOGGER = logging.getLogger("data_truth.cost_cache.r93")
_INSTALLED = False
_PATCHED_MODULES: set[int] = set()


def stable_cost_aliases_from_db(
    rows: list[Mapping[str, Any]],
    normalize: Callable[[Any], str],
) -> set[str]:
    """Return only persisted identifiers that are safe for cost attribution."""

    aliases: set[str] = set()
    for row in rows:
        for field in ("sku_id", "barcode", "seller_item_code"):
            value = row.get(field)
            key = str(normalize(value) or "").strip()
            if key and key not in {"-", "—"}:
                aliases.add(key)
    return aliases


def filter_cost_map_by_stable_aliases(
    cost_map: Mapping[str, dict[str, Any]],
    allowed_aliases: set[str],
) -> dict[str, dict[str, Any]]:
    """Drop title/hash/legacy aliases while preserving value payloads unchanged."""

    return {
        str(key): value
        for key, value in cost_map.items()
        if str(key) in allowed_aliases
    }


def safe_get_unit_cost_map(
    module: Any,
    original: Callable[[int, int], dict[str, dict[str, Any]]],
    telegram_id: int,
    shop_id: int,
) -> dict[str, dict[str, Any]]:
    """Read the legacy map, then keep only aliases proved by DB identity columns."""

    source = dict(original(int(telegram_id), int(shop_id)) or {})
    if not source:
        return {}

    with module.db.connect() as connection:
        rows = connection.execute(
            """
            SELECT sku_id, barcode, seller_item_code
            FROM uzum_sku_financials
            WHERE telegram_id = ?
              AND shop_id = ?
              AND purchase_price > 0
            """,
            (int(telegram_id), int(shop_id)),
        ).fetchall()
    allowed = stable_cost_aliases_from_db(
        [dict(row) for row in rows],
        module._unit_sku_key,
    )
    filtered = filter_cost_map_by_stable_aliases(source, allowed)
    dropped = max(0, len(source) - len(filtered))
    if dropped:
        LOGGER.warning(
            "COST_CACHE_UNSAFE_ALIASES_DROPPED user=%s shop=%s dropped=%s kept=%s",
            int(telegram_id),
            int(shop_id),
            dropped,
            len(filtered),
        )
    return filtered


def install_runtime_binding() -> bool:
    patched = False
    for module_name in ("__main__", "main"):
        module = sys.modules.get(module_name)
        if module is None:
            continue
        module_id = id(module)
        if module_id in _PATCHED_MODULES:
            patched = True
            continue
        original = getattr(module, "get_unit_cost_map", None)
        if not callable(original):
            continue
        if getattr(original, "_r93_stable_cost_reader", False):
            _PATCHED_MODULES.add(module_id)
            patched = True
            continue

        def get_unit_cost_map(
            telegram_id: int,
            shop_id: int,
            *,
            _module=module,
            _original=original,
        ) -> dict[str, dict[str, Any]]:
            return safe_get_unit_cost_map(
                _module,
                _original,
                int(telegram_id),
                int(shop_id),
            )

        get_unit_cost_map._r93_stable_cost_reader = True  # type: ignore[attr-defined]
        get_unit_cost_map._r93_original = original  # type: ignore[attr-defined]
        module.get_unit_cost_map = get_unit_cost_map
        _PATCHED_MODULES.add(module_id)
        patched = True
        LOGGER.info(
            "COST_CACHE_TRUTH_R93_LOADED: title_alias_read=False stable_db_identity_only=True"
        )
    return patched


def _patch_registration_binding(module: Any) -> bool:
    original = getattr(module, "register_admin_loss_diagnostics", None)
    if not callable(original):
        return False
    if getattr(original, "_r93_cost_cache_wrapped", False):
        return True

    def combined(runtime: Mapping[str, Any]) -> None:
        original(runtime)
        install_runtime_binding()

    combined._r93_cost_cache_wrapped = True  # type: ignore[attr-defined]
    module.register_admin_loss_diagnostics = combined
    return True


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    install_runtime_binding()
    for module_name in ("__main__", "main"):
        module = sys.modules.get(module_name)
        if module is not None:
            _patch_registration_binding(module)
    _INSTALLED = True


__all__ = [
    "POLICY_VERSION",
    "filter_cost_map_by_stable_aliases",
    "install",
    "install_runtime_binding",
    "safe_get_unit_cost_map",
    "stable_cost_aliases_from_db",
]
