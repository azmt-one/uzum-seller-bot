from __future__ import annotations

"""R100 manager-loss diagnostic router with authoritative observation capture.

The legacy admin diagnostic remains the single implementation of permissions,
locks, workbook output and the deep historical probe.  Before that probe starts,
R100 persists direct Uzum ``quantityMissing`` observations from the already
loaded manager-cabinet product snapshot.  This preserves an observed loss even
if a later deep-history source fails or a future replenishment clears today's
stock signal.

Only direct Uzum observations are persisted. Calculated R75/R89 gaps never enter
the observation store. The R97 strict registry remains shadow-only.
"""

import asyncio
import importlib.util
import logging
import sys
from collections.abc import Mapping
from pathlib import Path
from typing import Any

from aiogram.types import Message

from app.loss_observation_store import (
    LossObservationStore,
    observations_from_products,
)
from loss_history.r96_manager_fbs_contract import (
    install_manager_fbs_contract,
    merge_manager_historical_fbo_report,
)
from loss_history.r97_registry_shadow import install_registry_shadow


_LEGACY_NAME = "_sellerpro_admin_loss_diagnostics_legacy_r96"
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
_ORIGINAL_BUILD_TEXT = _legacy.build_admin_loss_diagnostic_text
_ORIGINAL_MANAGER_HISTORY_MERGE = merge_manager_historical_fbo_report
LOGGER = logging.getLogger("admin_loss_diagnostics")

install_manager_fbs_contract()
install_registry_shadow()


def _registry_source_summary(status: Mapping[str, Any]) -> str:
    sources = status.get("history_r97_registry_source_status")
    if not isinstance(sources, Mapping):
        return "none"
    labels = (
        ("fbo_supplies", "FBO"),
        ("sales", "sales"),
        ("returns", "returns"),
        ("defects_writeoffs", "writeoffs"),
        ("compensations", "compensations"),
        ("stock", "stock"),
    )
    return ", ".join(
        f"{label}={'ok' if bool(sources.get(key)) else 'missing'}"
        for key, label in labels
    )


def _profile_paths(status: Mapping[str, Any], source: str) -> str:
    profile = status.get("history_r97_source_profile")
    if not isinstance(profile, Mapping):
        return "none"
    source_profile = profile.get(source)
    if not isinstance(source_profile, Mapping):
        return "none"
    paths = source_profile.get("field_paths")
    if not isinstance(paths, (list, tuple)):
        return "none"
    safe_paths = [
        str(value).strip()
        for value in paths
        if str(value).strip()
    ][:18]
    return ", ".join(safe_paths) or "none"


def _profile_enums(status: Mapping[str, Any], source: str) -> str:
    profile = status.get("history_r97_source_profile")
    if not isinstance(profile, Mapping):
        return "none"
    source_profile = profile.get(source)
    if not isinstance(source_profile, Mapping):
        return "none"
    enums = source_profile.get("enum_counts")
    if not isinstance(enums, Mapping):
        return "none"
    chunks: list[str] = []
    for field in sorted(enums):
        values = enums.get(field)
        if not isinstance(values, Mapping):
            continue
        rendered = "/".join(str(value) for value in list(values)[:8])
        if rendered:
            chunks.append(f"{field}={rendered}")
    return ", ".join(chunks[:8]) or "none"


def _manager_runtime_lines(status: Mapping[str, Any]) -> list[str]:
    version = _integer(status.get("history_manager_contract_version"))
    if version <= 0:
        return []
    hook_active = bool(status.get("history_manager_fbs_hook_active"))
    contract = _safe_text(
        status.get("history_manager_fbs_contract") or "unavailable",
        limit=260,
    )
    lines = [
        "",
        "<b>R97 manager runtime route:</b>",
        f"• Manager FBS contract: <code>v{version}</code>",
        f"• Manager FBS hook active: {_yes_no(hook_active)}",
        f"• Contract mode: <code>{contract}</code>",
    ]
    if not status.get("history_r97_registry_mode"):
        lines.append(
            "• R97 strict registry: <code>not reached</code> — source loading "
            "stopped before reconciliation."
        )
    return lines


def _observation_lines(status: Mapping[str, Any]) -> list[str]:
    if not status.get("history_r100_observation_attempted"):
        return []
    ok = bool(status.get("history_r100_observation_ok"))
    return [
        "",
        "<b>R100 — журнал официальных quantityMissing:</b>",
        f"• Сохранение снимка: {_yes_no(ok)}",
        (
            "• Прямых наблюдений: "
            f"<b>{_integer(status.get('history_r100_observations'))}</b> · "
            f"новых эпизодов: <b>{_integer(status.get('history_r100_opened'))}</b> · "
            f"закрыто нулём Uzum: <b>{_integer(status.get('history_r100_closed'))}</b>."
        ),
        (
            "• Конфликтов прямого quantityMissing: "
            f"<b>{_integer(status.get('history_r100_conflicts'))}</b>."
        ),
        "• Расчётные FBO-разрывы в этот журнал не записываются.",
    ]


def build_admin_loss_diagnostic_text(*args: Any, **kwargs: Any) -> str:
    """Append secret-free runtime/R97/R100 evidence without changing verdict."""

    text = _ORIGINAL_BUILD_TEXT(*args, **kwargs)
    status = kwargs.get("status")
    if not isinstance(status, Mapping):
        return text

    observation_lines = _observation_lines(status)
    if observation_lines:
        text += "\n" + "\n".join(observation_lines)

    runtime_lines = _manager_runtime_lines(status)
    if runtime_lines:
        text += "\n" + "\n".join(runtime_lines)

    if not status.get("history_r97_registry_mode"):
        return text

    exact_ready = bool(status.get("history_r97_registry_exact_ready"))
    shadow_ok = bool(status.get("history_r97_registry_shadow_ok"))
    block = _safe_text(
        status.get("history_r97_registry_block_reason") or "none",
        limit=260,
    )
    state = _safe_text(
        status.get("history_r97_registry_scan_state") or "unknown",
        limit=80,
    )
    finance_paths = _safe_text(_profile_paths(status, "finance"), limit=900)
    finance_enums = _safe_text(_profile_enums(status, "finance"), limit=500)
    return_paths = _safe_text(_profile_paths(status, "returns"), limit=700)
    lines = [
        "",
        "<b>R97 strict loss registry (shadow):</b>",
        f"• Shadow execution: {_yes_no(shadow_ok)}",
        f"• Exact registry ready: {_yes_no(exact_ready)}",
        f"• Registry state: <code>{state}</code>",
        (
            "• Normalized evidence: "
            f"{_integer(status.get('history_r97_registry_events'))} events · "
            f"{_integer(status.get('history_r97_registry_known_skus'))} SKU"
        ),
        (
            "• Exact confirmed by R97: "
            f"{_integer(status.get('history_r97_registry_confirmed_skus'))} SKU · "
            f"{_integer(status.get('history_r97_registry_confirmed_units'))} units"
        ),
        f"• Primary sources: <code>{_safe_text(_registry_source_summary(status), limit=300)}</code>",
        f"• Block reason: <code>{block}</code>",
        "• Market Plus: diagnostic comparison only; cannot confirm losses.",
        "",
        "<b>R97 source contract probe (safe field names only):</b>",
        f"• Finance paths: <code>{finance_paths}</code>",
        f"• Finance enums: <code>{finance_enums}</code>",
        f"• Return paths: <code>{return_paths}</code>",
    ]
    return text + "\n" + "\n".join(lines)


def _record_direct_missing_observations(
    *,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
) -> None:
    """Persist manager-cabinet quantityMissing before historical I/O starts."""

    scan_status["history_r100_observation_attempted"] = True
    try:
        observations = observations_from_products(
            list(products),
            source="manager_cabinet",
            language="ru",
        )
        metrics = LossObservationStore().record_scan(
            int(shop_id),
            observations,
        )
        scan_status.update(
            {
                "history_r100_observation_ok": True,
                "history_r100_observations": int(metrics.get("observations") or 0),
                "history_r100_opened": int(metrics.get("opened") or 0),
                "history_r100_updated": int(metrics.get("updated") or 0),
                "history_r100_unchanged": int(metrics.get("unchanged") or 0),
                "history_r100_closed": int(metrics.get("closed") or 0),
                "history_r100_conflicts": int(metrics.get("conflicts") or 0),
            }
        )
        LOGGER.info(
            "LOSS_R100_OBSERVATIONS shop=%s observations=%s opened=%s "
            "updated=%s unchanged=%s closed=%s conflicts=%s",
            int(shop_id),
            int(metrics.get("observations") or 0),
            int(metrics.get("opened") or 0),
            int(metrics.get("updated") or 0),
            int(metrics.get("unchanged") or 0),
            int(metrics.get("closed") or 0),
            int(metrics.get("conflicts") or 0),
        )
    except Exception as error:  # noqa: BLE001 - observation failure must not forge data
        scan_status.update(
            {
                "history_r100_observation_ok": False,
                "history_r100_observation_error": type(error).__name__,
            }
        )
        LOGGER.exception(
            "LOSS_R100_OBSERVATIONS_FAILED shop=%s error_type=%s",
            int(shop_id),
            type(error).__name__,
        )


async def _merge_manager_history_with_observation(
    client: Any,
    shop_id: int,
    products: Any,
    scan_status: dict[str, Any],
    merged: dict[Any, Any],
    row_key: Any,
    *,
    successful_filters: int,
    total_filters: int,
    unavailable_filters: Any,
    cabinet_client: Any | None = None,
) -> list[str]:
    _record_direct_missing_observations(
        shop_id=int(shop_id),
        products=products,
        scan_status=scan_status,
    )
    return await _ORIGINAL_MANAGER_HISTORY_MERGE(
        client,
        int(shop_id),
        products,
        scan_status,
        merged,
        row_key,
        successful_filters=int(successful_filters),
        total_filters=int(total_filters),
        unavailable_filters=unavailable_filters,
        cabinet_client=cabinet_client,
    )


def _sync_legacy_overrides() -> None:
    """Preserve runtime policy wrappers and tests that patch package symbols."""

    for name in (
        "_targets",
        "_load_manager_only_loss_rows",
        "build_admin_loss_diagnostic_workbook",
        "_send_snapshot",
        "build_admin_loss_diagnostic_text",
        "_trusted_positive_missing_source",
        "_trusted_zero_missing_source",
        "loss_diagnostic_verdict",
    ):
        value = globals().get(name)
        if value is not None:
            setattr(_legacy, name, value)


async def _run(
    runtime: Any,
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
    """Delegate unchanged, overriding only manager historical reconciliation."""

    _sync_legacy_overrides()
    normalized_mode = _source_mode(source_mode)
    if normalized_mode != _SOURCE_MODE_MANAGER:
        await _ORIGINAL_RUN(
            runtime,
            message,
            actor_id=actor_id,
            shop_id=shop_id,
            requested_owner_id=requested_owner_id,
            source_mode=source_mode,
        )
        return

    manager_runtime = dict(runtime)
    manager_runtime["merge_historical_fbo_report"] = (
        _merge_manager_history_with_observation
    )
    await _ORIGINAL_RUN(
        manager_runtime,
        message,
        actor_id=actor_id,
        shop_id=shop_id,
        requested_owner_id=requested_owner_id,
        source_mode=source_mode,
    )


def _schedule(
    runtime: dict[str, Any] | Any,
    message: Message,
    *,
    actor_id: int,
    shop_id: int,
    requested_owner_id: int | None = None,
    source_mode: str = _SOURCE_MODE_HYBRID,
) -> None:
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


def register_admin_loss_diagnostics(runtime: Any) -> None:
    install_manager_fbs_contract()
    install_registry_shadow()
    _legacy._schedule = _schedule
    _legacy._run = _run
    _ORIGINAL_REGISTER(runtime)
    LOGGER.info(
        "LOSS_DIAGNOSTICS_R100_LOADED: direct_quantity_missing_persistence=True "
        "manager_history_can_fail_after_observation=True registry_shadow=True "
        "registry_public=False shared_cabinet_unchanged=True "
        "seller_hybrid_unchanged=True"
    )


_legacy._schedule = _schedule
_legacy._run = _run

__all__ = [name for name in globals() if not name.startswith("__")]
