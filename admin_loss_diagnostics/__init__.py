from __future__ import annotations

"""R97 manager-loss diagnostic router with strict-registry shadow audit.

The legacy admin diagnostic in ``admin_loss_diagnostics.py`` remains the single
implementation of the command, workbook, permissions, locks and audit trail.
R96 still changes only the manager FBS history transport. R97 additionally
installs a read-only shadow reconciliation after the R89/R93 truth guards are
fully loaded.

The shadow writes diagnostics only. It cannot change client loss rows,
notifications, reports or the shared Uzum cabinet client.
"""

import asyncio
import importlib.util
import logging
import sys
from collections.abc import Mapping
from pathlib import Path
from typing import Any

from aiogram.types import Message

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
LOGGER = logging.getLogger("admin_loss_diagnostics")

# Safe to install at import time: R96 patches only the manager auxiliary FBS
# loader. R97 wraps only the already-installed loss reconciler and records
# shadow status fields without changing the production result.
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
        f"• R96 hook active: {_yes_no(hook_active)}",
        f"• Contract mode: <code>{contract}</code>",
    ]
    if not status.get("history_r97_registry_mode"):
        lines.append(
            "• R97 strict registry: <code>not reached</code> — source loading "
            "stopped before reconciliation."
        )
    return lines


def build_admin_loss_diagnostic_text(*args: Any, **kwargs: Any) -> str:
    """Append secret-free runtime/R97 evidence without changing the verdict."""

    text = _ORIGINAL_BUILD_TEXT(*args, **kwargs)
    status = kwargs.get("status")
    if not isinstance(status, Mapping):
        return text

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
        merge_manager_historical_fbo_report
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
    """Keep the legacy background-task ownership and priority semantics."""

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
    # Legacy decorators resolve these globals at call time. Redirect only the
    # scheduler/run hook; every handler, permission check and UI stays legacy.
    _legacy._schedule = _schedule
    _legacy._run = _run
    _ORIGINAL_REGISTER(runtime)
    LOGGER.info(
        "LOSS_DIAGNOSTICS_R97_LOADED: manager_left_out_report=False "
        "manager_fbs_sdk_contract=True registry_shadow=True registry_public=False "
        "shared_cabinet_unchanged=True seller_hybrid_unchanged=True"
    )


_legacy._schedule = _schedule
_legacy._run = _run

__all__ = [name for name in globals() if not name.startswith("__")]
