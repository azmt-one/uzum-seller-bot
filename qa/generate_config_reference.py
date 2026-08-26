from __future__ import annotations

import ast
import json
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
SOURCE_FILES = [
    ROOT / "main.py",
    ROOT / "db.py",
    ROOT / "uzum_cabinet.py",
    *sorted((ROOT / "app").glob("*.py")),
]
EXTRA_DEFAULTS = {
    "OWNER_IDS": "",
    "OWNER_TELEGRAM_ID": "",
    "OWNER_ID": "",
    "SECURITY_IDS": "",
    "BILLING_IDS": "",
    "OPERATIONS_IDS": "",
    "MANAGER_IDS": "",
    "ADMIN_IDS": "",
    "SUPPORT_IDS": "",
}
SENSITIVE = {
    "TELEGRAM_BOT_TOKEN",
    "TELEGRAM_TOKEN",
    "TOKEN",
    "ENCRYPTION_KEY",
    "ENCRYPTION_KEYS",
    "SELLER_ENCRYPTION_KEYS",
    "MANAGER_ENCRYPTION_KEYS",
    "PROFILE_ENCRYPTION_KEYS",
    "FBO_CABINET_ACCESS_TOKEN",
    "FBO_CABINET_REFRESH_TOKEN",
    "WEB_SYNC_SECRET",
    "PAYMENT_REQUISITES",
}
LEGACY_ALIASES = {
    "TELEGRAM_TOKEN",
    "TOKEN",
    "BOT_DB_PATH",
    "OWNER_TELEGRAM_ID",
    "OWNER_ID",
    "MANAGER_IDS",
    "ADMIN_IDS",
    "MANAGER_SERVICE_PHONE",
    "STAFF_PHONE",
    "BOT_STAFF_PHONE",
    "TECHNICAL_STAFF_PHONE",
}
DESCRIPTIONS = {
    "TELEGRAM_BOT_TOKEN": "Telegram Bot API token from BotFather.",
    "DB_PATH": "Persistent SQLite path; production default is /app/data/bot.db.",
    "ENCRYPTION_KEY": "Legacy single Fernet key. Keep unchanged during an ordinary update.",
    "ENCRYPTION_KEYS": "Rotation key ring in NEW,OLD order. First key encrypts new values.",
    "SELLER_ENCRYPTION_KEYS": "Dedicated NEW,OLD key ring for seller API keys; falls back to ENCRYPTION_KEYS.",
    "MANAGER_ENCRYPTION_KEYS": "Dedicated NEW,OLD key ring for the shared manager session; falls back to ENCRYPTION_KEYS.",
    "PROFILE_ENCRYPTION_KEYS": "Dedicated NEW,OLD key ring for encrypted claim profiles; falls back to ENCRYPTION_KEYS.",
    "OWNER_IDS": "Comma-separated Telegram IDs with irreversible owner privileges.",
    "FBO_BOOKING_LIVE_ENABLED": "First live-booking safety switch; keep 0 outside an approved pilot.",
    "FBO_BOOKING_LIVE_ACK": "Second live-booking acknowledgement. Required exact value is documented.",
    "FBO_RESCHEDULE_ENABLED": "Enable one-shot earlier-slot replacement only with the r42 acknowledgement.",
    "FBO_RESCHEDULE_ACK": "Exact r42 acknowledgement required before an existing FBO slot may be replaced.",
    "FBO_SLOT_URGENT_INTERVAL_SECONDS": "Polling interval for an approved earlier-slot interception; clamped to 10-30 seconds.",
    "FBS_INITIAL_LOOKBACK_MINUTES": "Fresh-order recovery window used when the durable FBS cursor is initialized.",
    "LOSS_DEFECT_CHECK_INTERVAL_SECONDS": "Interval between checks for new loss and defect counter increases.",
    "LOSS_REPORT_CACHE_SECONDS": "Cache lifetime for manual loss reports; background loss checks always request fresh data.",
    "LOSS_REPORT_FILTERS": "Product API filters scanned for cumulative loss and defect counters.",
    "LOSS_REPORT_MAX_PAGES": "Maximum Product API pages checked for each loss-report filter.",
    "LOSS_REPORT_MAX_REQUESTS": "Total Product API request budget shared by ALL, ARCHIVE and DEFECTED scans.",
    "UZUM_API_MIN_INTERVAL_SECONDS": "Minimum per-token interval enforced by the shared priority scheduler.",
    "UZUM_API_MAX_CONCURRENT": "Global cap for concurrent Uzum Seller API requests.",
    "SQLITE_BUSY_TIMEOUT_MS": "SQLite lock wait timeout for every connection.",
    "CABINET_READ_CONCURRENCY": "Maximum concurrent read-only cabinet requests.",
    "CABINET_WRITE_CONCURRENCY": "Maximum concurrent cabinet mutations; keep at 1 unless Uzum documents otherwise.",
    "CABINET_API_MIN_INTERVAL_SECONDS": "Minimum interval between requests sharing the manager session.",
    "CABINET_API_429_BASE_DELAY_SECONDS": "Initial manager-session cooldown after an Uzum 429 response.",
    "CABINET_API_429_MAX_DELAY_SECONDS": "Maximum manager-session cooldown after repeated Uzum 429 responses.",
    "REVIEW_AUTO_REPLY_ENABLED": "Global safety switch for per-shop automatic review replies.",
    "REVIEW_AUTO_REPLY_MAX_PER_CYCLE": "Maximum automatic review writes per shop/user watcher cycle.",
    "WEB_ALLOWED_ORIGINS": "Comma-separated exact HTTPS origins accepted by the optional web bridge.",
    "SOURCE_REVISION": "Immutable source commit or release revision shown in health metadata.",
    "RELEASE_ARTIFACT_SHA256": "Expected SHA-256 of the installed release artifact.",
}


def discover() -> dict[str, str]:
    result = dict(EXTRA_DEFAULTS)
    for path in SOURCE_FILES:
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not (
                isinstance(node, ast.Call)
                and isinstance(node.func, ast.Attribute)
                and isinstance(node.func.value, ast.Name)
                and node.func.value.id == "os"
                and node.func.attr == "getenv"
                and node.args
                and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)
            ):
                continue
            key = node.args[0].value
            default = ""
            if len(node.args) > 1 and isinstance(node.args[1], ast.Constant):
                value = node.args[1].value
                default = "" if value is None else str(value)
            result.setdefault(key, default)
    return dict(sorted(result.items()))


def value_kind(default: str) -> str:
    if default in {"0", "1"}:
        return "boolean-string"
    try:
        int(default)
    except ValueError:
        try:
            float(default)
        except ValueError:
            return "string"
        return "number-string"
    return "integer-string"


def schema_for(values: dict[str, str]) -> dict[str, Any]:
    properties: dict[str, Any] = {}
    for key, default in values.items():
        item: dict[str, Any] = {
            "type": "string",
            "default": default,
            "description": DESCRIPTIONS.get(
                key,
                "Seller.pro.uz runtime setting.",
            ),
            "x-value-type": value_kind(default),
        }
        if key in SENSITIVE:
            item["writeOnly"] = True
        if default in {"0", "1"}:
            item["enum"] = ["0", "1"]
        properties[key] = item
    return {
        "$schema": "https://json-schema.org/draft/2020-12/schema",
        "$id": "https://seller.pro.uz/config.schema.json",
        "title": "Seller.pro.uz r34 environment",
        "type": "object",
        "additionalProperties": False,
        "properties": properties,
        "required": [
            "TELEGRAM_BOT_TOKEN",
            "DB_PATH",
            "ENCRYPTION_KEY",
            "OWNER_IDS",
        ],
        "x-sensitive": sorted(SENSITIVE),
        "x-legacy-aliases": sorted(LEGACY_ALIASES),
        "x-live-booking-ack": "R34-I-ACCEPT-LIVE-BOOKING-RISK",
        "x-reschedule-ack": "R42-I-ACCEPT-ONE-TIMESLOT-CHANGE",
    }


def write_example(values: dict[str, str]) -> None:
    lines = [
        "# Seller.pro.uz r34 — canonical environment variables",
        "# Copy values from the current production service. Never rotate keys",
        "# merely because you install this update.",
        "",
    ]
    previous_group = ""
    for key, default in values.items():
        if key in LEGACY_ALIASES:
            continue
        group = key.split("_", 1)[0]
        if group != previous_group:
            lines.extend([f"# [{group}]", ""])
            previous_group = group
        value = "" if key in SENSITIVE else default.replace("\n", "\\n")
        lines.append(f"{key}={value}")
    lines.extend(
        [
            "",
            "# Legacy aliases are accepted for compatibility but must not be",
            "# configured together with their canonical setting. See CONFIGURATION.md.",
            "",
        ]
    )
    (ROOT / ".env.example").write_text(
        "\n".join(lines),
        encoding="utf-8",
    )


def main() -> None:
    values = discover()
    (ROOT / "config.schema.json").write_text(
        json.dumps(
            schema_for(values),
            ensure_ascii=False,
            indent=2,
            sort_keys=True,
        )
        + "\n",
        encoding="utf-8",
    )
    write_example(values)


if __name__ == "__main__":
    main()
