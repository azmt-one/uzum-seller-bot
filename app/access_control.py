from __future__ import annotations

import json
import os
import re
import sqlite3
from collections.abc import Callable
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any

ROLE_OWNER = "owner"
ROLE_SECURITY = "security"
ROLE_BILLING = "billing"
ROLE_OPERATIONS = "operations"
ROLE_SUPPORT = "support"
VALID_ROLES = {
    ROLE_OWNER,
    ROLE_SECURITY,
    ROLE_BILLING,
    ROLE_OPERATIONS,
    ROLE_SUPPORT,
}

PERMISSIONS = {
    ROLE_OWNER: {"*"},
    ROLE_SECURITY: {
        "users.view",
        "users.block",
        "roles.manage",
        "audit.view",
        "health.view",
    },
    ROLE_BILLING: {
        "users.view",
        "payments.view",
        "payments.decide",
        "subscriptions.manage",
        "renewals.send",
    },
    ROLE_OPERATIONS: {
        "users.view",
        "connections.view",
        "connections.decide",
        "broadcast.manage",
        "health.view",
        "analytics.view",
        "integrations.manage",
    },
    ROLE_SUPPORT: {
        "users.view",
        "connections.view",
        "payments.view",
        "health.view",
    },
}

ENV_ROLE_KEYS = {
    ROLE_OWNER: ("OWNER_IDS", "OWNER_TELEGRAM_ID", "OWNER_ID"),
    ROLE_SECURITY: ("SECURITY_IDS",),
    ROLE_BILLING: ("BILLING_IDS",),
    ROLE_OPERATIONS: ("OPERATIONS_IDS", "MANAGER_IDS", "ADMIN_IDS"),
    ROLE_SUPPORT: ("SUPPORT_IDS",),
}


def parse_ids(*keys: str) -> set[int]:
    result: set[int] = set()
    for key in keys:
        value = str(os.getenv(key, "") or "")
        for match in re.findall(r"(?<!\d)\d{5,20}(?!\d)", value):
            result.add(int(match))
    return result


def utc_now_text() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def init_access_tables(connection: sqlite3.Connection) -> None:
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS admin_role_assignments (
            telegram_id INTEGER NOT NULL,
            role TEXT NOT NULL,
            enabled INTEGER NOT NULL DEFAULT 1,
            assigned_by INTEGER,
            assigned_at TEXT NOT NULL,
            revoked_by INTEGER,
            revoked_at TEXT,
            PRIMARY KEY (telegram_id, role)
        )
        """
    )
    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS admin_audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            actor_id INTEGER NOT NULL,
            action TEXT NOT NULL,
            target_type TEXT,
            target_id TEXT,
            details_json TEXT NOT NULL DEFAULT '{}',
            created_at TEXT NOT NULL
        )
        """
    )
    connection.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_admin_audit_created
        ON admin_audit_log (created_at, actor_id)
        """
    )


@dataclass
class AccessControl:
    connect: Callable[[], sqlite3.Connection]

    def env_roles(self) -> dict[int, set[str]]:
        result: dict[int, set[str]] = {}
        for role, keys in ENV_ROLE_KEYS.items():
            for telegram_id in parse_ids(*keys):
                result.setdefault(telegram_id, set()).add(role)
        return result

    def roles_for(self, telegram_id: int) -> set[str]:
        result = set(self.env_roles().get(int(telegram_id), set()))
        with self.connect() as connection:
            init_access_tables(connection)
            rows = connection.execute(
                """
                SELECT role
                FROM admin_role_assignments
                WHERE telegram_id = ? AND enabled = 1
                """,
                (int(telegram_id),),
            ).fetchall()
        result.update(
            str(row["role"] if hasattr(row, "keys") else row[0])
            for row in rows
        )
        return result & VALID_ROLES

    def has(self, telegram_id: int | None, permission: str) -> bool:
        if telegram_id is None:
            return False
        for role in self.roles_for(int(telegram_id)):
            allowed = PERMISSIONS.get(role, set())
            if "*" in allowed or permission in allowed:
                return True
        return False

    def is_owner(self, telegram_id: int | None) -> bool:
        return bool(
            telegram_id is not None
            and ROLE_OWNER in self.roles_for(int(telegram_id))
        )

    def all_staff_ids(self) -> set[int]:
        result = set(self.env_roles())
        with self.connect() as connection:
            init_access_tables(connection)
            rows = connection.execute(
                """
                SELECT DISTINCT telegram_id
                FROM admin_role_assignments
                WHERE enabled = 1
                """,
            ).fetchall()
        result.update(
            int(row["telegram_id"] if hasattr(row, "keys") else row[0])
            for row in rows
        )
        return result

    def set_role(
        self,
        *,
        actor_id: int,
        telegram_id: int,
        role: str,
        enabled: bool,
    ) -> None:
        normalized = str(role or "").strip().lower()
        if normalized not in VALID_ROLES:
            raise ValueError(f"Unknown role: {role}")
        if not self.has(actor_id, "roles.manage"):
            raise PermissionError("Actor is not allowed to manage staff roles")
        if normalized == ROLE_OWNER and not self.is_owner(actor_id):
            raise PermissionError("Only an owner can change owner access")
        now = utc_now_text()
        with self.connect() as connection:
            init_access_tables(connection)
            connection.execute(
                """
                INSERT INTO admin_role_assignments (
                    telegram_id, role, enabled, assigned_by, assigned_at,
                    revoked_by, revoked_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT (telegram_id, role) DO UPDATE SET
                    enabled = excluded.enabled,
                    assigned_by = CASE
                        WHEN excluded.enabled = 1 THEN excluded.assigned_by
                        ELSE admin_role_assignments.assigned_by
                    END,
                    assigned_at = CASE
                        WHEN excluded.enabled = 1 THEN excluded.assigned_at
                        ELSE admin_role_assignments.assigned_at
                    END,
                    revoked_by = excluded.revoked_by,
                    revoked_at = excluded.revoked_at
                """,
                (
                    int(telegram_id),
                    normalized,
                    1 if enabled else 0,
                    int(actor_id) if enabled else None,
                    now,
                    None if enabled else int(actor_id),
                    None if enabled else now,
                ),
            )
            connection.commit()
        self.audit(
            actor_id=actor_id,
            action="role.grant" if enabled else "role.revoke",
            target_type="user",
            target_id=str(telegram_id),
            details={"role": normalized},
        )

    def audit(
        self,
        *,
        actor_id: int,
        action: str,
        target_type: str = "",
        target_id: str = "",
        details: dict[str, Any] | None = None,
    ) -> None:
        with self.connect() as connection:
            init_access_tables(connection)
            connection.execute(
                """
                INSERT INTO admin_audit_log (
                    actor_id, action, target_type, target_id,
                    details_json, created_at
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    int(actor_id),
                    str(action),
                    str(target_type or ""),
                    str(target_id or ""),
                    json.dumps(details or {}, ensure_ascii=False, default=str),
                    utc_now_text(),
                ),
            )
            connection.commit()
