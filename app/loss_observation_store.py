from __future__ import annotations

"""Persistent observations of Uzum's authoritative ``quantityMissing`` field.

R100 deliberately stores observations, not calculated FBO balance gaps.  The
purpose is to preserve information that disappears from a current stock
snapshot after later replenishment or other warehouse movements.

An episode opens when Uzum reports ``quantityMissing > 0`` for a SKU. Repeated
snapshots update the same episode and never sum the same loss twice. A later
explicit ``quantityMissing == 0`` closes the current episode but does not erase
its historical maximum. Closing means only that the current Uzum signal cleared;
it is not treated as proof of compensation.
"""

import os
import sqlite3
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any

POLICY_VERSION = 100
SOURCE_FIELD = "quantityMissing"
APPROVED_SOURCES = frozenset({"seller_openapi", "manager_cabinet"})


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def default_db_path() -> str:
    return str(os.getenv("DB_PATH") or "").strip() or "bot.db"


def _text(value: Any) -> str:
    return " ".join(str(value or "").split())


def _int_identifier(value: Any) -> str:
    text = _text(value)
    return text if text and text not in {"0", "None"} else ""


@dataclass(frozen=True)
class MissingObservation:
    sku_key: str
    quantity: int
    source: str
    product_id: str = ""
    sku_id: str = ""
    barcode: str = ""
    seller_item_code: str = ""
    product_title: str = ""
    sku_title: str = ""

    def normalized(self) -> "MissingObservation":
        quantity = int(self.quantity)
        if quantity < 0:
            raise ValueError("quantityMissing must be non-negative")
        source = _text(self.source)
        if source not in APPROVED_SOURCES:
            raise ValueError("untrusted quantityMissing source")
        sku_key = _text(self.sku_key)
        if not sku_key:
            raise ValueError("sku_key is required")
        return MissingObservation(
            sku_key=sku_key,
            quantity=quantity,
            source=source,
            product_id=_int_identifier(self.product_id),
            sku_id=_int_identifier(self.sku_id),
            barcode=_text(self.barcode),
            seller_item_code=_text(self.seller_item_code),
            product_title=_text(self.product_title),
            sku_title=_text(self.sku_title),
        )


class LossObservationStore:
    def __init__(self, path: str | None = None) -> None:
        self.path = str(path or default_db_path())
        folder = os.path.dirname(self.path)
        if folder:
            os.makedirs(folder, exist_ok=True)
        self._init()

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.path, timeout=10.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA busy_timeout=10000")
        return conn

    def _init(self) -> None:
        with self.connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS loss_observation_coverage (
                    shop_id INTEGER PRIMARY KEY,
                    first_observed_at TEXT NOT NULL,
                    last_observed_at TEXT NOT NULL,
                    source_field TEXT NOT NULL,
                    policy_version INTEGER NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS loss_observation_episodes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    shop_id INTEGER NOT NULL,
                    sku_key TEXT NOT NULL,
                    product_id TEXT,
                    sku_id TEXT,
                    barcode TEXT,
                    seller_item_code TEXT,
                    product_title TEXT,
                    sku_title TEXT,
                    source TEXT NOT NULL,
                    source_field TEXT NOT NULL,
                    opened_at TEXT NOT NULL,
                    last_seen_at TEXT NOT NULL,
                    closed_at TEXT,
                    close_reason TEXT,
                    max_missing INTEGER NOT NULL,
                    latest_missing INTEGER NOT NULL,
                    policy_version INTEGER NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE UNIQUE INDEX IF NOT EXISTS ux_loss_observation_active_episode
                ON loss_observation_episodes(shop_id, sku_key)
                WHERE closed_at IS NULL
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS ix_loss_observation_shop_opened
                ON loss_observation_episodes(shop_id, opened_at)
                """
            )
            conn.commit()

    @staticmethod
    def _metadata_values(obs: MissingObservation) -> tuple[str, ...]:
        return (
            obs.product_id,
            obs.sku_id,
            obs.barcode,
            obs.seller_item_code,
            obs.product_title,
            obs.sku_title,
        )

    def record_scan(
        self,
        shop_id: int,
        observations: Iterable[MissingObservation],
        *,
        observed_at: str | None = None,
    ) -> dict[str, int]:
        """Persist one direct-Uzum snapshot without double-counting repeats."""

        normalized_shop = int(shop_id)
        if normalized_shop <= 0:
            raise ValueError("shop_id must be positive")
        timestamp = _text(observed_at) or _now_iso()

        by_key: dict[str, MissingObservation] = {}
        conflicted_keys: set[str] = set()
        for raw in observations:
            obs = raw.normalized()
            if obs.sku_key in conflicted_keys:
                continue
            previous = by_key.get(obs.sku_key)
            if previous is None:
                by_key[obs.sku_key] = obs
                continue
            if previous.quantity != obs.quantity:
                conflicted_keys.add(obs.sku_key)
                by_key.pop(obs.sku_key, None)
                continue
            # Prefer manager-cabinet metadata when the quantity agrees.
            if previous.source != "manager_cabinet" and obs.source == "manager_cabinet":
                by_key[obs.sku_key] = obs

        metrics = {
            "observations": len(by_key),
            "opened": 0,
            "updated": 0,
            "unchanged": 0,
            "closed": 0,
            "zero_without_episode": 0,
            "conflicts": len(conflicted_keys),
        }
        if not by_key:
            return metrics

        with self.connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            conn.execute(
                """
                INSERT INTO loss_observation_coverage(
                    shop_id, first_observed_at, last_observed_at,
                    source_field, policy_version
                ) VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(shop_id) DO UPDATE SET
                    last_observed_at=excluded.last_observed_at,
                    source_field=excluded.source_field,
                    policy_version=excluded.policy_version
                """,
                (
                    normalized_shop,
                    timestamp,
                    timestamp,
                    SOURCE_FIELD,
                    POLICY_VERSION,
                ),
            )

            for obs in by_key.values():
                active = conn.execute(
                    """
                    SELECT * FROM loss_observation_episodes
                    WHERE shop_id=? AND sku_key=? AND closed_at IS NULL
                    LIMIT 1
                    """,
                    (normalized_shop, obs.sku_key),
                ).fetchone()
                metadata = self._metadata_values(obs)

                if obs.quantity > 0 and active is None:
                    conn.execute(
                        """
                        INSERT INTO loss_observation_episodes(
                            shop_id, sku_key, product_id, sku_id, barcode,
                            seller_item_code, product_title, sku_title,
                            source, source_field, opened_at, last_seen_at,
                            max_missing, latest_missing, policy_version
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            normalized_shop,
                            obs.sku_key,
                            *metadata,
                            obs.source,
                            SOURCE_FIELD,
                            timestamp,
                            timestamp,
                            obs.quantity,
                            obs.quantity,
                            POLICY_VERSION,
                        ),
                    )
                    metrics["opened"] += 1
                    continue

                if obs.quantity > 0 and active is not None:
                    changed = int(active["latest_missing"] or 0) != obs.quantity
                    conn.execute(
                        """
                        UPDATE loss_observation_episodes
                        SET product_id=?, sku_id=?, barcode=?, seller_item_code=?,
                            product_title=?, sku_title=?, source=?, last_seen_at=?,
                            max_missing=MAX(max_missing, ?), latest_missing=?,
                            policy_version=?
                        WHERE id=?
                        """,
                        (
                            *metadata,
                            obs.source,
                            timestamp,
                            obs.quantity,
                            obs.quantity,
                            POLICY_VERSION,
                            int(active["id"]),
                        ),
                    )
                    metrics["updated" if changed else "unchanged"] += 1
                    continue

                if obs.quantity == 0 and active is not None:
                    conn.execute(
                        """
                        UPDATE loss_observation_episodes
                        SET product_id=?, sku_id=?, barcode=?, seller_item_code=?,
                            product_title=?, sku_title=?, source=?, last_seen_at=?,
                            latest_missing=0, closed_at=?,
                            close_reason='official_quantityMissing_zero',
                            policy_version=?
                        WHERE id=?
                        """,
                        (
                            *metadata,
                            obs.source,
                            timestamp,
                            timestamp,
                            POLICY_VERSION,
                            int(active["id"]),
                        ),
                    )
                    metrics["closed"] += 1
                    continue

                metrics["zero_without_episode"] += 1

            conn.commit()
        return metrics

    def coverage(self, shop_id: int) -> dict[str, Any] | None:
        with self.connect() as conn:
            row = conn.execute(
                "SELECT * FROM loss_observation_coverage WHERE shop_id=?",
                (int(shop_id),),
            ).fetchone()
        return dict(row) if row is not None else None

    def list_episodes(
        self,
        shop_id: int,
        *,
        active_only: bool = False,
    ) -> list[dict[str, Any]]:
        where = "shop_id=?"
        if active_only:
            where += " AND closed_at IS NULL"
        with self.connect() as conn:
            rows = conn.execute(
                f"""
                SELECT * FROM loss_observation_episodes
                WHERE {where}
                ORDER BY opened_at, id
                """,
                (int(shop_id),),
            ).fetchall()
        return [dict(row) for row in rows]


def observations_from_products(
    products: Iterable[Any],
    *,
    source: str,
    language: str = "ru",
) -> list[MissingObservation]:
    """Extract direct ``quantityMissing`` values, including explicit zeros."""

    if _text(source) not in APPROVED_SOURCES:
        return []
    # Local imports keep this store independent from the reporting module at
    # database initialization time and avoid a circular import.
    from formatters import flatten_sku_rows
    from loss_monitoring import observe_loss_quantities

    result: list[MissingObservation] = []
    for product in products:
        if not isinstance(product, Mapping):
            continue
        for flattened in flatten_sku_rows([product], lang=language):
            row = dict(flattened)
            raw = row.get("raw")
            if not isinstance(raw, Mapping):
                continue
            observed = observe_loss_quantities(raw)
            if not observed.missing_available or observed.missing is None:
                continue
            quantity = int(observed.missing)
            sku_key = _text(
                row.get("sku_id")
                or row.get("barcode")
                or row.get("seller_item_code")
                or row.get("sku_full_title")
                or row.get("sku_title")
            )
            if not sku_key:
                continue
            result.append(
                MissingObservation(
                    sku_key=sku_key,
                    quantity=quantity,
                    source=_text(source),
                    product_id=_int_identifier(row.get("product_id")),
                    sku_id=_int_identifier(row.get("sku_id")),
                    barcode=_text(row.get("barcode")),
                    seller_item_code=_text(row.get("seller_item_code")),
                    product_title=_text(row.get("product_title")),
                    sku_title=_text(row.get("sku_full_title") or row.get("sku_title")),
                )
            )
    return result


__all__ = [
    "APPROVED_SOURCES",
    "LossObservationStore",
    "MissingObservation",
    "POLICY_VERSION",
    "SOURCE_FIELD",
    "default_db_path",
    "observations_from_products",
]
