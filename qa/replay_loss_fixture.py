from __future__ import annotations

"""Deterministic offline replay for FBO loss reconciliation.

Usage:
    python qa/replay_loss_fixture.py capture.json [result.json]

The capture format intentionally contains only normalized marketplace data and
never credentials:
{
  "shop_id": 41000,
  "language": "ru",
  "products": [...],
  "invoices": [{"header": {...}, "_r70_items": [...]}],
  "returns": [...],
  "fbs_orders": [...],
  "finance_orders": [...],
  "movement_complete": true,
  "catalog_complete": true
}

This lets a live incident be frozen once and replayed locally/CI until the
algorithm is correct, instead of repeatedly deploying guesses to BotHost.
"""

import json
import sys
from pathlib import Path
from typing import Any

import loss_history
from loss_history import r70_loss_reconciliation as r70
from loss_history import r75_flow_reconciliation as r75


def run_fixture(payload: dict[str, Any]) -> dict[str, Any]:
    shop_id = int(payload.get("shop_id") or 0)
    if shop_id <= 0:
        raise ValueError("shop_id must be a positive integer")

    result = r75.reconcile_flow(
        loss_history,
        r70,
        {},
        payload.get("products") or [],
        payload.get("invoices") or [],
        payload.get("returns") or [],
        payload.get("fbs_orders") or [],
        payload.get("finance_orders") or [],
        shop_id=shop_id,
        language=str(payload.get("language") or "ru"),
        movement_complete=bool(payload.get("movement_complete", True)),
        catalog_complete=bool(payload.get("catalog_complete", True)),
        status_seed=payload.get("status_seed") or {},
    )
    status = dict(result.status)
    return {
        "shop_id": shop_id,
        "candidate_skus": len(result.rows),
        "candidate_units": sum(int(row.get("missing") or 0) for row in result.rows),
        "ledger_rows": len(status.get("history_sku_diagnostics") or []),
        "shipped_skus": int(status.get("history_flow_shipped_skus") or 0),
        "shipped_units": int(status.get("history_flow_shipped_units") or 0),
        "invoice_unmapped_lines": int(status.get("history_flow_invoice_unmapped_lines") or 0),
        "invoice_ambiguous_lines": int(status.get("history_flow_invoice_ambiguous_lines") or 0),
        "outbound_unmapped": int(status.get("history_flow_unmapped_outbound") or 0),
        "outbound_ambiguous": int(status.get("history_flow_ambiguous_outbound") or 0),
        "history_error": str(status.get("history_error") or ""),
        "authoritative": bool(status.get("history_authoritative")),
        "partial_verified": bool(status.get("history_partial_verified")),
        "mapping_samples": list(status.get("history_flow_mapping_samples") or []),
        "rows": list(result.rows),
        "ledger": list(status.get("history_sku_diagnostics") or []),
    }


def main(argv: list[str]) -> int:
    if len(argv) not in {2, 3}:
        print("usage: python qa/replay_loss_fixture.py capture.json [result.json]", file=sys.stderr)
        return 2
    source = Path(argv[1])
    payload = json.loads(source.read_text(encoding="utf-8"))
    if not isinstance(payload, dict):
        raise ValueError("capture root must be an object")
    output = run_fixture(payload)
    rendered = json.dumps(output, ensure_ascii=False, indent=2, sort_keys=True)
    if len(argv) == 3:
        Path(argv[2]).write_text(rendered + "\n", encoding="utf-8")
    else:
        print(rendered)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
