from __future__ import annotations

from collections.abc import Mapping
from types import SimpleNamespace

from loss_history import r87_live_quantity_evidence as r87


class _Legacy:
    @staticmethod
    def _first(source, *names):
        if not isinstance(source, Mapping):
            return None
        folded = {str(key).casefold(): value for key, value in source.items()}
        for name in names:
            value = folded.get(str(name).casefold())
            if value not in (None, ""):
                return value
        return None


def test_r87_preserves_parent_context_when_multiple_zero_children_cannot_be_guessed():
    payload = {
        "productForInvoiceDtoList": [
            {
                "id": 77,
                "productTitle": "Product",
                "quantityToStock": 12,
                "quantityAccepted": 11,
                "skuForInvoiceDtoList": [
                    {
                        "id": 1001,
                        "skuTitle": "A",
                        "quantityToStock": 0,
                        "quantityAccepted": 0,
                    },
                    {
                        "id": 1002,
                        "skuTitle": "B",
                        "quantityToStock": 0,
                        "quantityAccepted": 0,
                    },
                ],
            }
        ]
    }

    rows, _stats = r87._normalize_detail_items_r87(payload, _Legacy())

    assert len(rows) == 2
    assert [row["quantityToStock"] for row in rows] == [0, 0]
    assert [row["quantityAccepted"] for row in rows] == [0, 0]
    assert all(row["_r87_context_exact"] is True for row in rows)
    assert all(row["_r87_parent_quantityToStock"] == 12 for row in rows)
    assert all(row["_r87_parent_quantityAccepted"] == 11 for row in rows)
    assert all(row["_r87_sibling_count"] == 2 for row in rows)
    assert all("quantityToStock" in row["_r87_child_keys"] for row in rows)
    assert all("skuForInvoiceDtoList" in row["_r87_parent_keys"] for row in rows)


def test_r87_snapshot_evidence_distinguishes_child_zero_from_positive_parent_and_header():
    snapshot = SimpleNamespace(
        invoices=(
            {
                "header": {
                    "id": 501,
                    "totalToStock": 20,
                    "totalAccepted": 19,
                    "status": "ACCEPTED",
                },
                "_r70_items": [
                    {
                        "skuId": 1001,
                        "skuTitle": "A",
                        "quantityToStock": 0,
                        "quantityAccepted": 0,
                        "_r87_context_exact": True,
                        "_r87_raw_child_quantityToStock": 0,
                        "_r87_raw_child_quantityAccepted": 0,
                        "_r87_parent_quantityToStock": 12,
                        "_r87_parent_quantityAccepted": 11,
                        "_r87_sibling_count": 2,
                        "_r87_parent_id": 77,
                        "_r87_parent_keys": "id,quantityAccepted,quantityToStock,skuForInvoiceDtoList",
                        "_r87_child_keys": "id,quantityAccepted,quantityToStock,skuTitle",
                    }
                ],
            },
        )
    )

    evidence = r87._snapshot_evidence(
        snapshot,
        invoice_source="seller_plus_manager_cabinet_invoice_union",
    )

    assert evidence["history_r87_union_lines"] == 1
    assert evidence["history_r87_union_positive_baseline_lines"] == 0
    assert evidence["history_r87_union_zero_baseline_lines"] == 1
    assert evidence["history_r87_union_parent_positive_child_zero_lines"] == 1
    assert evidence["history_r87_union_header_positive_invoices"] == 1
    sample = evidence["history_r87_quantity_debug"][0]
    assert sample["invoice_id"] == "501"
    assert sample["sku_id"] == "1001"
    assert sample["parent_to_stock"] == 12
    assert sample["header_to_stock"] == 20
    assert sample["normalized_to_stock"] == 0


def test_r87_shadow_payload_exports_compact_quantity_evidence_without_raw_body_values():
    live_status = {
        "history_attempted": True,
        "history_error": "flow_mapping_incomplete",
        "history_formula_version": 22,
        "history_r87_union_positive_baseline_lines": 0,
        "history_r87_union_zero_baseline_lines": 2840,
        "history_r87_union_missing_baseline_lines": 0,
        "history_r87_union_raw_child_positive_lines": 0,
        "history_r87_union_parent_positive_child_zero_lines": 1200,
        "history_r87_union_header_positive_invoices": 300,
        "history_r87_union_peer_recovered_lines": 0,
        "history_r87_union_conflict_lines": 0,
        "history_r87_context_mismatch_lines": 0,
        "history_r87_quantity_debug": [
            {
                "invoice_id": "501",
                "sku_id": "1001",
                "raw_child_to_stock": 0,
                "raw_child_accepted": 0,
                "parent_to_stock": 12,
                "parent_accepted": 11,
                "normalized_to_stock": 0,
                "normalized_accepted": 0,
                "header_to_stock": 20,
                "header_accepted": 19,
                "sibling_count": 2,
                "child_keys": "id,quantityAccepted,quantityToStock",
                "parent_keys": "id,quantityAccepted,quantityToStock,skuForInvoiceDtoList",
                "header_keys": "id,status,totalAccepted,totalToStock",
                "raw_secret": "must-not-be-exported",
            }
        ],
    }

    payload = r87._shadow_status_payload_r87(live_status, {})

    assert payload["history_r87_union_zero_baseline_lines"] == 2840
    assert payload["history_live_shadow_r87_union_header_positive_invoices"] == 300
    assert ";r87_v=22" in payload["history_error"]
    assert ";r87_parent_pos_child_zero=1200" in payload["history_error"]
    assert "child=0/0" in payload["history_error"]
    assert "must-not-be-exported" not in payload["history_error"]
