from __future__ import annotations

from loss_history import r93_cost_identity_strict as strict
from loss_history import r93_data_truth_boundaries as truth


def test_generic_raw_id_is_not_cost_alias() -> None:
    row = {"raw": {"id": 999999}, "sku_title": "Mutable title"}
    assert strict.strict_stable_cost_aliases(row) == []


def test_explicit_sku_barcode_and_article_are_cost_aliases() -> None:
    row = {
        "raw": {
            "skuId": 123,
            "sellerItemCode": "ART-7",
            "barcode": "460000000001",
        }
    }
    aliases = strict.strict_stable_cost_aliases(row)
    assert "123" in aliases
    assert "art-7" in aliases
    assert "460000000001" in aliases


def test_install_replaces_cost_alias_helper_used_by_finance_record() -> None:
    assert truth._stable_cost_aliases is strict.strict_stable_cost_aliases
    record = truth.finance_stock_record({"raw": {"id": 777}, "sku_title": "Same name"})
    assert record["identity_complete"] is False
    assert record["purchase_price"] is None
    assert str(record["sku_key"]).startswith("unresolved:")
