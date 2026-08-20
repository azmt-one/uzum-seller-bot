from __future__ import annotations

from loss_history import r93_cost_cache_truth as cache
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


def test_generic_raw_id_is_not_persisted_as_sku_id() -> None:
    record = truth.finance_stock_record(
        {"raw": {"id": 777, "purchasePrice": 12500}, "sku_title": "Same name"}
    )
    assert record["sku_id"] == ""
    assert record["identity_complete"] is False
    assert record["purchase_price"] is None
    assert str(record["sku_key"]).startswith("unresolved:")


def test_legacy_cached_sku_id_alone_is_not_trusted() -> None:
    rows = [
        {
            "sku_id": "777",
            "barcode": "",
            "seller_item_code": "",
        }
    ]
    assert strict.strict_cache_aliases_from_db(rows, str.lower) == set()


def test_legacy_cache_keeps_barcode_and_seller_code_provenance() -> None:
    rows = [
        {
            "sku_id": "777",
            "barcode": "460000000001",
            "seller_item_code": "ART-7",
        }
    ]
    assert strict.strict_cache_aliases_from_db(rows, str.lower) == {
        "460000000001",
        "art-7",
    }


def test_install_replaces_runtime_helpers() -> None:
    assert truth._stable_cost_aliases is strict.strict_stable_cost_aliases
    assert truth.finance_stock_record is strict.strict_finance_stock_record
    assert cache.stable_cost_aliases_from_db is strict.strict_cache_aliases_from_db
