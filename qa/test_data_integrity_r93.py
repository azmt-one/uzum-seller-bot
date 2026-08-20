from __future__ import annotations

import unittest

from app.data_integrity import (
    DataStatus,
    DataValidationError,
    IncompleteDataError,
    PaginationEvidence,
    TruthSnapshot,
)


class DataIntegrityR93Tests(unittest.TestCase):
    def test_pagination_rejects_missing_server_rows(self) -> None:
        evidence = PaginationEvidence(
            endpoint="/v1/finance/orders",
            shop_id=41000,
            page_size=100,
            max_pages=1,
        )
        evidence.observe(
            {"totalElements": 850, "content": [{}] * 100},
            page=0,
            records=100,
        )
        evidence.mark_limit()
        with self.assertRaises(IncompleteDataError):
            evidence.require_complete()

    def test_pagination_rejects_metadata_that_changes(self) -> None:
        evidence = PaginationEvidence(
            endpoint="/v1/product/shop/:shop_id",
            shop_id=41000,
            page_size=2,
            max_pages=3,
        )
        evidence.observe({"totalElements": 4}, page=0, records=2)
        with self.assertRaises(DataValidationError):
            evidence.observe({"totalElements": 5}, page=1, records=2)

    def test_pagination_rejects_unknown_empty_object_shape(self) -> None:
        evidence = PaginationEvidence(
            endpoint="/v2/fbs/orders",
            shop_id=41000,
            page_size=50,
            max_pages=1,
        )
        with self.assertRaises(DataValidationError):
            evidence.observe({"status": "ok"}, page=0, records=0)

    def test_pagination_accepts_explicit_empty_collection(self) -> None:
        evidence = PaginationEvidence(
            endpoint="/v2/fbs/orders",
            shop_id=41000,
            page_size=50,
            max_pages=1,
        )
        evidence.observe({"content": []}, page=0, records=0)
        evidence.require_complete()

    def test_verified_empty_is_not_unavailable(self) -> None:
        snapshot = TruthSnapshot.build(
            kind="loss",
            shop_id=41000,
            status=DataStatus.SUCCESS_EMPTY,
            rows=[],
            source_endpoint="/v1/product/shop/:shop_id",
            source_scope="seller_api",
            fetched_at="2026-08-20T10:00:00+00:00",
        )
        self.assertEqual(snapshot.total("quantity"), 0)
        self.assertEqual(snapshot.status, DataStatus.SUCCESS_EMPTY)

        unavailable = TruthSnapshot.build(
            kind="loss",
            shop_id=41000,
            status=DataStatus.API_ERROR,
            rows=[],
            source_endpoint="/v1/product/shop/:shop_id",
            source_scope="seller_api",
            fetched_at="2026-08-20T10:00:00+00:00",
        )
        with self.assertRaises(Exception):
            unavailable.total("quantity")

    def test_all_surfaces_project_the_same_immutable_snapshot(self) -> None:
        snapshot = TruthSnapshot.build(
            kind="loss",
            shop_id=41000,
            status=DataStatus.SUCCESS_WITH_DATA,
            rows=[
                {"sku_id": "SKU-A", "quantity": 2},
                {"sku_id": "SKU-B", "quantity": 3},
            ],
            source_endpoint="/v1/product/shop/:shop_id",
            source_scope="seller_api",
            fetched_at="2026-08-20T10:00:00+00:00",
        )
        projections = [
            snapshot.projection(surface, quantity_field="quantity")
            for surface in ("notification", "telegram", "excel", "pdf")
        ]
        self.assertEqual({item["quantity"] for item in projections}, {5.0})
        self.assertEqual({item["snapshot_id"] for item in projections}, {snapshot.snapshot_id})
        self.assertEqual(
            [item["sku_id"] for item in projections[0]["rows"]],
            ["SKU-A", "SKU-B"],
        )


if __name__ == "__main__":
    unittest.main()
