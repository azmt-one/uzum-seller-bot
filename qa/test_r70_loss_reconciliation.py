from __future__ import annotations

import unittest

import loss_history
from loss_history import r67_invoice_shortfall as r67
from loss_history import r70_loss_reconciliation as r70


def product() -> dict[str, object]:
    return {
        "productId": 7,
        "title": "Widget",
        "skuList": [
            {
                "skuId": 77,
                "barcode": "1000000000077",
                "sellerItemCode": "SELLER-77",
                "skuFullTitle": "Widget / Blue",
                "skuTitle": "Widget / Blue",
                "price": 125_000,
                "commission": 17,
                "quantitySold": 100,
                "quantityActive": 500,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": 0,
                "quantityAdditional": 0,
                "quantityPending": 0,
            }
        ],
    }


def full_invoice(
    invoice_id: int,
    *,
    date: str = "2026-08-01T10:00:00+05:00",
    to_stock: int = 10,
    accepted: int = 7,
    status: str = "ACCEPTED",
    shop_id: int = 41000,
    nested_quantities: bool = False,
) -> dict[str, object]:
    sku: dict[str, object] = {
        "id": 77,
        "skuTitle": "Widget / Blue",
        "purchasePrice": 125_000,
    }
    if nested_quantities:
        sku["quantityInfo"] = {
            "quantityToStock": to_stock,
            "quantityAccepted": accepted,
        }
    else:
        sku["quantityToStock"] = to_stock
        sku["quantityAccepted"] = accepted
    return {
        "id": invoice_id,
        "shopId": shop_id,
        "invoiceNumber": f"FBO-{invoice_id}",
        "invoiceStatus": {"value": status},
        "dateAccepted": date,
        "productForInvoiceDto": [
            {
                "productId": 7,
                "productTitle": "Widget",
                "skuForInvoiceDtoList": [sku],
            }
        ],
    }


class PagedSellerClient:
    language = "ru"

    def __init__(self, pages: dict[int, object]) -> None:
        self.pages = pages
        self.calls: list[tuple[int, int, int]] = []

    async def get_seller_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
    ) -> object:
        self.calls.append((shop_id, page, size))
        return self.pages.get(page, [])


class R70LossReconciliationTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self) -> None:
        r70.clear_cache()

    async def load(self, pages: dict[int, object]):
        client = PagedSellerClient(pages)
        result = await r70.load_full_invoice_losses(
            r67,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
        )
        return client, result

    async def test_page_size_clamp_without_metadata_does_not_truncate_history(self) -> None:
        first = [full_invoice(i, to_stock=1, accepted=1) for i in range(1, 21)]
        second = [full_invoice(i, to_stock=1, accepted=1) for i in range(21, 41)]
        client, result = await self.load({0: first, 1: second, 2: []})

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.status["history_invoice_pages"], 3)
        self.assertEqual(result.status["history_invoices"], 40)
        self.assertEqual([call[1] for call in client.calls], [0, 1, 2])
        self.assertTrue(all(call[2] == 50 for call in client.calls))

    async def test_repeated_page_fails_closed_instead_of_double_counting(self) -> None:
        page = [full_invoice(1)]
        _client, result = await self.load({0: page, 1: page})

        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "invoice_source_repeated_page")
        self.assertEqual(result.rows, [])

    async def test_nested_quantity_fields_are_supported(self) -> None:
        _client, result = await self.load(
            {0: [full_invoice(1, to_stock=10, accepted=7, nested_quantities=True)], 1: []}
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows[0]["missing"], 3)

    async def test_conflicting_quantity_values_fail_closed(self) -> None:
        row = full_invoice(1, to_stock=10, accepted=7)
        sku = row["productForInvoiceDto"][0]["skuForInvoiceDtoList"][0]  # type: ignore[index]
        sku["quantityInfo"] = {"quantityToStock": 11, "quantityAccepted": 7}  # type: ignore[index]
        _client, result = await self.load({0: [row], 1: []})

        self.assertFalse(result.status["history_authoritative"])
        self.assertEqual(result.status["history_error"], "invoice_quantity_conflict")
        self.assertEqual(result.rows, [])

    async def test_earlier_full_accept_cannot_erase_later_full_reject(self) -> None:
        _client, result = await self.load(
            {
                0: [
                    full_invoice(1, date="2026-06-01T10:00:00+05:00", to_stock=10, accepted=10),
                    full_invoice(2, date="2026-06-10T10:00:00+05:00", to_stock=10, accepted=0),
                ],
                1: [],
            }
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows[0]["missing"], 10)
        self.assertEqual(result.rows[0]["invoice_resort_recovered"], 0)

    async def test_large_later_supply_cannot_erase_small_old_reject(self) -> None:
        _client, result = await self.load(
            {
                0: [
                    full_invoice(1, date="2026-06-01T10:00:00+05:00", to_stock=10, accepted=0),
                    full_invoice(2, date="2026-06-03T10:00:00+05:00", to_stock=100, accepted=100),
                ],
                1: [],
            }
        )

        self.assertEqual(result.rows[0]["missing"], 10)
        self.assertEqual(result.rows[0]["invoice_resort_recovered"], 0)
        self.assertEqual(
            result.status["history_invoice_resort_ignored_unrelated_accept_units"],
            100,
        )

    async def test_exact_later_resort_can_recover_full_reject(self) -> None:
        _client, result = await self.load(
            {
                0: [
                    full_invoice(1, date="2026-06-01T10:00:00+05:00", to_stock=10, accepted=0),
                    full_invoice(2, date="2026-06-03T10:00:00+05:00", to_stock=10, accepted=10),
                ],
                1: [],
            }
        )

        self.assertTrue(result.status["history_authoritative"])
        self.assertEqual(result.rows, [])
        self.assertEqual(result.status["history_invoice_resort_recovered_units"], 10)

    async def test_partial_shortfall_survives_any_later_supply(self) -> None:
        _client, result = await self.load(
            {
                0: [
                    full_invoice(1, date="2026-06-01T10:00:00+05:00", to_stock=10, accepted=7),
                    full_invoice(2, date="2026-06-03T10:00:00+05:00", to_stock=100, accepted=100),
                ],
                1: [],
            }
        )

        self.assertEqual(result.rows[0]["missing"], 3)
        self.assertEqual(result.rows[0]["invoice_partial_shortfall"], 3)

    async def test_authoritative_invoice_result_replaces_larger_legacy_gap(self) -> None:
        client = PagedSellerClient({0: [full_invoice(1, to_stock=10, accepted=8)], 1: []})
        merged = {
            "77": {
                "sku_id": "77",
                "barcode": "1000000000077",
                "missing": 12,
                "gap": 12,
                "missing_source": "historical_fbo_reconciliation",
                "data_source": "historical_fbo_reconciliation",
            }
        }
        status = {"missing_source": "unavailable"}

        remaining = await r70.merge_full_invoice_report(
            r67,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: str(row.get("sku_id") or ""),
            successful_filters=1,
            total_filters=1,
            unavailable_filters=[],
        )

        self.assertEqual(remaining, [])
        self.assertEqual(merged["77"]["missing"], 2)
        self.assertEqual(status["history_stale_calculated_rows_cleared"], 1)
        self.assertEqual(status["history_stale_calculated_units_cleared"], 12)
        self.assertEqual(status["history_authoritative_merge"], "replace_nonofficial_not_max")

    async def test_authoritative_zero_clears_legacy_bot_only_false_positive(self) -> None:
        client = PagedSellerClient({0: [full_invoice(1, to_stock=10, accepted=10)], 1: []})
        merged = {
            "77": {
                "sku_id": "77",
                "missing": 3,
                "gap": 3,
                "missing_source": "historical_fbo_reconciliation",
            }
        }
        status = {"missing_source": "unavailable"}

        await r70.merge_full_invoice_report(
            r67,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: str(row.get("sku_id") or ""),
            successful_filters=1,
            total_filters=1,
            unavailable_filters=[],
        )

        self.assertEqual(merged["77"]["missing"], 0)
        self.assertEqual(merged["77"]["gap"], 0)

    async def test_positive_official_quantity_missing_is_not_overwritten(self) -> None:
        client = PagedSellerClient({0: [full_invoice(1, to_stock=10, accepted=8)], 1: []})
        merged = {
            "77": {
                "sku_id": "77",
                "missing": 5,
                "missing_source": "seller_openapi",
                "data_source": "seller_openapi",
            }
        }
        status = {"missing_source": "seller_openapi"}

        await r70.merge_full_invoice_report(
            r67,
            loss_history._legacy,
            loss_history._identity,
            client,
            41000,
            [product()],
            status,
            merged,
            lambda row: str(row.get("sku_id") or ""),
            successful_filters=1,
            total_filters=1,
            unavailable_filters=[],
        )

        self.assertEqual(merged["77"]["missing"], 5)
        self.assertEqual(merged["77"]["invoice_shortfall_missing"], 2)


if __name__ == "__main__":
    unittest.main()
