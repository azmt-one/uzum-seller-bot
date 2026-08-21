from __future__ import annotations

import time
import unittest

import loss_history
from app.loss_evidence_adapter import adapt_r75_history
from app.loss_registry import (
    LossState,
    OperationStatus,
    OperationType,
    ScanState,
    reconcile_shop,
)
from loss_history import r70_loss_reconciliation as r70
from loss_history import r75_flow_reconciliation as r75


SHOP = 41000
SKU_ID = 77
BARCODE = "1000000000077"
OBSERVED = "2026-08-21T10:00:00+00:00"


def product(
    *,
    sold: int = 0,
    active: int = 0,
    defected: int = 0,
) -> dict[str, object]:
    return {
        "productId": 7,
        "productTitle": "Widget",
        "skuList": [
            {
                "skuId": SKU_ID,
                "barcode": BARCODE,
                "sellerItemCode": "SELLER-77",
                "skuFullTitle": "Widget / Blue",
                "skuTitle": "Widget / Blue",
                "price": 125_000,
                "commission": 17,
                "quantitySold": sold,
                "quantityActive": active,
                "quantityAdditional": 0,
                "quantityOnPhotoStudio": 0,
                "quantityArchived": 0,
                "quantityReturned": 0,
                "quantityDefected": defected,
                "quantityPending": 0,
            }
        ],
    }


def invoice(*, to_stock: int, accepted: int) -> dict[str, object]:
    return {
        "header": {
            "id": 1001,
            "invoiceStatus": {"value": "ACCEPTED"},
            "dateAccepted": "2026-08-20T08:00:00Z",
        },
        "_r70_items": [
            {
                "skuId": SKU_ID,
                "barcode": BARCODE,
                "productId": 7,
                "skuTitle": "Widget / Blue",
                "quantityToStock": to_stock,
                "quantityAccepted": accepted,
            }
        ],
    }


def seller_return(amount: int = 2) -> dict[str, object]:
    return {
        "header": {
            "id": 9001,
            "returnStatus": {"value": "COMPLETED"},
            "completedDate": "2026-08-21T06:00:00Z",
        },
        "detail": {
            "returnItems": [
                {
                    "skuId": SKU_ID,
                    "barcode": BARCODE,
                    "productId": 7,
                    "skuTitle": "Widget / Blue",
                    "amount": amount,
                    "packedAmount": amount,
                }
            ]
        },
    }


def finance_reverse(amount: int = 1) -> dict[str, object]:
    return {
        "id": 7001,
        "orderId": 7001,
        "productId": 7,
        "skuTitle": "Widget / Blue",
        "status": "CANCELED",
        "amount": amount,
        "cancelled": amount,
        "amountReturns": 0,
        "date": time.time() - 60,
    }


def adapt(
    *,
    products=None,
    invoices=None,
    returns=None,
    fbs=None,
    finance=None,
    invoice_complete: bool = True,
    auxiliary_complete: bool = True,
    catalog_complete: bool = True,
):
    return adapt_r75_history(
        legacy=loss_history._legacy,
        r70=r70,
        r75=r75,
        shop_id=SHOP,
        products=products if products is not None else [product(active=98)],
        invoice_wrappers=invoices if invoices is not None else [invoice(to_stock=100, accepted=98)],
        returns=returns or [],
        fbs_orders=fbs or [],
        finance_orders=finance or [],
        invoice_complete=invoice_complete,
        auxiliary_complete=auxiliary_complete,
        catalog_complete=catalog_complete,
        observed_at=OBSERVED,
        language="ru",
    )


class LossEvidenceAdapterR97Tests(unittest.TestCase):
    def test_declared_reception_shortfall_is_unknown_handoff_not_confirmed(self) -> None:
        snapshot = adapt()
        sent = [
            event
            for event in snapshot.events
            if event.operation_type is OperationType.FBO_SENT
        ]
        accepted = [
            event
            for event in snapshot.events
            if event.operation_type is OperationType.FBO_ACCEPTED
        ]
        self.assertEqual(len(sent), 1)
        self.assertEqual(sent[0].quantity, 100)
        self.assertEqual(sent[0].operation_status, OperationStatus.UNKNOWN)
        self.assertEqual(len(accepted), 1)
        self.assertEqual(accepted[0].quantity, 98)
        self.assertEqual(accepted[0].operation_status, OperationStatus.FINAL)

        # Inspect only currently proven sources. Even then the reception
        # difference is a candidate because physical handoff was not proven.
        diagnostic = reconcile_shop(
            SHOP,
            snapshot.events,
            snapshot.source_completeness,
            known_skus=snapshot.known_skus,
            required_sources=("fbo_supplies", "sales", "returns", "stock"),
        )
        self.assertEqual(diagnostic.scan_state, ScanState.VERIFIED)
        self.assertEqual(diagnostic.confirmed_units, 0)
        self.assertEqual(diagnostic.items[0].evidence_status, LossState.LOSS_CANDIDATE)
        self.assertEqual(diagnostic.items[0].candidate_quantity, 2)

    def test_exact_registry_is_blocked_until_writeoff_and_compensation_sources_exist(self) -> None:
        snapshot = adapt(
            products=[product(active=100)],
            invoices=[invoice(to_stock=100, accepted=100)],
        )
        complete, reason = snapshot.source_completeness.check()
        self.assertFalse(complete)
        self.assertIn("compensations", reason)
        self.assertIn("defects_writeoffs", reason)
        result = snapshot.reconcile()
        self.assertEqual(result.scan_state, ScanState.DATA_INCOMPLETE)
        self.assertEqual(result.confirmed_units, 0)
        self.assertTrue(all(item.evidence_status is LossState.DATA_INCOMPLETE for item in result.items))

    def test_defected_physical_stock_is_stock_not_writeoff_or_loss(self) -> None:
        snapshot = adapt(
            products=[product(active=97, defected=3)],
            invoices=[invoice(to_stock=100, accepted=100)],
        )
        stock_events = [
            event
            for event in snapshot.events
            if event.operation_type is OperationType.STOCK_SNAPSHOT
        ]
        writeoffs = [
            event
            for event in snapshot.events
            if event.operation_type in {OperationType.DEFECT_WRITE_OFF, OperationType.WRITE_OFF}
        ]
        self.assertEqual(len(stock_events), 1)
        self.assertEqual(stock_events[0].quantity, 100)
        self.assertEqual(writeoffs, [])
        self.assertFalse(snapshot.source_completeness.sources["defects_writeoffs"])

    def test_completed_seller_return_has_stable_primary_event(self) -> None:
        snapshot = adapt(
            products=[product(active=98)],
            invoices=[invoice(to_stock=100, accepted=100)],
            returns=[seller_return(2)],
        )
        rows = [
            event
            for event in snapshot.events
            if event.operation_type is OperationType.SELLER_RETURN_FROM_WAREHOUSE
        ]
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].quantity, 2)
        self.assertEqual(rows[0].operation_id, "9001")
        self.assertIn("return:9001", str(rows[0].source_record_id))
        self.assertTrue(rows[0].event_uid)

    def test_current_buyer_reverse_is_known_outside_stock_not_loss(self) -> None:
        snapshot = adapt(
            products=[product(sold=4, active=95)],
            invoices=[invoice(to_stock=100, accepted=100)],
            finance=[finance_reverse(1)],
        )
        rows = [
            event
            for event in snapshot.events
            if event.operation_type is OperationType.OTHER_CONFIRMED_OUT
        ]
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].quantity, 1)
        self.assertEqual(rows[0].source_endpoint, "/v1/finance/orders")

        diagnostic = reconcile_shop(
            SHOP,
            snapshot.events,
            snapshot.source_completeness,
            known_skus=snapshot.known_skus,
            required_sources=("fbo_supplies", "sales", "returns", "stock"),
        )
        self.assertEqual(diagnostic.scan_state, ScanState.VERIFIED)
        self.assertEqual(diagnostic.confirmed_units, 0)

    def test_incomplete_pagination_stays_incomplete(self) -> None:
        snapshot = adapt(auxiliary_complete=False)
        self.assertFalse(snapshot.source_completeness.pagination_complete)
        result = snapshot.reconcile()
        self.assertEqual(result.scan_state, ScanState.DATA_INCOMPLETE)
        self.assertIn("PAGINATION_INCOMPLETE", result.reason)

    def test_market_plus_can_never_be_an_adapter_source(self) -> None:
        snapshot = adapt()
        self.assertFalse(snapshot.diagnostics["market_plus_allowed"])
        self.assertTrue(
            all("market_plus" not in event.source_endpoint.lower() for event in snapshot.events)
        )


if __name__ == "__main__":
    unittest.main()
