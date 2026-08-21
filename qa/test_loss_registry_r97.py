from __future__ import annotations

import os
import tempfile
import unittest

from app.loss_registry import (
    LedgerEvent,
    LossRegistryStore,
    LossState,
    OperationStatus,
    OperationType,
    ScanState,
    SourceCompleteness,
    reconcile_notification_items,
    reconcile_shop,
)


SHOP = 41000
SKU = "SKU-ABC"
NOW = "2026-08-21T08:00:00+00:00"


def complete_sources() -> SourceCompleteness:
    return SourceCompleteness(
        api_ok=True,
        pagination_complete=True,
        identity_complete=True,
        parser_complete=True,
        sources={
            "fbo_supplies": True,
            "sales": True,
            "returns": True,
            "defects_writeoffs": True,
            "compensations": True,
            "stock": True,
        },
    )


def event(
    operation_type: OperationType,
    quantity: int,
    *,
    shop_id: int = SHOP,
    sku: str = SKU,
    supply_id: str | None = "SUP-1",
    status: OperationStatus = OperationStatus.FINAL,
    record_id: str | None = None,
    warehouse_id: str | None = "WH-1",
    occurred_at: str = NOW,
) -> LedgerEvent:
    rid = record_id or f"{shop_id}:{sku}:{operation_type.value}:{quantity}:{supply_id}:{occurred_at}"
    return LedgerEvent(
        shop_id=shop_id,
        sku=sku,
        barcode="4780000000001",
        product_id="P-1",
        product_name="Test product",
        operation_id=rid,
        supply_id=supply_id,
        warehouse_id=warehouse_id,
        operation_type=operation_type,
        operation_status=status,
        quantity=quantity,
        occurred_at=occurred_at,
        source_endpoint=f"qa://{operation_type.value.lower()}",
        source_record_id=rid,
    )


def stock(quantity: int, *, shop_id: int = SHOP, sku: str = SKU, record_id: str = "stock") -> LedgerEvent:
    return event(
        OperationType.STOCK_SNAPSHOT,
        quantity,
        shop_id=shop_id,
        sku=sku,
        supply_id=None,
        status=OperationStatus.FINAL,
        record_id=f"{shop_id}:{sku}:{record_id}",
        warehouse_id="WH-1",
        occurred_at="2026-08-21T09:00:00+00:00",
    )


class ExactLossRegistryR97Tests(unittest.TestCase):
    def reconcile(self, events, *, shop_id=SHOP, sources=None):
        return reconcile_shop(
            shop_id,
            events,
            sources or complete_sources(),
            known_skus=[SKU],
            confirmed_at="2026-08-21T10:00:00+00:00",
        )

    def test_01_sent_100_accepted_100_loss_zero(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 100),
                stock(100),
            ]
        )
        self.assertEqual(result.scan_state, ScanState.VERIFIED)
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(result.items[0].evidence_status, LossState.NOT_LOST)
        self.assertEqual(result.items[0].unexplained_quantity, 0)

    def test_02_open_supply_shortfall_is_candidate_not_loss(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100, status=OperationStatus.OPEN),
                event(OperationType.FBO_ACCEPTED, 98),
                stock(98),
            ]
        )
        item = result.items[0]
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(item.evidence_status, LossState.LOSS_CANDIDATE)
        self.assertEqual(item.candidate_quantity, 2)
        self.assertEqual(item.quantity_lost, 0)
        self.assertIn("SUPPLY_NOT_COMPLETED", item.reason)

    def test_03_final_supply_shortfall_is_confirmed_after_full_reconciliation(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 98),
                stock(98),
            ]
        )
        item = result.items[0]
        self.assertEqual(item.evidence_status, LossState.CONFIRMED_LOSS)
        self.assertEqual(item.quantity_lost, 2)
        self.assertEqual(item.sent_quantity, 100)
        self.assertEqual(item.accepted_quantity, 98)
        self.assertEqual(item.actual_quantity, 98)
        self.assertIn("FINAL_SUPPLY_UNEXPLAINED", item.reason)

    def test_04_acceptance_defect_explains_shortfall(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 98),
                event(OperationType.FBO_ACCEPTANCE_DEFECT, 2),
                stock(98),
            ]
        )
        item = result.items[0]
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(item.evidence_status, LossState.NOT_LOST)
        self.assertEqual(item.defects_quantity, 2)

    def test_05_acceptance_return_to_seller_explains_shortfall(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 98),
                event(OperationType.FBO_ACCEPTANCE_RETURN, 2),
                stock(98),
            ]
        )
        item = result.items[0]
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(item.evidence_status, LossState.NOT_LOST)
        self.assertEqual(item.returns_quantity, 2)

    def test_06_stock_down_10_because_sale_10_is_not_loss(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 100),
                event(OperationType.SALE, 10, supply_id=None),
                stock(90),
            ]
        )
        item = result.items[0]
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(item.evidence_status, LossState.NOT_LOST)
        self.assertEqual(item.sales_quantity, 10)
        self.assertEqual(item.expected_quantity, 90)
        self.assertEqual(item.actual_quantity, 90)

    def test_07_api_429_is_unknown_not_zero(self) -> None:
        sources = complete_sources()
        sources = SourceCompleteness(
            api_ok=False,
            pagination_complete=True,
            identity_complete=True,
            parser_complete=True,
            sources=sources.sources,
            errors={"sales": "HTTP_429"},
        )
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 100), stock(100)],
            sources=sources,
        )
        self.assertEqual(result.scan_state, ScanState.DATA_INCOMPLETE)
        self.assertEqual(result.confirmed_units, 0)
        self.assertEqual(result.items[0].evidence_status, LossState.DATA_INCOMPLETE)
        self.assertIn("HTTP_429", result.reason)

    def test_08_incomplete_pagination_is_unknown(self) -> None:
        sources = complete_sources()
        sources = SourceCompleteness(
            api_ok=True,
            pagination_complete=False,
            identity_complete=True,
            parser_complete=True,
            sources=sources.sources,
            errors={"fbo_supplies": "loaded=100,total=1850"},
        )
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)],
            sources=sources,
        )
        self.assertEqual(result.scan_state, ScanState.DATA_INCOMPLETE)
        self.assertEqual(result.items[0].evidence_status, LossState.DATA_INCOMPLETE)
        self.assertIn("PAGINATION_INCOMPLETE", result.reason)

    def test_09_identical_sku_in_different_shops_never_mixes(self) -> None:
        events = [
            event(OperationType.FBO_SENT, 10, shop_id=41000, record_id="a-sent"),
            event(OperationType.FBO_ACCEPTED, 8, shop_id=41000, record_id="a-accepted"),
            stock(8, shop_id=41000, record_id="a-stock"),
            event(OperationType.FBO_SENT, 10, shop_id=42000, record_id="b-sent"),
            event(OperationType.FBO_ACCEPTED, 10, shop_id=42000, record_id="b-accepted"),
            stock(10, shop_id=42000, record_id="b-stock"),
        ]
        first = reconcile_shop(41000, events, complete_sources(), known_skus=[SKU])
        second = reconcile_shop(42000, events, complete_sources(), known_skus=[SKU])
        self.assertEqual(first.confirmed_units, 2)
        self.assertEqual(second.confirmed_units, 0)
        self.assertTrue(all(event.shop_id == 41000 for event in first.events))
        self.assertTrue(all(event.shop_id == 42000 for event in second.events))

    def test_10_confirmed_loss_survives_process_restart(self) -> None:
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)]
        )
        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, "bot.db")
            first_store = LossRegistryStore(path)
            first_store.commit_result(result, truth_fingerprint="truth-1")
            del first_store

            restarted_store = LossRegistryStore(path)
            snapshot = restarted_store.get_reportable_snapshot(SHOP)
            self.assertTrue(snapshot.reportable)
            self.assertEqual(snapshot.total_units, 2)
            self.assertEqual(len(snapshot.items), 1)
            self.assertEqual(snapshot.items[0].sku, SKU)

    def test_incomplete_scan_does_not_erase_last_verified_registry(self) -> None:
        verified = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)]
        )
        incomplete_sources = SourceCompleteness(
            api_ok=False,
            pagination_complete=True,
            identity_complete=True,
            parser_complete=True,
            sources=complete_sources().sources,
            errors={"returns": "TIMEOUT"},
        )
        incomplete = self.reconcile([], sources=incomplete_sources)
        with tempfile.TemporaryDirectory() as directory:
            store = LossRegistryStore(os.path.join(directory, "bot.db"))
            store.commit_result(verified, truth_fingerprint="truth-verified")
            store.commit_result(incomplete, truth_fingerprint="truth-incomplete")

            client_snapshot = store.get_reportable_snapshot(SHOP)
            audit_snapshot = store.get_last_verified_snapshot(SHOP)
            self.assertFalse(client_snapshot.reportable)
            self.assertEqual(client_snapshot.scan_state, ScanState.DATA_INCOMPLETE)
            self.assertEqual(client_snapshot.items, ())
            self.assertTrue(audit_snapshot.reportable)
            self.assertEqual(audit_snapshot.total_units, 2)

    def test_verified_zero_replaces_previous_confirmed_registry(self) -> None:
        loss = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)]
        )
        zero = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 100), stock(100)]
        )
        with tempfile.TemporaryDirectory() as directory:
            store = LossRegistryStore(os.path.join(directory, "bot.db"))
            store.commit_result(loss, truth_fingerprint="truth-loss")
            store.commit_result(zero, truth_fingerprint="truth-zero")
            snapshot = store.get_reportable_snapshot(SHOP)
            self.assertTrue(snapshot.reportable)
            self.assertEqual(snapshot.total_units, 0)
            self.assertEqual(snapshot.items, ())

    def test_compensated_loss_keeps_loss_but_marks_compensated(self) -> None:
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100),
                event(OperationType.FBO_ACCEPTED, 98),
                stock(98),
                event(OperationType.COMPENSATION, 2, supply_id=None),
            ]
        )
        item = result.items[0]
        self.assertEqual(item.quantity_lost, 2)
        self.assertEqual(item.compensated_quantity, 2)
        self.assertEqual(item.evidence_status, LossState.CONFIRMED_LOSS_COMPENSATED)

    def test_notification_must_equal_registry_per_sku_not_only_total(self) -> None:
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)]
        )
        with tempfile.TemporaryDirectory() as directory:
            store = LossRegistryStore(os.path.join(directory, "bot.db"))
            store.commit_result(result, truth_fingerprint="truth-1")
            snapshot = store.get_reportable_snapshot(SHOP)

            ok = reconcile_notification_items(snapshot, [{"sku": SKU, "quantity_lost": 2}])
            mismatch = reconcile_notification_items(
                snapshot,
                [
                    {"sku": "OTHER", "quantity_lost": 2},
                ],
            )
            self.assertTrue(ok.ok)
            self.assertEqual(ok.registry_units, 2)
            self.assertEqual(ok.notification_units, 2)
            self.assertFalse(mismatch.ok)
            self.assertEqual(mismatch.reason, "DATA_MISMATCH")
            self.assertEqual(set(mismatch.mismatched_skus), {SKU, "OTHER"})

    def test_duplicate_event_is_counted_once(self) -> None:
        accepted = event(OperationType.FBO_ACCEPTED, 98, record_id="accepted-stable")
        result = self.reconcile(
            [
                event(OperationType.FBO_SENT, 100, record_id="sent-stable"),
                accepted,
                accepted,
                stock(98),
            ]
        )
        self.assertEqual(result.confirmed_units, 2)
        self.assertEqual(result.items[0].accepted_quantity, 98)

    def test_conflicting_duplicate_event_makes_data_incomplete(self) -> None:
        first = event(OperationType.FBO_ACCEPTED, 98, record_id="same-id")
        second = LedgerEvent(
            shop_id=first.shop_id,
            sku=first.sku,
            barcode=first.barcode,
            product_id=first.product_id,
            product_name=first.product_name,
            operation_id=first.operation_id,
            supply_id=first.supply_id,
            warehouse_id=first.warehouse_id,
            operation_type=first.operation_type,
            operation_status=first.operation_status,
            quantity=97,
            occurred_at=first.occurred_at,
            source_endpoint=first.source_endpoint,
            source_record_id=first.source_record_id,
        )
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100, record_id="sent"), first, second, stock(98)]
        )
        self.assertEqual(result.scan_state, ScanState.DATA_INCOMPLETE)
        self.assertEqual(result.items[0].evidence_status, LossState.DATA_INCOMPLETE)
        self.assertIn("DUPLICATE_EVENT_CONFLICT", result.items[0].reason)

    def test_trace_contains_evidence_and_primary_events(self) -> None:
        result = self.reconcile(
            [event(OperationType.FBO_SENT, 100), event(OperationType.FBO_ACCEPTED, 98), stock(98)]
        )
        with tempfile.TemporaryDirectory() as directory:
            store = LossRegistryStore(os.path.join(directory, "bot.db"))
            store.commit_result(result, truth_fingerprint="truth-trace")
            trace = store.trace_sku(SHOP, SKU)
            self.assertEqual(trace["shop_id"], SHOP)
            self.assertEqual(trace["sku"], SKU)
            self.assertEqual(trace["evidence"]["quantity_lost"], 2)
            self.assertGreaterEqual(len(trace["events"]), 3)


if __name__ == "__main__":
    unittest.main()
