from __future__ import annotations

import os
import tempfile
import unittest

from loss_registry import (
    LedgerEvent,
    LossRegistryService,
    LossStatus,
    SkuReconciliationInput,
    SourceIntegrity,
    reconcile_sku,
)


def sources(*, success=True, pagination_complete=True, fetched=10, total=10):
    names = ("fbo", "sales", "returns", "defects", "compensations", "stock")
    return tuple(
        SourceIntegrity(
            name=name,
            endpoint=f"/{name}",
            success=success,
            pagination_complete=pagination_complete,
            verified_contract=True,
            fetched_count=fetched,
            expected_total=total,
            error=None if success else "HTTP_429",
        )
        for name in names
    )


class LossReconciliationTests(unittest.TestCase):
    def test_01_sent_100_accepted_100_zero(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=100, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.NOT_LOST)
        self.assertEqual(d.quantity_lost, 0)

    def test_02_open_supply_gap_is_candidate(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=98, supply_completed=False, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.LOSS_CANDIDATE)
        self.assertEqual(d.unexplained_quantity, 2)
        self.assertEqual(d.quantity_lost, 0)

    def test_03_completed_supply_gap_is_confirmed(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=100, accepted_quantity=98, supply_completed=True, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.CONFIRMED_LOSS)
        self.assertEqual(d.quantity_lost, 2)

    def test_04_defect_explains_gap(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=98, defects_quantity=2, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.NOT_LOST)
        self.assertEqual(d.quantity_lost, 0)

    def test_05_seller_return_explains_gap(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=98, returns_quantity=2, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.NOT_LOST)
        self.assertEqual(d.quantity_lost, 0)

    def test_06_stock_down_10_but_sale_10_zero(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sales_quantity=10, expected_quantity=40, actual_quantity=40, balance_reconciliation_proven=True, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.NOT_LOST)
        self.assertEqual(d.quantity_lost, 0)

    def test_07_http_429_is_unknown_not_zero(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=100, source_integrity=sources(success=False)))
        self.assertEqual(d.status, LossStatus.DATA_INCOMPLETE)

    def test_08_pagination_incomplete_is_unknown(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=100, accepted_quantity=100, source_integrity=sources(pagination_complete=False, fetched=100, total=1850)))
        self.assertEqual(d.status, LossStatus.DATA_INCOMPLETE)

    def test_09_same_sku_different_shops_never_mix(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bot.db")
            service = LossRegistryService(path)
            d1 = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="SAME", supply_id="S1", sent_quantity=10, accepted_quantity=8, source_integrity=sources()))
            d2 = reconcile_sku(SkuReconciliationInput(shop_id=2, sku="SAME", supply_id="S2", sent_quantity=10, accepted_quantity=9, source_integrity=sources()))
            service.persist_scan(1, [d1], scan_complete=True)
            service.persist_scan(2, [d2], scan_complete=True)
            self.assertEqual(service.get_confirmed_losses(1)[0]["quantity_lost"], 2)
            self.assertEqual(service.get_confirmed_losses(2)[0]["quantity_lost"], 1)

    def test_10_restart_preserves_confirmed_loss(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bot.db")
            service = LossRegistryService(path)
            d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=10, accepted_quantity=8, source_integrity=sources()))
            service.persist_scan(1, [d], scan_complete=True)
            del service
            service = LossRegistryService(path)
            rows = service.get_confirmed_losses(1)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["quantity_lost"], 2)

    def test_incomplete_scan_does_not_erase_last_registry(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bot.db")
            service = LossRegistryService(path)
            confirmed = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=10, accepted_quantity=8, source_integrity=sources()))
            service.persist_scan(1, [confirmed], scan_complete=True)
            incomplete = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=10, accepted_quantity=10, source_integrity=sources(success=False)))
            service.persist_scan(1, [incomplete], scan_complete=False, reason="HTTP_429")
            rows = service.get_confirmed_losses(1)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["quantity_lost"], 2)
            self.assertEqual(service.latest_scan(1)["status"], LossStatus.DATA_INCOMPLETE.value)

    def test_notification_requires_exact_registry_rows_not_only_total(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bot.db")
            service = LossRegistryService(path)
            a = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=10, accepted_quantity=8, source_integrity=sources()))
            b = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="B", supply_id="S2", sent_quantity=10, accepted_quantity=9, source_integrity=sources()))
            service.persist_scan(1, [a, b], scan_complete=True)
            mismatch = service.reconcile_notification(1, [
                {"shop_id": 1, "sku": "A", "supply_id": "S1", "quantity_lost": 1},
                {"shop_id": 1, "sku": "B", "supply_id": "S2", "quantity_lost": 2},
            ])
            self.assertEqual(mismatch.registry_total, 3)
            self.assertEqual(mismatch.notification_total, 3)
            self.assertEqual(mismatch.status, LossStatus.DATA_MISMATCH)

    def test_compensated_loss_kept_as_loss_with_status(self):
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", supply_id="S1", sent_quantity=10, accepted_quantity=8, compensation_quantity=2, source_integrity=sources()))
        self.assertEqual(d.status, LossStatus.CONFIRMED_LOSS_COMPENSATED)
        self.assertEqual(d.quantity_lost, 2)

    def test_unstable_ledger_event_forces_incomplete(self):
        event = LedgerEvent(shop_id=1, sku="A", operation_type="SALE", quantity=1, occurred_at="2026-08-21T00:00:00Z", source_endpoint="/sales")
        d = reconcile_sku(SkuReconciliationInput(shop_id=1, sku="A", sent_quantity=10, accepted_quantity=8, source_integrity=sources(), ledger_events=(event,)))
        self.assertEqual(d.status, LossStatus.DATA_INCOMPLETE)

    def test_persisted_ledger_keeps_status_and_quantity_columns(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bot.db")
            service = LossRegistryService(path)
            event = LedgerEvent(
                shop_id=1,
                sku="A",
                operation_type="SALE",
                operation_status="COMPLETED",
                quantity=3,
                occurred_at="2026-08-21T00:00:00Z",
                source_endpoint="/sales",
                source_record_id="order-item-1",
            )
            d = reconcile_sku(
                SkuReconciliationInput(
                    shop_id=1,
                    sku="A",
                    sent_quantity=10,
                    accepted_quantity=10,
                    source_integrity=sources(),
                    ledger_events=(event,),
                )
            )
            service.persist_scan(1, [d], ledger_events=[event], scan_complete=True)
            trace = service.trace_sku(1, "A")
            self.assertEqual(trace["ledger"][0]["operation_status"], "COMPLETED")
            self.assertEqual(trace["ledger"][0]["quantity"], 3)


if __name__ == "__main__":
    unittest.main()
