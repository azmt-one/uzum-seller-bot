from __future__ import annotations

from collections.abc import Mapping

from loss_history import r75_flow_reconciliation as r75
from loss_history import r88_invoice_status_precedence as r88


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

    @staticmethod
    def _status_code(value):
        return str(value or "").strip().upper()


def test_r88_invoice_status_wins_over_secondary_generic_status():
    header = {
        "invoiceStatus": "ACCEPTED",
        "status": "COMPLETED",
        "state": "CLOSED",
    }

    assert r88.invoice_status(_Legacy(), header) == "ACCEPTED"


def test_r88_preserves_generic_status_for_non_invoice_records():
    record = {"status": "COMPLETED", "state": "CLOSED"}

    assert r88.invoice_status(_Legacy(), record) == "COMPLETED"


def test_r88_install_patches_the_exact_r75_fallback_used_by_flow_reconciliation():
    r88.install()
    header = {
        "invoiceStatus": "ACCEPTED",
        "status": "COMPLETED",
    }

    # R75's accepted-invoice loop falls back to its module-level _status helper
    # because the normalized quantity adapter intentionally exposes no _status.
    assert r75._status(_Legacy(), header) == "ACCEPTED"
