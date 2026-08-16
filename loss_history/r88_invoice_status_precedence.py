from __future__ import annotations

"""R88 accepted-invoice status precedence for the R75 flow reconciler.

R87 live evidence on control shop 41000 proved that all 2,840 union invoice
lines already carry positive normalized shipment quantities, while R75 still
reported zero shipped SKUs, zero shipped units, zero invalid lines and zero
unmapped invoice lines.

Given the R75 loop, the only branch before quantity/mapping counters that can
skip every line is the invoice-status gate.  The R71 source accepts headers by
``invoiceStatus`` first, while R75's generic fallback historically checked
``status``/``state`` before ``invoiceStatus``.  Live headers contain both
``invoiceStatus`` and ``status``, so a secondary workflow status could discard
an invoice that the source had already authoritatively classified as ACCEPTED.

R88 aligns the R75 fallback with the source contract: when ``invoiceStatus`` is
present it has precedence.  Non-invoice records keep the original generic
status semantics unchanged.
"""

from collections.abc import Mapping
from typing import Any

from . import r75_flow_reconciliation as _r75

FORMULA_VERSION = 23
MAPPING_STRATEGY = "r88_invoice_status_precedence"

_ORIGINAL_STATUS = _r75._status
_INSTALLED = False


def invoice_status(legacy: Any, source: Mapping[str, Any]) -> str:
    """Use the invoice-specific status before generic workflow status fields."""

    if isinstance(source, Mapping):
        raw = legacy._first(source, "invoiceStatus")
        if raw not in (None, ""):
            return legacy._status_code(raw)
    return _ORIGINAL_STATUS(legacy, source)


def install() -> None:
    """Install the status adapter once at the R75 module boundary."""

    global _INSTALLED
    if _INSTALLED:
        return
    _r75._status = invoice_status
    _INSTALLED = True


__all__ = ["FORMULA_VERSION", "MAPPING_STRATEGY", "install", "invoice_status"]
