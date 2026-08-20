from __future__ import annotations

import pytest

from loss_history import r93_seller_json_truth as truth
from uzum_client import UzumApiError, UzumClient


def test_get_rejects_non_json_success_payload() -> None:
    with pytest.raises(UzumApiError) as caught:
        truth.validate_seller_read_result("GET", b"<html>proxy page</html>")
    assert int(getattr(caught.value, "status", 0) or 0) == 502


def test_get_preserves_decoded_json_payload() -> None:
    payload = {"items": [], "page": 0}
    assert truth.validate_seller_read_result("GET", payload) is payload


def test_non_get_keeps_legacy_plain_acknowledgement() -> None:
    payload = b"OK"
    assert truth.validate_seller_read_result("POST", payload) is payload


def test_r93_install_chain_activates_transport_guard() -> None:
    current = UzumClient._request_transport
    assert getattr(current, "_r93_json_truth", False) is True
