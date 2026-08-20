from __future__ import annotations

"""R93 fail-closed response integrity for Uzum Seller OpenAPI reads.

``UzumClient._request_transport`` already raises when a response claims JSON but
contains invalid JSON. A successful GET with a non-JSON content type, however,
was returned as raw ``bytes``. Downstream ``extract_items`` treats bytes as an
empty collection, so a proxy/WAF/plain-text success page could become a false
zero stock/sales/loss result.

R93 requires every Seller OpenAPI GET used as a data source to decode to JSON.
Non-JSON or malformed successful GET responses become a sanitized 502
``UzumApiError``. Non-GET responses retain legacy behavior because some write
endpoints may legitimately return an empty/plain acknowledgement.
"""

from typing import Any

from uzum_client import UzumApiError, UzumClient

POLICY_VERSION = 93
_INSTALLED = False
_ORIGINAL_TRANSPORT = UzumClient._request_transport


def validate_seller_read_result(method: str, result: Any) -> Any:
    """Reject raw successful GET payloads that cannot represent API JSON data."""

    if str(method or "GET").upper() != "GET":
        return result
    if isinstance(result, (bytes, bytearray, memoryview)):
        raise UzumApiError(
            502,
            "Seller API successful GET returned a non-JSON payload",
        )
    return result


async def request_transport_json_truth(
    self: UzumClient,
    method: str,
    path: str,
    **kwargs: Any,
) -> Any:
    normalized_method = str(method or "GET").upper()
    try:
        result = await _ORIGINAL_TRANSPORT(
            self,
            normalized_method,
            path,
            **kwargs,
        )
    except ValueError as error:
        if normalized_method == "GET":
            raise UzumApiError(
                502,
                "Seller API successful GET returned invalid JSON",
            ) from error
        raise
    return validate_seller_read_result(normalized_method, result)


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    current = UzumClient._request_transport
    if not getattr(current, "_r93_json_truth", False):
        request_transport_json_truth._r93_json_truth = True  # type: ignore[attr-defined]
        request_transport_json_truth._r93_original = current  # type: ignore[attr-defined]
        UzumClient._request_transport = request_transport_json_truth
    _INSTALLED = True


__all__ = [
    "POLICY_VERSION",
    "install",
    "request_transport_json_truth",
    "validate_seller_read_result",
]
