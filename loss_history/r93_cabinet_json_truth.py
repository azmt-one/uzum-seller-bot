from __future__ import annotations

"""R93 fail-closed JSON boundary for the authenticated Uzum cabinet.

The legacy cabinet transport returned an empty mapping for a non-empty HTTP 2xx
body that could not be decoded as JSON. Downstream product/history loaders then
could not distinguish transport corruption/proxy HTML from a legitimate empty
API result. For data-bearing reads that can turn into customer-visible zeroes,
that is unsafe.

R93 preserves an actually empty 2xx response as ``{}``, but a non-empty invalid
JSON response raises ``CabinetApiError`` with a sanitized ``invalid_json`` code.
HTTP error bodies remain best-effort decoded so the original HTTP status is
preserved even when an upstream error page is not JSON.
"""

import json
import urllib.error
import urllib.request
from typing import Any

import httpx
import uzum_cabinet as _cabinet

from app.security import redact_sensitive

POLICY_VERSION = 93
_INVALID_JSON_CODE = "invalid_json"
_INSTALLED = False


def decode_success_json(raw: bytes, *, status: int = 200) -> Any:
    """Decode a successful non-empty body or fail closed.

    Empty HTTP responses are valid for a small number of write operations and
    retain the historical ``{}`` representation. A body that exists but is not
    JSON is DATA_UNAVAILABLE, never an empty business result.
    """

    if not raw:
        return {}
    try:
        return json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise _cabinet.CabinetApiError(
            int(status) if int(status) >= 400 else 502,
            "Uzum cabinet returned a non-JSON response",
            code=_INVALID_JSON_CODE,
            retryable=True,
        ) from error


def _decode_error_json(raw: bytes) -> Any:
    if not raw:
        return {}
    try:
        return json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, json.JSONDecodeError):
        return {}


def open_sync(
    self: Any,
    method: str,
    path: str,
    *,
    body: bytes | None = None,
    content_type: str = "application/json",
    authenticated: bool = True,
    accept_language: str | None = None,
) -> Any:
    """Synchronous cabinet transport with strict success-body decoding."""

    headers = {
        "Accept": "application/json",
        "User-Agent": "Seller.pro.uz Cabinet Assistant",
    }
    if accept_language:
        headers["Accept-Language"] = self._accept_language(accept_language)
    if body is not None:
        headers["Content-Type"] = content_type
    if authenticated and self.access_token:
        headers["Authorization"] = f"Bearer {self.access_token}"

    request = urllib.request.Request(
        f"{self.base_url}{path}",
        data=body,
        headers=headers,
        method=str(method).upper(),
    )
    try:
        with urllib.request.urlopen(
            request,
            timeout=self.timeout_seconds,
        ) as response:
            status = int(getattr(response, "status", 200) or 200)
            return decode_success_json(response.read(), status=status)
    except urllib.error.HTTPError as error:
        payload = _decode_error_json(error.read())
        message, code = _cabinet._message_from_error_payload(payload)
        for secret in (self.access_token, self.refresh_token):
            if secret and len(secret) >= 6:
                message = message.replace(secret, "[redacted]")
                code = code.replace(secret, "[redacted]")
        error_type = (
            _cabinet.SlotUnavailableError
            if _cabinet._looks_like_slot_conflict(error.code, message, code)
            else _cabinet.CabinetApiError
        )
        raise error_type(
            int(error.code),
            message,
            code=code,
            retryable=int(error.code) == 429 or int(error.code) >= 500,
        ) from None
    except (urllib.error.URLError, TimeoutError, OSError) as error:
        raise _cabinet.CabinetApiError(
            0,
            type(error).__name__,
            code="network_error",
            retryable=True,
        ) from None


async def open_async(
    self: Any,
    method: str,
    path: str,
    *,
    payload: Any | None = None,
    form: dict[str, Any] | None = None,
    authenticated: bool = True,
    accept_language: str | None = None,
) -> Any:
    """Async cabinet transport with strict success-body decoding."""

    headers = {
        "Accept": "application/json",
        "User-Agent": "Seller.pro.uz Cabinet Assistant",
    }
    if accept_language:
        headers["Accept-Language"] = self._accept_language(accept_language)
    if authenticated and self.access_token:
        headers["Authorization"] = f"Bearer {self.access_token}"
    try:
        response = await self._shared_client().request(
            str(method).upper(),
            f"{self.base_url}{path}",
            headers=headers,
            json=payload if form is None else None,
            data=form,
            timeout=self.timeout_seconds,
        )
    except (httpx.TimeoutException, httpx.NetworkError) as error:
        raise _cabinet.CabinetApiError(
            0,
            type(error).__name__,
            code="network_error",
            retryable=True,
        ) from None

    if response.status_code >= 400:
        try:
            raw = response.json()
        except ValueError:
            raw = {}
        message, code = _cabinet._message_from_error_payload(raw)
        for secret in (self.access_token, self.refresh_token):
            if secret and len(secret) >= 6:
                message = message.replace(secret, "[redacted]")
                code = code.replace(secret, "[redacted]")
        error_type = (
            _cabinet.SlotUnavailableError
            if _cabinet._looks_like_slot_conflict(
                response.status_code,
                message,
                code,
            )
            else _cabinet.CabinetApiError
        )
        raise error_type(
            int(response.status_code),
            message,
            code=code,
            retryable=int(response.status_code) == 429
            or int(response.status_code) >= 500,
        )

    if not response.content:
        return {}
    try:
        return response.json()
    except ValueError as error:
        raise _cabinet.CabinetApiError(
            502,
            "Uzum cabinet returned a non-JSON response",
            code=_INVALID_JSON_CODE,
            retryable=True,
        ) from error


def install() -> None:
    global _INSTALLED
    if _INSTALLED:
        return
    _cabinet.UzumCabinetClient._open = open_sync
    _cabinet.UzumCabinetClient._open_async = open_async
    _INSTALLED = True
    _cabinet.LOGGER.info(
        "CABINET_JSON_TRUTH_R93_LOADED: invalid_nonempty_2xx=error empty_2xx=empty"
    )


__all__ = [
    "POLICY_VERSION",
    "decode_success_json",
    "install",
    "open_async",
    "open_sync",
]
