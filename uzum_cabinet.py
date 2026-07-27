from __future__ import annotations

import asyncio
import json
import threading
import urllib.error
import urllib.request
from datetime import date, datetime, time, timezone
from typing import Any, Callable
from urllib.parse import urlencode


class CabinetApiError(RuntimeError):
    """A sanitized Uzum cabinet API error.

    Response bodies and bearer tokens are intentionally never included in the
    exception text because callers may log this exception.
    """

    def __init__(
        self,
        status: int,
        message: str,
        *,
        code: str = "",
        retryable: bool = False,
    ) -> None:
        self.status = int(status)
        self.code = str(code or "")[:120]
        self.retryable = bool(retryable)
        safe_message = str(message or "Uzum cabinet request failed")[:300]
        suffix = f" code={self.code}" if self.code else ""
        super().__init__(f"Uzum cabinet error {self.status}{suffix}: {safe_message}")


class SlotUnavailableError(CabinetApiError):
    """The selected time slot was taken or disappeared before booking."""


def _message_from_error_payload(payload: Any) -> tuple[str, str]:
    if not isinstance(payload, dict):
        return "Uzum cabinet request failed", ""
    nested = payload.get("error")
    if isinstance(nested, dict):
        source = {**payload, **nested}
    else:
        source = payload
    message = (
        source.get("message")
        or source.get("error_description")
        or source.get("description")
        or source.get("title")
        or "Uzum cabinet request failed"
    )
    code = source.get("code") or source.get("errorCode") or source.get("error") or ""
    if isinstance(code, dict):
        code = code.get("code") or ""
    return str(message), str(code)


def _looks_like_slot_conflict(status: int, message: str, code: str) -> bool:
    if int(status) == 409:
        return True
    text = f"{message} {code}".lower()
    slot_word = any(
        value in text
        for value in (
            "time-slot",
            "time slot",
            "timeslot",
            "slot",
            "таймслот",
            "слот",
        )
    )
    conflict_word = any(
        value in text
        for value in (
            "unavailable",
            "not available",
            "occupied",
            "already",
            "conflict",
            "busy",
            "taken",
            "недоступ",
            "занят",
            "band",
            "mavjud emas",
        )
    )
    return slot_word and conflict_word


def _unwrap_payload(value: Any) -> Any:
    """Unwrap common cabinet envelopes without guessing through list fields."""
    current = value
    for _ in range(4):
        if not isinstance(current, dict):
            break
        if "payload" in current and current.get("payload") is not None:
            current = current["payload"]
            continue
        domain_keys = {
            "id",
            "invoiceId",
            "invoiceStatus",
            "stock",
            "timeSlots",
            "timeSlotReservation",
        }
        envelope_keys = {"success", "status", "message", "error", "code", "timestamp"}
        if (
            current.get("data") is not None
            and not (set(current) & domain_keys)
            and (len(current) == 1 or bool(set(current) & envelope_keys))
        ):
            current = current["data"]
            continue
        break
    return current


class UzumCabinetClient:
    """Minimal authenticated client for the Uzum Seller cabinet.

    The API is intentionally isolated from the official Seller OpenAPI client.
    Tokens are supplied by the host and rotated through ``token_saver`` after a
    refresh. Passwords and one-time codes are never accepted by this class.
    """

    def __init__(
        self,
        access_token: str,
        refresh_token: str,
        *,
        base_url: str = "https://api-seller.uzum.uz/api",
        timeout_seconds: int = 25,
        token_saver: Callable[[str, str], None] | None = None,
    ) -> None:
        self.access_token = str(access_token or "").strip()
        self.refresh_token = str(refresh_token or "").strip()
        self.base_url = str(base_url or "").strip().rstrip("/")
        self.timeout_seconds = max(5, min(60, int(timeout_seconds)))
        self.token_saver = token_saver
        self._request_lock = threading.Lock()

    def _decode_json(self, raw: bytes) -> Any:
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            return {}

    def _open(
        self,
        method: str,
        path: str,
        *,
        body: bytes | None = None,
        content_type: str = "application/json",
        authenticated: bool = True,
    ) -> Any:
        headers = {
            "Accept": "application/json",
            "User-Agent": "Seller.pro.uz Cabinet Assistant",
        }
        if body is not None:
            headers["Content-Type"] = content_type
        if authenticated and self.access_token:
            headers["Authorization"] = f"Bearer {self.access_token}"
        request = urllib.request.Request(
            f"{self.base_url}{path}",
            data=body,
            headers=headers,
            method=method.upper(),
        )
        try:
            with urllib.request.urlopen(request, timeout=self.timeout_seconds) as response:
                return self._decode_json(response.read())
        except urllib.error.HTTPError as error:
            payload = self._decode_json(error.read())
            message, code = _message_from_error_payload(payload)
            for secret in (self.access_token, self.refresh_token):
                if secret and len(secret) >= 6:
                    message = message.replace(secret, "[redacted]")
                    code = code.replace(secret, "[redacted]")
            error_type = SlotUnavailableError if _looks_like_slot_conflict(error.code, message, code) else CabinetApiError
            raise error_type(
                int(error.code),
                message,
                code=code,
                retryable=int(error.code) == 429 or int(error.code) >= 500,
            ) from None
        except (urllib.error.URLError, TimeoutError, OSError) as error:
            raise CabinetApiError(
                0,
                type(error).__name__,
                code="network_error",
                retryable=True,
            ) from None

    def _refresh_sync(self) -> None:
        if not self.refresh_token:
            raise CabinetApiError(
                401,
                "manager session requires reconnection",
                code="refresh_token_missing",
            )
        encoded = urlencode(
            {
                "grant_type": "refresh_token",
                "refresh_token": self.refresh_token,
            }
        ).encode("utf-8")
        try:
            payload = self._open(
                "POST",
                "/oauth/token",
                body=encoded,
                content_type="application/x-www-form-urlencoded",
                authenticated=False,
            )
        except CabinetApiError as error:
            if error.status in {400, 401, 403}:
                raise CabinetApiError(
                    401,
                    "manager session requires reconnection",
                    code=error.code or "refresh_failed",
                ) from None
            raise
        data = _unwrap_payload(payload)
        if not isinstance(data, dict):
            raise CabinetApiError(401, "invalid refresh response", code="refresh_invalid")
        access_token = str(data.get("access_token") or data.get("accessToken") or "").strip()
        refresh_token = str(
            data.get("refresh_token")
            or data.get("refreshToken")
            or self.refresh_token
            or ""
        ).strip()
        if not access_token:
            raise CabinetApiError(401, "refresh response has no access token", code="refresh_invalid")
        self.access_token = access_token
        self.refresh_token = refresh_token
        if self.token_saver is not None:
            self.token_saver(access_token, refresh_token)

    def _request_sync(self, method: str, path: str, payload: Any | None = None) -> Any:
        with self._request_lock:
            if not self.access_token:
                self._refresh_sync()
            body = (
                json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
                if payload is not None
                else None
            )
            try:
                return self._open(method, path, body=body)
            except CabinetApiError as error:
                if error.status != 401:
                    raise
            self._refresh_sync()
            return self._open(method, path, body=body)

    async def request(self, method: str, path: str, payload: Any | None = None) -> Any:
        return await asyncio.to_thread(self._request_sync, method, path, payload)

    async def get_invoice(self, shop_id: int, invoice_id: int) -> dict[str, Any]:
        response = await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/invoice/{int(invoice_id)}",
        )
        invoice = _unwrap_payload(response)
        if isinstance(invoice, dict) and isinstance(invoice.get("invoice"), dict):
            invoice = invoice["invoice"]
        if not isinstance(invoice, dict):
            raise CabinetApiError(502, "invoice response has an unexpected format", code="invalid_invoice")
        return invoice

    async def get_shops(self) -> Any:
        """Return shops visible to the connected service manager."""
        return await self.request("GET", "/seller/shop/")

    async def get_time_slots(
        self,
        shop_id: int,
        invoice_ids: list[int],
        pool_source: str,
        time_from_ms: int,
    ) -> list[dict[str, Any]]:
        response = await self.request(
            "POST",
            f"/seller/shop/{int(shop_id)}/v2/invoice/time-slot/get",
            {
                "invoiceIds": [int(value) for value in invoice_ids],
                "poolSource": str(pool_source),
                "timeFrom": int(time_from_ms),
            },
        )
        payload = _unwrap_payload(response)
        if isinstance(payload, dict):
            slots = payload.get("timeSlots")
            if slots is None and isinstance(payload.get("data"), dict):
                slots = payload["data"].get("timeSlots")
        else:
            slots = payload
        if not isinstance(slots, list):
            return []
        return [item for item in slots if isinstance(item, dict)]

    async def set_time_slot(
        self,
        shop_id: int,
        invoice_id: int,
        *,
        stock_id: int,
        pool_source: str,
        time_from: Any,
    ) -> Any:
        return await self.request(
            "POST",
            f"/seller/shop/{int(shop_id)}/v2/invoice/time-slot/set",
            {
                "timeFrom": time_from,
                "invoiceIds": [int(invoice_id)],
                "stockId": int(stock_id),
                "poolSource": str(pool_source),
            },
        )


def parse_slot_datetime(value: Any) -> datetime | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        parsed = value
    elif isinstance(value, (int, float)):
        timestamp = float(value)
        if abs(timestamp) > 100_000_000_000:
            timestamp /= 1000.0
        try:
            parsed = datetime.fromtimestamp(timestamp, timezone.utc)
        except (OverflowError, OSError, ValueError):
            return None
    else:
        text = str(value).strip()
        if text.isdigit():
            return parse_slot_datetime(int(text))
        try:
            parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
        except ValueError:
            return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed


def filter_time_slots(
    slots: list[dict[str, Any]],
    *,
    date_from: date,
    date_to: date,
    time_from: time,
    time_to: time,
    local_tz: timezone,
) -> list[dict[str, Any]]:
    """Return matching slots sorted by their local start time.

    A slot must start and end within the selected local-time window. This
    prevents a 11:30–12:30 slot from leaking into an 08:00–12:00 request.
    """
    matches: list[tuple[datetime, dict[str, Any]]] = []
    for slot in slots:
        starts = parse_slot_datetime(slot.get("timeFrom"))
        ends = parse_slot_datetime(slot.get("timeTo"))
        if starts is None or ends is None:
            continue
        starts_local = starts.astimezone(local_tz)
        ends_local = ends.astimezone(local_tz)
        if not (date_from <= starts_local.date() <= date_to):
            continue
        if starts_local.date() != ends_local.date():
            continue
        if starts_local.time().replace(tzinfo=None) < time_from:
            continue
        if ends_local.time().replace(tzinfo=None) > time_to:
            continue
        matches.append((starts_local, slot))
    matches.sort(key=lambda pair: pair[0])
    return [item for _, item in matches]


def same_slot_time(left: Any, right: Any) -> bool:
    left_dt = parse_slot_datetime(left)
    right_dt = parse_slot_datetime(right)
    if left_dt is not None and right_dt is not None:
        return abs((left_dt - right_dt).total_seconds()) < 1
    return str(left) == str(right)
