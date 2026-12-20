from __future__ import annotations

import asyncio
import json
import logging
import math
import os
import re
import threading
import time as monotonic_time
import urllib.error
import urllib.request
from collections.abc import Callable
from datetime import date, datetime, time, timezone
from email.utils import parsedate_to_datetime
from typing import Any, ClassVar
from urllib.parse import urlencode, urlsplit

import httpx

from app.request_scheduler import PriorityRequestScheduler, request_priority
from app.security import redact_sensitive

LOGGER = logging.getLogger(__name__)
_CABINET_READ_RETRY_DELAYS_SECONDS = (1.0, 2.0, 5.0)
_CABINET_API_MIN_INTERVAL_SECONDS = max(
    0.0,
    float(os.getenv("CABINET_API_MIN_INTERVAL_SECONDS", "0.35") or "0.35"),
)
_CABINET_API_429_BASE_DELAY_SECONDS = max(
    1.0,
    float(os.getenv("CABINET_API_429_BASE_DELAY_SECONDS", "10") or "10"),
)
_CABINET_API_429_MAX_DELAY_SECONDS = max(
    _CABINET_API_429_BASE_DELAY_SECONDS,
    float(os.getenv("CABINET_API_429_MAX_DELAY_SECONDS", "60") or "60"),
)
_CABINET_API_SCHEDULER = PriorityRequestScheduler(
    min_interval=_CABINET_API_MIN_INTERVAL_SECONDS,
    max_concurrent=12,
)
_FINANCE_API_BASE_URL = "https://api.uzum.uz/api/seller"
_ALLOWED_ABSOLUTE_API_HOSTS = {"api.uzum.uz"}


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
        retry_after: float | None = None,
    ) -> None:
        self.auth_stage = {
            "refresh_invalid": "refresh_invalid",
            "refresh_token_missing": "refresh_missing",
        }.get(code, "request")
        self.refresh_status: int | None = None
        self.status = int(status)
        self.code = redact_sensitive(code, limit=120)
        self.retryable = bool(retryable)
        self.retry_after = (
            max(0.0, float(retry_after))
            if retry_after is not None
            else None
        )
        safe_message = redact_sensitive(
            message or "Uzum cabinet request failed",
            limit=300,
        )
        suffix = f" code={self.code}" if self.code else ""
        super().__init__(f"Uzum cabinet error {self.status}{suffix}: {safe_message}")


class SlotUnavailableError(CabinetApiError):
    """The selected time slot was taken or disappeared before booking."""


def _retry_after_seconds(value: Any) -> float | None:
    """Accept both delta seconds and an HTTP-date from Retry-After."""
    text = str(value or "").strip()
    if not text:
        return None
    try:
        delay = float(text)
    except ValueError:
        try:
            deadline = parsedate_to_datetime(text)
            if deadline.tzinfo is None:
                deadline = deadline.replace(tzinfo=timezone.utc)
            delay = (deadline - datetime.now(timezone.utc)).total_seconds()
        except (TypeError, ValueError, OverflowError):
            return None
    return max(0.0, delay) if math.isfinite(delay) else None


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


def _unwrap_payload(value: Any, *, check_slots: bool = False) -> Any:
    """Unwrap common cabinet envelopes without guessing through list fields."""
    current = value
    for _ in range(4):
        if not isinstance(current, dict):
            break
        if check_slots and (current.get("success") is False or current.get("error") or current.get("errors")):
            raise CabinetApiError(200, "Slot lookup rejected", code="slot_rejected")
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

    _shared_clients: ClassVar[dict[int, httpx.AsyncClient]] = {}
    # The authenticated seller UI uses the same manager Bearer session for
    # cabinet stock/invoice endpoints and for the finance host.  This marker is
    # consumed by the loss reconciler so a manager-only scan is never labelled
    # as a personal Seller OpenAPI scan.
    history_source_kind = "manager_cabinet"
    history_fbs_statuses = (
        "CREATED",
        "PACKING",
        "DELIVERING",
        "DELIVERED",
        "COMPLETED",
    )

    def __init__(
        self,
        access_token: str,
        refresh_token: str,
        *,
        base_url: str = "https://api-seller.uzum.uz/api",
        timeout_seconds: int = 25,
        token_saver: Callable[[str, str], None] | None = None,
        audit_saver: Callable[..., None] | None = None,
    ) -> None:
        self.access_token = str(access_token or "").strip()
        self.refresh_token = str(refresh_token or "").strip()
        self.base_url = str(base_url or "").strip().rstrip("/")
        self.timeout_seconds = max(5, min(60, int(timeout_seconds)))
        self.token_saver = token_saver
        self.audit_saver = audit_saver
        # Refresh is serialized, ordinary reads are not.  In r33 one lock was
        # held for the full network request and a single slow shop blocked
        # reviews and slots for every other shop.
        self._refresh_lock = threading.Lock()
        self._async_refresh_lock: asyncio.Lock | None = None
        self._async_read_semaphore: asyncio.Semaphore | None = None
        self._async_write_semaphore: asyncio.Semaphore | None = None

    def _request_url(self, path: str) -> str:
        """Resolve a relative cabinet path or one narrowly allowlisted host.

        Finance data is served from ``api.uzum.uz`` while the rest of the
        manager cabinet is served from ``api-seller.uzum.uz``.  Never accept an
        arbitrary absolute URL here: the Authorization header must not be sent
        to a caller-controlled origin.
        """

        raw = str(path or "").strip()
        parsed = urlsplit(raw)
        if not parsed.scheme and not parsed.netloc:
            return f"{self.base_url}{raw}"
        try:
            port = parsed.port
        except ValueError:
            port = -1
        allowed = bool(
            parsed.scheme.lower() == "https"
            and (parsed.hostname or "").lower() in _ALLOWED_ABSOLUTE_API_HOSTS
            and port in {None, 443}
            and not parsed.username
            and not parsed.password
            and parsed.path.startswith("/api/seller/")
        )
        if not allowed:
            raise CabinetApiError(
                0,
                "absolute cabinet endpoint is not allowlisted",
                code="endpoint_not_allowed",
            )
        return raw

    @staticmethod
    def _accept_language(value: str | None) -> str:
        return (
            "uz-UZ"
            if str(value or "").strip().lower().startswith("uz")
            else "ru-RU"
        )

    def _decode_json(self, raw: bytes, *, required: bool = False) -> Any:
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            if required:
                raise CabinetApiError(
                    502,
                    "Uzum cabinet returned an invalid JSON response",
                    code="invalid_json",
                ) from None
            return {}

    def _open(
        self,
        method: str,
        path: str,
        *,
        body: bytes | None = None,
        content_type: str = "application/json",
        authenticated: bool = True,
        accept_language: str | None = None,
    ) -> Any:
        headers = {
            "Accept": "application/json",
            "User-Agent": "Seller.pro.uz Cabinet Assistant",
        }
        if accept_language:
            headers["Accept-Language"] = self._accept_language(
                accept_language
            )
        if body is not None:
            headers["Content-Type"] = content_type
        if authenticated and self.access_token:
            headers["Authorization"] = f"Bearer {self.access_token}"
        request = urllib.request.Request(
            self._request_url(path),
            data=body,
            headers=headers,
            method=method.upper(),
        )
        try:
            with urllib.request.urlopen(request, timeout=self.timeout_seconds) as response:
                return self._decode_json(response.read(), required=True)
        except urllib.error.HTTPError as error:
            payload = self._decode_json(error.read())
            message, code = _message_from_error_payload(payload)
            for secret in (self.access_token, self.refresh_token):
                if secret and len(secret) >= 6:
                    message = message.replace(secret, "[redacted]")
                    code = code.replace(secret, "[redacted]")
            error_type = SlotUnavailableError if _looks_like_slot_conflict(error.code, message, code) else CabinetApiError
            retry_after: float | None = None
            try:
                retry_after = _retry_after_seconds(error.headers.get("retry-after"))
            except AttributeError:
                pass
            raise error_type(
                int(error.code),
                message,
                code=code,
                retryable=int(error.code) == 429 or int(error.code) >= 500,
                retry_after=retry_after,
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
                denied = CabinetApiError(
                    401, "manager session requires reconnection",
                    code=error.code or "refresh_failed",
                )
                denied.auth_stage = "refresh_rejected"
                denied.refresh_status = error.status
                raise denied from None
            error.auth_stage = "refresh_transport"
            error.refresh_status = error.status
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

    def _request_sync(
        self,
        method: str,
        path: str,
        payload: Any | None = None,
        *,
        accept_language: str | None = None,
    ) -> Any:
        if not self.access_token:
            with self._refresh_lock:
                if not self.access_token:
                    self._refresh_sync()
        body = (
            json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            if payload is not None
            else None
        )
        token_used = self.access_token
        try:
            open_kwargs: dict[str, Any] = {"body": body}
            if accept_language:
                open_kwargs["accept_language"] = accept_language
            return self._open(method, path, **open_kwargs)
        except CabinetApiError as error:
            if error.status != 401:
                raise
        with self._refresh_lock:
            # Another request may already have rotated the shared session.
            if self.access_token == token_used:
                self._refresh_sync()
        open_kwargs = {"body": body}
        if accept_language:
            open_kwargs["accept_language"] = accept_language
        try:
            return self._open(method, path, **open_kwargs)
        except CabinetApiError as error:
            error.auth_stage = "after_refresh"
            raise

    def _async_lock(self) -> asyncio.Lock:
        if self._async_refresh_lock is None:
            self._async_refresh_lock = asyncio.Lock()
        return self._async_refresh_lock

    def _read_semaphore(self) -> asyncio.Semaphore:
        if self._async_read_semaphore is None:
            self._async_read_semaphore = asyncio.Semaphore(
                max(
                    1,
                    min(
                        50,
                        int(
                            os.getenv(
                                "CABINET_READ_CONCURRENCY",
                                "12",
                            )
                            or "12"
                        ),
                    ),
                )
            )
        return self._async_read_semaphore

    def _write_semaphore(self) -> asyncio.Semaphore:
        if self._async_write_semaphore is None:
            self._async_write_semaphore = asyncio.Semaphore(
                max(
                    1,
                    min(
                        5,
                        int(
                            os.getenv(
                                "CABINET_WRITE_CONCURRENCY",
                                "1",
                            )
                            or "1"
                        ),
                    ),
                )
            )
        return self._async_write_semaphore

    @staticmethod
    def _operation_class(method: str, path: str) -> str:
        endpoint = str(path or "").split("?", 1)[0].lower().rstrip("/")
        if endpoint.endswith(("/reply/create", "/time-slot/set")):
            return "write"
        if str(method or "").upper() in {"PUT", "PATCH", "DELETE"}:
            return "write"
        return "read"

    @staticmethod
    def _safe_to_retry(method: str, path: str) -> bool:
        """Retry only operations whose semantics are known to be read-only."""

        normalized_method = str(method or "GET").upper()
        endpoint = str(path or "").split("?", 1)[0].lower().rstrip("/")
        if normalized_method in {"GET", "HEAD", "OPTIONS"}:
            return True
        return normalized_method == "POST" and endpoint.endswith(
            ("/time-slot/get", "/product-reviews")
        )

    @staticmethod
    def _defer_review_refresh_if_limited(token_key: str) -> None:
        remaining = _CABINET_API_SCHEDULER.cooldown_remaining(token_key)
        if remaining > 0:
            raise CabinetApiError(
                429,
                "Review refresh deferred during Uzum rate limit",
                code="rate_limit_cooldown",
                retryable=True,
                retry_after=remaining,
            )

    @staticmethod
    def _shop_scope(path: str, payload: Any | None) -> int | None:
        match = re.search(r"/shop/(\d+)(?:/|$)", str(path or ""))
        if match:
            return int(match.group(1))
        if isinstance(payload, dict):
            for key in ("shopId", "sellerId", "shop_id"):
                value = payload.get(key)
                if value is not None and str(value).isdigit():
                    return int(value)
            shop_ids = payload.get("shopIds")
            if isinstance(shop_ids, (list, tuple)):
                for value in shop_ids:
                    if value is not None and str(value).isdigit():
                        return int(value)
        return None

    @staticmethod
    def _audit_endpoint(path: str) -> str:
        raw = str(path or "")
        parsed = urlsplit(raw)
        clean = (
            parsed.path
            if parsed.scheme and parsed.netloc
            else raw.split("?", 1)[0]
        )[:240]
        return re.sub(r"/\d{3,}(?=/|$)", "/:id", clean)

    @classmethod
    def _shared_client(cls) -> httpx.AsyncClient:
        loop_key = id(asyncio.get_running_loop())
        client = cls._shared_clients.get(loop_key)
        if client is not None:
            return client
        timeout = httpx.Timeout(25.0, connect=10.0)
        kwargs: dict[str, Any] = {"timeout": timeout}
        limits_type = getattr(httpx, "Limits", None)
        if limits_type is not None:
            kwargs["limits"] = limits_type(
                max_connections=30,
                max_keepalive_connections=15,
                keepalive_expiry=30.0,
            )
        client = httpx.AsyncClient(**kwargs)
        cls._shared_clients[loop_key] = client
        return client

    async def _open_async(
        self,
        method: str,
        path: str,
        *,
        payload: Any | None = None,
        form: dict[str, Any] | None = None,
        authenticated: bool = True,
        accept_language: str | None = None,
    ) -> Any:
        headers = {
            "Accept": "application/json",
            "User-Agent": "Seller.pro.uz Cabinet Assistant",
        }
        if accept_language:
            headers["Accept-Language"] = self._accept_language(
                accept_language
            )
        if authenticated and self.access_token:
            headers["Authorization"] = f"Bearer {self.access_token}"
        try:
            response = await self._shared_client().request(
                method.upper(),
                self._request_url(path),
                headers=headers,
                json=payload if form is None else None,
                data=form,
                timeout=self.timeout_seconds,
            )
        except (httpx.TimeoutException, httpx.NetworkError) as error:
            raise CabinetApiError(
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
            message, code = _message_from_error_payload(raw)
            for secret in (self.access_token, self.refresh_token):
                if secret and len(secret) >= 6:
                    message = message.replace(secret, "[redacted]")
                    code = code.replace(secret, "[redacted]")
            error_type = (
                SlotUnavailableError
                if _looks_like_slot_conflict(response.status_code, message, code)
                else CabinetApiError
            )
            retry_after = _retry_after_seconds(response.headers.get("retry-after"))
            raise error_type(
                int(response.status_code),
                message,
                code=code,
                retryable=int(response.status_code) == 429
                or int(response.status_code) >= 500,
                retry_after=retry_after,
            )
        if not response.content:
            return {}
        try:
            return response.json()
        except ValueError:
            raise CabinetApiError(
                502,
                "Uzum cabinet returned an invalid JSON response",
                code="invalid_json",
            ) from None

    async def _refresh_async(self) -> None:
        if not self.refresh_token:
            raise CabinetApiError(
                401,
                "manager session requires reconnection",
                code="refresh_token_missing",
            )
        try:
            payload = await self._open_async(
                "POST",
                "/oauth/token",
                form={
                    "grant_type": "refresh_token",
                    "refresh_token": self.refresh_token,
                },
                authenticated=False,
            )
        except CabinetApiError as error:
            if error.status in {400, 401, 403}:
                denied = CabinetApiError(
                    401, "manager session requires reconnection",
                    code=error.code or "refresh_failed",
                )
                denied.auth_stage = "refresh_rejected"
                denied.refresh_status = error.status
                raise denied from None
            error.auth_stage = "refresh_transport"
            error.refresh_status = error.status
            raise
        data = _unwrap_payload(payload)
        if not isinstance(data, dict):
            raise CabinetApiError(401, "invalid refresh response", code="refresh_invalid")
        access_token = str(
            data.get("access_token") or data.get("accessToken") or ""
        ).strip()
        refresh_token = str(
            data.get("refresh_token")
            or data.get("refreshToken")
            or self.refresh_token
            or ""
        ).strip()
        if not access_token:
            raise CabinetApiError(
                401,
                "refresh response has no access token",
                code="refresh_invalid",
            )
        self.access_token = access_token
        self.refresh_token = refresh_token
        if self.token_saver is not None:
            self.token_saver(access_token, refresh_token)

    async def _request_async(
        self,
        method: str,
        path: str,
        payload: Any | None,
        *,
        accept_language: str | None = None,
    ) -> Any:
        if not self.access_token:
            async with self._async_lock():
                if not self.access_token:
                    await self._refresh_async()
        token_used = self.access_token
        try:
            open_kwargs: dict[str, Any] = {"payload": payload}
            if accept_language:
                open_kwargs["accept_language"] = accept_language
            return await self._open_async(method, path, **open_kwargs)
        except CabinetApiError as error:
            if error.status != 401:
                raise
        async with self._async_lock():
            if self.access_token == token_used:
                await self._refresh_async()
        open_kwargs = {"payload": payload}
        if accept_language:
            open_kwargs["accept_language"] = accept_language
        try:
            return await self._open_async(method, path, **open_kwargs)
        except CabinetApiError as error:
            error.auth_stage = "after_refresh"
            raise

    async def request(
        self,
        method: str,
        path: str,
        payload: Any | None = None,
        *,
        audit_shop_id: int | None = None,
        accept_language: str | None = None,
    ) -> Any:
        operation_class = self._operation_class(method, path)
        semaphore = (
            self._write_semaphore()
            if operation_class == "write"
            else self._read_semaphore()
        )
        started = monotonic_time.monotonic()
        status_code = 200
        outcome = "ok"
        try:
            safe_to_retry = self._safe_to_retry(method, path)
            production_scheduler = type(self) is UzumCabinetClient
            endpoint = str(path or "").split("?", 1)[0].lower().rstrip("/")
            review_read = safe_to_retry and endpoint.endswith("/product-reviews")
            token_key = _CABINET_API_SCHEDULER.token_key(
                self.refresh_token or self.access_token
            )
            priority = request_priority(path)
            if production_scheduler and review_read:
                self._defer_review_refresh_if_limited(token_key)
            for attempt in range(len(_CABINET_READ_RETRY_DELAYS_SECONDS) + 1):
                try:
                    if production_scheduler:
                        await _CABINET_API_SCHEDULER.wait(
                            token_key,
                            priority=priority,
                        )
                    async with semaphore:
                        # Another in-flight request may have received 429
                        # while this refresh waited for a transport permit.
                        if production_scheduler and review_read:
                            self._defer_review_refresh_if_limited(token_key)
                        # Keep subclass-based deterministic tests and custom
                        # transports compatible; production uses pooled async HTTP.
                        if type(self)._open is not UzumCabinetClient._open:
                            return await asyncio.to_thread(
                                self._request_sync,
                                method,
                                path,
                                payload,
                                accept_language=accept_language,
                            )
                        return await self._request_async(
                            method,
                            path,
                            payload,
                            accept_language=accept_language,
                        )
                except asyncio.CancelledError:
                    raise
                except CabinetApiError as error:
                    if error.code == "rate_limit_cooldown":
                        raise
                    delay = max(
                        float(error.retry_after or 0.0),
                        _CABINET_READ_RETRY_DELAYS_SECONDS[min(attempt, len(_CABINET_READ_RETRY_DELAYS_SECONDS) - 1)],
                    )
                    if error.status == 429 and production_scheduler:
                        # A 429 is an explicit instruction from Uzum to stop
                        # sending requests. Retrying this operation (even after
                        # a short sleep) creates avoidable traffic and can
                        # prolong throttling. Record one shared cooldown for
                        # this manager session and return immediately; the
                        # next user action/watcher run may proceed after it.
                        delay = max(
                            float(error.retry_after or 0.0),
                            min(
                                _CABINET_API_429_MAX_DELAY_SECONDS,
                                _CABINET_API_429_BASE_DELAY_SECONDS
                                * (2**attempt),
                            ),
                        )
                        if review_read:
                            delay = max(delay, _CABINET_API_429_MAX_DELAY_SECONDS)
                        _CABINET_API_SCHEDULER.cooldown(
                            token_key, delay, reduce_rate=True,
                        )
                        error.retry_after = delay
                        LOGGER.warning(
                            "Cabinet API rate limited: request deferred "
                            "for %.1fs method=%s endpoint=%s",
                            delay,
                            str(method or "GET").upper(),
                            self._audit_endpoint(path),
                        )
                        raise
                    # Even a final read failure or a non-retryable write must
                    # leave the shared token cooling down for the next caller.
                    if (
                        not safe_to_retry
                        or not error.retryable
                        or attempt >= len(_CABINET_READ_RETRY_DELAYS_SECONDS)
                    ):
                        raise
                    LOGGER.warning(
                        "Cabinet API transient read failure: retry %s/%s "
                        "in %.1fs method=%s endpoint=%s status=%s",
                        attempt + 1,
                        len(_CABINET_READ_RETRY_DELAYS_SECONDS),
                        delay,
                        str(method or "").upper(),
                        self._audit_endpoint(path),
                        error.status,
                    )
                    if error.status != 429 or not production_scheduler:
                        await asyncio.sleep(delay)
            raise RuntimeError("Unreachable cabinet retry state")
        except CabinetApiError as error:
            status_code = int(error.status)
            outcome = "error"
            raise
        except Exception:
            status_code = 0
            outcome = "error"
            raise
        finally:
            if self.audit_saver is not None:
                try:
                    await asyncio.to_thread(
                        self.audit_saver,
                        shop_id=(
                            int(audit_shop_id)
                            if audit_shop_id is not None
                            else self._shop_scope(path, payload)
                        ),
                        method=str(method or "").upper(),
                        endpoint=self._audit_endpoint(path),
                        operation_class=operation_class,
                        outcome=outcome,
                        status_code=status_code,
                        duration_ms=(
                            monotonic_time.monotonic() - started
                        )
                        * 1000,
                    )
                # Audit storage is intentionally best-effort and must never
                # turn a completed cabinet request into a client failure.
                except Exception:
                    LOGGER.exception(
                        "Cabinet request audit failed endpoint=%s",
                        self._audit_endpoint(path),
                    )

    @classmethod
    async def aclose_shared_clients(cls) -> None:
        clients = list(cls._shared_clients.values())
        cls._shared_clients.clear()
        for client in clients:
            close = getattr(client, "aclose", None)
            if close is not None:
                await close()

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

    async def get_loss_products_page(
        self,
        shop_id: int,
        *,
        page: int,
        size: int = 100,
        product_filter: str = "ALL",
        search_query: str = "",
        sort_by: str = "id",
        order: str = "descending",
    ) -> dict[str, Any]:
        """Read the current product page used by the authenticated cabinet UI."""

        normalized_filter = str(product_filter or "ALL").strip().upper()
        # The cabinet accepts the same archive enum as Seller OpenAPI:
        # ``ARCHIVE``.  r44 accidentally sent ``ARCHIVED``, which the live
        # endpoint rejects with HTTP 400 and therefore skipped every archived
        # SKU during lost-goods reconciliation.
        if normalized_filter == "ARCHIVED":
            normalized_filter = "ARCHIVE"
        query = urlencode(
            {
                "page": max(0, int(page)),
                "size": max(1, min(100, int(size))),
                "filter": normalized_filter,
                "sortBy": str(sort_by or "id"),
                "searchQuery": str(search_query or ""),
                "order": str(order or "descending").lower(),
            }
        )
        response = await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/product/getProducts?{query}",
        )
        payload = _unwrap_payload(response)
        if (
            isinstance(payload, dict)
            and isinstance(payload.get("data"), dict)
            and "productList" not in payload
        ):
            payload = payload["data"]
        if not isinstance(payload, dict):
            raise CabinetApiError(
                502,
                "product response has an unexpected format",
                code="invalid_products",
            )
        return payload

    async def get_seller_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 200,
        language: str = "ru",
    ) -> Any:
        """Read one cabinet supply-invoice page for the FBO history ledger."""

        query = urlencode(
            {
                "page": max(0, int(page)),
                "size": max(1, min(500, int(size))),
            }
        )
        return await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/invoice?{query}",
            audit_shop_id=int(shop_id),
            accept_language=language,
        )

    async def get_fbo_invoice_products(
        self,
        shop_id: int,
        invoice_id: int,
        *,
        language: str = "ru",
    ) -> Any:
        """Read accepted quantities for one FBO supply invoice."""

        query = urlencode({"invoiceId": int(invoice_id)})
        return await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/invoice/getInvoiceProducts?{query}",
            audit_shop_id=int(shop_id),
            accept_language=language,
        )

    async def get_seller_returns(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
        language: str = "ru",
    ) -> Any:
        """Read one cabinet seller-return page for the FBO history ledger."""

        query = urlencode(
            {
                "page": max(0, int(page)),
                "size": max(1, min(200, int(size))),
            }
        )
        return await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/return?{query}",
            audit_shop_id=int(shop_id),
            accept_language=language,
        )

    async def get_return(
        self,
        shop_id: int,
        return_id: int,
        *,
        language: str = "ru",
    ) -> Any:
        """Read SKU quantities for one seller return or defect withdrawal."""

        return await self.request(
            "GET",
            f"/seller/shop/{int(shop_id)}/return/{int(return_id)}",
            audit_shop_id=int(shop_id),
            accept_language=language,
        )

    async def get_fbs_orders(
        self,
        shop_id: int,
        *,
        status: str = "CREATED",
        statuses: str | list[str] | tuple[str, ...] | None = None,
        page: int = 0,
        size: int = 20,
        scheme: str | None = None,
        places: str | list[str] | tuple[str, ...] | None = None,
        sort_by: str | None = None,
        sort_order: str | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
    ) -> Any:
        """Read manager-visible FBS/DBS orders used to isolate FBO sales."""

        status_scope: str | list[str] | tuple[str, ...] | None = statuses
        if not status_scope and status:
            status_scope = str(status)
        place_scope: str | list[str] | tuple[str, ...] = (
            places if places else ("STOCK", "DROP_OFF")
        )

        def csv(value: str | list[str] | tuple[str, ...]) -> str:
            if isinstance(value, str):
                return value
            return ",".join(
                str(item).strip() for item in value if str(item).strip()
            )

        params: dict[str, Any] = {
            "page": max(0, int(page)),
            "size": max(1, min(50, int(size))),
            "shopIds": int(shop_id),
            "places": csv(place_scope),
            "sortBy": str(sort_by or "CREATED_DATE"),
            "sortOrder": str(sort_order or "DESC"),
        }
        if status_scope:
            params["statuses"] = csv(status_scope)
        if scheme:
            params["scheme"] = str(scheme).upper()
        if date_from is not None:
            params["dateFrom"] = int(date_from)
        if date_to is not None:
            params["dateTo"] = int(date_to)
        return await self.request(
            "GET",
            f"/seller/fbs/v2/orders?{urlencode(params)}",
            audit_shop_id=int(shop_id),
        )

    async def get_finance_orders(
        self,
        *,
        shop_id: int | None = None,
        shop_ids: list[int] | tuple[int, ...] | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
        page: int = 0,
        size: int = 1000,
        group: bool | None = False,
    ) -> Any:
        """Read sale/return movements from the manager finance host."""

        del group  # the cabinet endpoint returns line items without this flag
        resolved_shop_ids = [int(value) for value in (shop_ids or [])]
        if shop_id is not None and int(shop_id) not in resolved_shop_ids:
            resolved_shop_ids.append(int(shop_id))
        if not resolved_shop_ids:
            raise ValueError("shop_id is required for manager finance history")
        params: dict[str, Any] = {
            "page": max(0, int(page)),
            "size": max(1, min(1000, int(size))),
            "shopIds": (
                resolved_shop_ids[0]
                if len(resolved_shop_ids) == 1
                else ",".join(str(value) for value in resolved_shop_ids)
            ),
        }
        if date_from is not None:
            params["dateFrom"] = int(date_from)
        if date_to is not None:
            params["dateTo"] = int(date_to)
        return await self.request(
            "GET",
            f"{_FINANCE_API_BASE_URL}/finance/orders?{urlencode(params)}",
            audit_shop_id=int(resolved_shop_ids[0]),
        )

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
        payload = _unwrap_payload(response, check_slots=True)
        if isinstance(payload, dict):
            slots = payload.get("timeSlots")
            if slots is None and isinstance(payload.get("data"), dict):
                slots = _unwrap_payload(payload["data"], check_slots=True)
                if isinstance(slots, dict):
                    slots = slots.get("timeSlots")
        else:
            slots = payload
        if not isinstance(slots, list):
            raise CabinetApiError(200, "Unknown slot response", code="slot_format")
        rows = [item if isinstance(item, dict) else {} for item in slots]
        if rows and not any(_valid_slot_interval(row) for row in rows):
            raise CabinetApiError(200, "Invalid slot intervals", code="slot_format")
        return rows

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


def _valid_slot_interval(row: dict[str, Any]) -> bool:
    start = parse_slot_datetime(row.get("timeFrom"))
    end = parse_slot_datetime(row.get("timeTo"))
    return start is not None and end is not None and start < end


def filter_time_slots(
    slots: list[dict[str, Any]],
    *,
    date_from: date,
    date_to: date,
    time_from: time,
    time_to: time,
    local_tz: timezone,
    now: datetime | None = None,
    rejected: Callable[[str], None] | None = None,
) -> list[dict[str, Any]]:
    """Return matching slots sorted by their local start time.

    A slot must start and end within the selected local-time window. This
    prevents a 11:30–12:30 slot from leaking into an 08:00–12:00 request.
    """
    matches: list[tuple[datetime, dict[str, Any]]] = []
    for slot in slots:
        starts = parse_slot_datetime(slot.get("timeFrom"))
        ends = parse_slot_datetime(slot.get("timeTo"))
        reason = ""
        if starts is None or ends is None or ends <= starts:
            reason = "invalid"
        elif now is not None and starts <= now:
            reason = "past"
        else:
            starts_local = starts.astimezone(local_tz)
            ends_local = ends.astimezone(local_tz)
            if not (date_from <= starts_local.date() <= date_to):
                reason = "date"
            elif starts_local.date() != ends_local.date():
                reason = "midnight"
            elif starts_local.time() < time_from or ends_local.time() > time_to:
                reason = "hours"
            else:
                matches.append((starts_local, slot))
        if reason and rejected is not None:
            rejected(reason)
    matches.sort(key=lambda pair: pair[0])
    return [item for _, item in matches]


def same_slot_time(left: Any, right: Any) -> bool:
    left_dt = parse_slot_datetime(left)
    right_dt = parse_slot_datetime(right)
    if left_dt is not None and right_dt is not None:
        return abs((left_dt - right_dt).total_seconds()) < 1
    return str(left) == str(right)
