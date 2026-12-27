from __future__ import annotations

import asyncio
import logging
import math
import time
from collections.abc import Awaitable, Callable, Iterable
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime
from typing import Any, ClassVar

import httpx

from app.security import redact_sensitive

LOGGER = logging.getLogger(__name__)
_NETWORK_RETRY_DELAYS_SECONDS = (1.0, 2.0, 5.0, 10.0, 20.0)
_NETWORK_CIRCUIT_SECONDS = 20.0
_RETRYABLE_METHODS = frozenset({"GET", "HEAD", "OPTIONS"})
_RETRYABLE_TRANSPORT_ERRORS = (
    httpx.ConnectError,
    httpx.ConnectTimeout,
    httpx.ReadTimeout,
    httpx.ReadError,
    httpx.RemoteProtocolError,
    httpx.PoolTimeout,
)


def _retry_after_seconds(value: str | None) -> float | None:
    if not value:
        return None
    try:
        seconds = float(value)
    except ValueError:
        try:
            until = parsedate_to_datetime(value)
            if until.tzinfo is None:
                until = until.replace(tzinfo=UTC)
            seconds = (until - datetime.now(UTC)).total_seconds()
        except (ValueError, TypeError, OverflowError):
            return None
    return max(0.0, seconds) if math.isfinite(seconds) else None


class UzumApiError(Exception):
    """Raised when Uzum Seller API returns an error response."""

    def __init__(
        self,
        status: int,
        message: str,
        *,
        retry_after: float | None = None,
    ) -> None:
        self.status = int(status)
        self.retry_after = retry_after
        safe = _sanitize_error_body(message)
        super().__init__(f"Uzum API error {self.status}: {safe}")


class UzumResponseFormatError(UzumApiError):
    """The API returned HTTP success but not the promised JSON document."""

    def __init__(self) -> None:
        super().__init__(502, "Seller API returned an invalid JSON response")


class UzumNetworkUnavailableError(Exception):
    """Transient Seller API transport outage after bounded read retries."""

    def __init__(self, message: str, *, error_type: str = "") -> None:
        self.error_type = str(error_type or "NetworkError")
        super().__init__(_sanitize_error_body(message))


def _sanitize_error_body(value: Any) -> str:
    return redact_sensitive(value, limit=700)


def is_transient_transport_error(error: BaseException) -> bool:
    """Return whether an exception is one of the explicitly retryable reads."""

    return isinstance(error, _RETRYABLE_TRANSPORT_ERRORS)


class UzumClient:
    _shared_clients: ClassVar[dict[int, httpx.AsyncClient]] = {}
    _request_policy: ClassVar[Callable[..., Awaitable[Any]] | None] = None

    def __init__(
        self,
        token: str,
        base_url: str = "https://api-seller.uzum.uz/api/seller-openapi",
        *,
        language: str = "ru",
    ) -> None:
        if not token:
            raise ValueError("Uzum API token is empty")
        self.base_url = base_url.rstrip("/")
        self.language = "uz" if str(language or "").lower().startswith("uz") else "ru"
        self.headers = {
            "Authorization": token,
            "Accept": "application/json",
            "Content-Type": "application/json",
            # Uzum keeps separate Russian and Uzbek catalogue titles.  The
            # selected bot language must therefore be sent with every Seller
            # API request; translating only report headers is not sufficient.
            "Accept-Language": "uz-UZ" if self.language == "uz" else "ru-RU",
        }
        # One failed product filter used to trigger the full network retry
        # sequence again for ARCHIVE and DEFECTED. Keep a short per-client
        # circuit after retries are exhausted so sibling reads fail fast while
        # the host/DNS is still unavailable.
        self._network_circuit_until = 0.0
        self._network_circuit_error_type = "NetworkError"
        self._network_circuit_message = "Seller API transport is temporarily unavailable"

    def set_language(self, language: str) -> UzumClient:
        """Switch response localization without changing the API token."""
        self.language = "uz" if str(language or "").lower().startswith("uz") else "ru"
        self.headers["Accept-Language"] = (
            "uz-UZ" if self.language == "uz" else "ru-RU"
        )
        return self

    async def _dispatch_request(self, method: str, path: str, **kwargs: Any) -> Any:
        """Run one request attempt through the configured global scheduler."""

        policy = type(self)._request_policy
        if policy is not None:
            return await policy(self, method, path, **kwargs)
        return await self._request_transport(method, path, **kwargs)

    def _network_circuit_error(self) -> UzumNetworkUnavailableError:
        return UzumNetworkUnavailableError(
            self._network_circuit_message,
            error_type=self._network_circuit_error_type,
        )

    async def _request(self, method: str, path: str, **kwargs: Any) -> Any:
        """Retry transient transport failures only for idempotent read methods.

        The retry sits above the process-wide request policy intentionally: every
        attempt goes back through the scheduler/rate limiter instead of creating
        a burst after DNS/network recovery. HTTP/API errors (including 429) stay
        owned by the existing policy and mutations are never replayed here.

        When retries are exhausted a short per-client circuit prevents a caller
        that probes several equivalent filters from repeating the entire retry
        sequence immediately. The circuit is deliberately short and clears on
        the next successful request.
        """

        normalized_method = str(method or "GET").upper()
        if normalized_method not in _RETRYABLE_METHODS:
            return await self._dispatch_request(normalized_method, path, **kwargs)

        now = time.monotonic()
        if now < self._network_circuit_until:
            raise self._network_circuit_error()

        safe_path = str(path).split("?", 1)[0][:160]
        for attempt in range(len(_NETWORK_RETRY_DELAYS_SECONDS) + 1):
            try:
                result = await self._dispatch_request(normalized_method, path, **kwargs)
                self._network_circuit_until = 0.0
                return result
            except asyncio.CancelledError:
                raise
            except _RETRYABLE_TRANSPORT_ERRORS as error:
                if attempt >= len(_NETWORK_RETRY_DELAYS_SECONDS):
                    safe_error = _sanitize_error_body(error)
                    self._network_circuit_error_type = type(error).__name__
                    self._network_circuit_message = (
                        f"Seller API transport unavailable after retries "
                        f"({type(error).__name__}): {safe_error}"
                    )
                    self._network_circuit_until = (
                        time.monotonic() + _NETWORK_CIRCUIT_SECONDS
                    )
                    LOGGER.warning(
                        "Uzum API transient network failure: retries exhausted "
                        "method=%s path=%s error=%s circuit=%.0fs",
                        normalized_method,
                        safe_path,
                        type(error).__name__,
                        _NETWORK_CIRCUIT_SECONDS,
                    )
                    raise self._network_circuit_error() from error
                delay = _NETWORK_RETRY_DELAYS_SECONDS[attempt]
                LOGGER.warning(
                    "Uzum API transient network failure: retry %s/%s in %.1fs "
                    "method=%s path=%s error=%s",
                    attempt + 1,
                    len(_NETWORK_RETRY_DELAYS_SECONDS),
                    delay,
                    normalized_method,
                    safe_path,
                    type(error).__name__,
                )
                await asyncio.sleep(delay)
        raise RuntimeError("Unreachable Uzum API network retry state")

    async def _request_transport(
        self,
        method: str,
        path: str,
        **kwargs: Any,
    ) -> Any:
        url = f"{self.base_url}{path}"
        client = self._shared_client()
        request_headers = dict(self.headers)
        request_headers.update(dict(kwargs.pop("headers", {}) or {}))
        response = await client.request(
            method,
            url,
            headers=request_headers,
            **kwargs,
        )
        if response.status_code >= 400:
            try:
                body = response.json()
            except ValueError:
                body = response.text[:700]
            retry_after = _retry_after_seconds(response.headers.get("retry-after"))
            raise UzumApiError(
                int(response.status_code),
                str(body),
                retry_after=retry_after,
            )
        content_type = response.headers.get("content-type", "")
        if "application/json" in content_type or response.text.startswith(("{", "[")):
            try:
                return response.json()
            except ValueError as error:
                # An HTTP 2xx response with malformed JSON is not an empty
                # result.  Surface an explicit format failure so callers keep
                # their previous snapshot and render UNAVAILABLE.
                raise UzumResponseFormatError() from error
        return response.content

    @classmethod
    def configure_request_policy(
        cls,
        policy: Callable[..., Awaitable[Any]] | None,
    ) -> None:
        """Install the explicit process-wide scheduler without monkey-patching."""
        cls._request_policy = policy

    @classmethod
    def _shared_client(cls) -> httpx.AsyncClient:
        loop_key = id(asyncio.get_running_loop())
        client = cls._shared_clients.get(loop_key)
        if client is not None:
            return client
        timeout = httpx.Timeout(30.0, connect=10.0)
        kwargs: dict[str, Any] = {"timeout": timeout}
        limits_type = getattr(httpx, "Limits", None)
        if limits_type is not None:
            kwargs["limits"] = limits_type(
                max_connections=50,
                max_keepalive_connections=20,
                keepalive_expiry=30.0,
            )
        client = httpx.AsyncClient(**kwargs)
        cls._shared_clients[loop_key] = client
        return client

    @classmethod
    async def aclose_shared_clients(cls) -> None:
        clients = list(cls._shared_clients.values())
        cls._shared_clients.clear()
        for client in clients:
            close = getattr(client, "aclose", None)
            if close is not None:
                await close()

    async def get_shops(self) -> Any:
        return await self._request("GET", "/v1/shops")

    async def get_products(
        self,
        shop_id: int,
        *,
        search_query: str = "",
        page: int = 0,
        size: int = 20,
        sort_by: str = "DEFAULT",
        order: str = "ASC",
        product_filter: str = "ALL",
    ) -> Any:
        params = {
            "searchQuery": search_query,
            "sortBy": sort_by,
            "order": order,
            "page": page,
            "size": size,
            "filter": product_filter,
        }
        return await self._request("GET", f"/v1/product/shop/{shop_id}", params=params)

    async def get_fbs_orders(
        self,
        shop_id: int,
        *,
        status: str = "CREATED",
        statuses: str | Iterable[str] | None = None,
        page: int = 0,
        size: int = 20,
        scheme: str | None = None,
        places: str | Iterable[str] | None = None,
        sort_by: str | None = None,
        sort_order: str | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
    ) -> Any:
        params: dict[str, Any] = {
            "shopIds": shop_id,
            "page": page,
            "size": size,
        }
        if status:
            params["status"] = status
        if statuses:
            params["statuses"] = (
                statuses
                if isinstance(statuses, str)
                else ",".join(
                    str(value).strip()
                    for value in statuses
                    if str(value).strip()
                )
            )
        if scheme:
            params["scheme"] = scheme
        if places:
            params["places"] = (
                places
                if isinstance(places, str)
                else ",".join(
                    str(value).strip()
                    for value in places
                    if str(value).strip()
                )
            )
        if sort_by:
            params["sortBy"] = str(sort_by)
        if sort_order:
            params["sortOrder"] = str(sort_order)
        if date_from is not None:
            params["dateFrom"] = int(date_from)
        if date_to is not None:
            params["dateTo"] = int(date_to)
        return await self._request("GET", "/v2/fbs/orders", params=params)

    async def get_fbs_order(self, order_id: int) -> Any:
        """Return one documented FBS/DBS order with scheme and cancel reason."""
        return await self._request("GET", f"/v1/fbs/order/{int(order_id)}")

    async def count_fbs_orders(self, shop_id: int, *, status: str = "CREATED") -> Any:
        params = {"shopIds": shop_id, "status": status}
        return await self._request("GET", "/v2/fbs/orders/count", params=params)

    async def get_fbs_sku_stocks(self, *, sku_id_from: int = 0, size: int = 100) -> Any:
        """One FBS/DBS page. The next cursor is the last returned skuId."""
        if type(sku_id_from) is not int or not 0 <= sku_id_from < 2**63:
            raise ValueError("Invalid FBS/DBS cursor")
        if type(size) is not int or not 1 <= size <= 100:
            raise ValueError("Invalid FBS/DBS page size")
        params = {"skuIdFrom": sku_id_from, "size": size}
        return await self._request("GET", "/v3/fbs/sku/stocks", params=params)

    async def load_fbs_sku_stocks(self, *, size: int = 100, max_pages: int = 1000) -> list[dict[str, Any]]:
        """Only return a complete snapshot. A stalled cursor or page cap is not EOF."""
        cursor = 0
        result: list[dict[str, Any]] = []
        for _ in range(max_pages):
            response = await self.get_fbs_sku_stocks(sku_id_from=cursor, size=size)
            if not isinstance(response, dict) or response.get("errors") or response.get("error"):
                raise UzumResponseFormatError()
            data = response.get("payload")
            items = data.get("skuAmountList") if isinstance(data, dict) else None
            if not isinstance(items, list) or len(items) > size:
                raise UzumResponseFormatError()
            for item in items:
                sku = item.get("skuId") if isinstance(item, dict) else None
                if type(sku) is not int or not cursor < sku < 2**63:
                    raise UzumResponseFormatError()
                cursor = sku
                result.append(item)
            if len(items) < size:
                return result
        raise UzumResponseFormatError()

    async def get_expenses(
        self,
        *,
        shop_id: int | None = None,
        shop_ids: Iterable[int] | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
        sources: Iterable[str] | None = None,
        page: int = 0,
        size: int = 20,
    ) -> Any:
        params: dict[str, Any] = {"page": page, "size": size}
        resolved_shop_ids = [int(value) for value in (shop_ids or [])]
        if shop_id is not None and int(shop_id) not in resolved_shop_ids:
            resolved_shop_ids.append(int(shop_id))
        if resolved_shop_ids:
            params["shopIds"] = resolved_shop_ids
        if date_from is not None:
            params["dateFrom"] = int(date_from)
        if date_to is not None:
            params["dateTo"] = int(date_to)
        source_values = [str(value) for value in (sources or []) if str(value).strip()]
        if source_values:
            params["sources"] = source_values
        return await self._request("GET", "/v1/finance/expenses", params=params)

    async def get_finance_orders(
        self,
        *,
        shop_id: int | None = None,
        shop_ids: Iterable[int] | None = None,
        date_from: int | None = None,
        date_to: int | None = None,
        page: int = 0,
        size: int = 1000,
        group: bool | None = False,
    ) -> Any:
        """Return sale/return order items used by the FBO history ledger."""

        resolved_shop_ids = [int(value) for value in (shop_ids or [])]
        if shop_id is not None and int(shop_id) not in resolved_shop_ids:
            resolved_shop_ids.append(int(shop_id))
        params: dict[str, Any] = {
            "page": int(page),
            "size": int(size),
        }
        if group is not None:
            params["group"] = "true" if group else "false"
        if resolved_shop_ids:
            params["shopIds"] = (
                resolved_shop_ids[0]
                if len(resolved_shop_ids) == 1
                else resolved_shop_ids
            )
        if date_from is not None:
            params["dateFrom"] = int(date_from)
        if date_to is not None:
            params["dateTo"] = int(date_to)
        return await self._request("GET", "/v1/finance/orders", params=params)

    async def get_fbo_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 20,
    ) -> Any:
        params = {"page": int(page), "size": int(size)}
        return await self._request("GET", f"/v1/shop/{int(shop_id)}/invoice", params=params)

    async def get_seller_invoices(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
    ) -> Any:
        """Return the seller-wide FBO invoice page scoped to one shop."""

        params = {"page": int(page), "size": int(size)}
        return await self._request(
            "GET",
            f"/v1/shop/{int(shop_id)}/invoice",
            params=params,
        )

    async def get_fbo_invoice_products(self, shop_id: int, invoice_id: int) -> Any:
        params = {"invoiceId": int(invoice_id)}
        return await self._request(
            "GET",
            f"/v1/shop/{int(shop_id)}/invoice/products",
            params=params,
        )

    async def get_returns(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 20,
    ) -> Any:
        params = {"page": int(page), "size": int(size)}
        return await self._request("GET", f"/v1/shop/{int(shop_id)}/return", params=params)

    async def get_seller_returns(
        self,
        shop_id: int,
        *,
        page: int = 0,
        size: int = 50,
    ) -> Any:
        """Return seller warehouse returns scoped to one shop."""

        params = {"page": int(page), "size": int(size)}
        return await self._request(
            "GET",
            f"/v1/shop/{int(shop_id)}/return",
            params=params,
        )

    async def get_return(self, shop_id: int, return_id: int) -> Any:
        return await self._request(
            "GET",
            f"/v1/shop/{int(shop_id)}/return/{int(return_id)}",
        )
