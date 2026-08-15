from __future__ import annotations

from typing import Any


class HTTPError(Exception):
    pass


class RequestError(HTTPError):
    def __init__(self, message: str = "", *, request: Any = None) -> None:
        super().__init__(message)
        self.request = request


class TransportError(RequestError):
    pass


class TimeoutException(TransportError):
    pass


class NetworkError(TransportError):
    pass


class ConnectError(NetworkError):
    pass


class ReadError(NetworkError):
    pass


class RemoteProtocolError(TransportError):
    pass


class ConnectTimeout(TimeoutException):
    pass


class ReadTimeout(TimeoutException):
    pass


class PoolTimeout(TimeoutException):
    pass


class Request:
    def __init__(self, method: str, url: str, **kwargs: Any) -> None:
        self.method = method
        self.url = url
        self.kwargs = kwargs


class Timeout:
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        pass


class AsyncClient:
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        pass

    async def __aenter__(self) -> "AsyncClient":
        return self

    async def __aexit__(self, *args: Any) -> None:
        return None

    async def request(self, *args: Any, **kwargs: Any) -> Any:
        raise RuntimeError("QA httpx stub does not perform network requests")

    async def aclose(self) -> None:
        return None
