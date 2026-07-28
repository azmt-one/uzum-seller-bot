from __future__ import annotations

from typing import Any


class TimeoutException(Exception):
    pass


class NetworkError(Exception):
    pass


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
