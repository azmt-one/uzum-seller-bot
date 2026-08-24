from __future__ import annotations

from typing import Any


class _Filter:
    def __getattr__(self, name: str) -> "_Filter":
        return self

    def __eq__(self, other: Any) -> "_Filter":
        return self

    def __ne__(self, other: Any) -> "_Filter":
        return self

    def __and__(self, other: Any) -> "_Filter":
        return self

    def __or__(self, other: Any) -> "_Filter":
        return self

    def __invert__(self) -> "_Filter":
        return self

    def in_(self, values: Any) -> "_Filter":
        return self

    def startswith(self, value: Any) -> "_Filter":
        return self

    def endswith(self, value: Any) -> "_Filter":
        return self


F = _Filter()


class BaseMiddleware:
    pass


class _HandlerRegistry:
    def __call__(self, *filters: Any, **kwargs: Any):
        def decorator(function: Any) -> Any:
            return function

        return decorator

    def outer_middleware(self, middleware: Any) -> None:
        return None


class Dispatcher:
    def __init__(self) -> None:
        self.message = _HandlerRegistry()
        self.callback_query = _HandlerRegistry()

    async def start_polling(self, bot: Any) -> None:
        return None


class _BotSession:
    async def close(self) -> None:
        return None


class Bot:
    def __init__(self, token: str, **kwargs: Any) -> None:
        self.token = token
        self.session = _BotSession()

    async def send_message(self, *args: Any, **kwargs: Any) -> None:
        return None

    async def send_document(self, *args: Any, **kwargs: Any) -> None:
        return None

    async def delete_webhook(self, *args: Any, **kwargs: Any) -> None:
        return None
