from __future__ import annotations

from typing import Any


class DefaultBotProperties:
    def __init__(self, **kwargs: Any) -> None:
        self.__dict__.update(kwargs)
