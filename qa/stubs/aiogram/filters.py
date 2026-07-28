from __future__ import annotations

from typing import Any


class Command:
    def __init__(self, *commands: str, **kwargs: Any) -> None:
        self.commands = commands
