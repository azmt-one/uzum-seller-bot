from __future__ import annotations

from typing import Any


class FSMContext:
    def __init__(self) -> None:
        self._data: dict[str, Any] = {}

    async def set_state(self, state: Any) -> None:
        return None

    async def set_data(self, data: dict[str, Any]) -> None:
        self._data = dict(data)

    async def get_data(self) -> dict[str, Any]:
        return dict(self._data)

    async def update_data(self, **kwargs: Any) -> None:
        self._data.update(kwargs)

    async def clear(self) -> None:
        self._data.clear()
