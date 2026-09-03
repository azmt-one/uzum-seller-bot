from __future__ import annotations

from typing import Any


class _Simple:
    def __init__(self, *args: Any, **kwargs: Any) -> None:
        self.args = args
        self.__dict__.update(kwargs)


class CallbackQuery(_Simple):
    from_user: Any
    message: Any
    data: str | None

    async def answer(self, *args: Any, **kwargs: Any) -> None:
        return None


class BufferedInputFile(_Simple):
    def __init__(self, file: bytes, filename: str, chunk_size: int = 65536) -> None:
        super().__init__(file=file, filename=filename, chunk_size=chunk_size)
        self.data = file
        self.filename = filename
        self.chunk_size = chunk_size


class FSInputFile(_Simple):
    pass


class InlineKeyboardButton(_Simple):
    pass


class InlineKeyboardMarkup(_Simple):
    pass


class KeyboardButton(_Simple):
    pass


class Message(_Simple):
    text: str | None
    from_user: Any
    chat: Any

    async def answer(self, *args: Any, **kwargs: Any) -> None:
        return None

    async def answer_document(self, *args: Any, **kwargs: Any) -> None:
        return None

    async def edit_text(self, *args: Any, **kwargs: Any) -> None:
        return None


class ReplyKeyboardMarkup(_Simple):
    pass
