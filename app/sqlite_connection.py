from __future__ import annotations

import sqlite3
from types import TracebackType
from typing import Literal


class ClosingConnection(sqlite3.Connection):
    """Commit/roll back a context and release its file handle deterministically."""

    def __exit__(self, exc_type: type[BaseException] | None,
                 exc: BaseException | None, traceback: TracebackType | None) -> Literal[False]:
        try:
            return super().__exit__(exc_type, exc, traceback)
        finally:
            self.close()
