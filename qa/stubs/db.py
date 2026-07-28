from __future__ import annotations

import base64
import sqlite3
from pathlib import Path


class Database:
    def __init__(self, path: str) -> None:
        self.path = Path(path)

    def connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        return connection


class TokenCipher:
    def __init__(self, key: str) -> None:
        self.key = key

    def encrypt(self, value: str) -> str:
        return base64.urlsafe_b64encode(value.encode("utf-8")).decode("ascii")

    def decrypt(self, value: str) -> str:
        return base64.urlsafe_b64decode(value.encode("ascii")).decode("utf-8")
