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

    def list_shops(self, telegram_id: int) -> list[sqlite3.Row]:
        with self.connect() as connection:
            return connection.execute(
                "SELECT * FROM shops WHERE telegram_id = ? ORDER BY shop_id",
                (telegram_id,),
            ).fetchall()

    def get_encrypted_token(self, telegram_id: int) -> str | None:
        with self.connect() as connection:
            row = connection.execute(
                "SELECT uzum_token_encrypted FROM users WHERE telegram_id = ?",
                (int(telegram_id),),
            ).fetchone()
        return str(row["uzum_token_encrypted"]) if row and row["uzum_token_encrypted"] else None


class TokenCipher:
    def __init__(self, key: str) -> None:
        self.key = key

    def encrypt(self, value: str) -> str:
        return base64.urlsafe_b64encode(value.encode("utf-8")).decode("ascii")

    def decrypt(self, value: str) -> str:
        return base64.urlsafe_b64decode(value.encode("ascii")).decode("utf-8")
