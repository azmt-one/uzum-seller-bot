"""One path resolver for the application and its read-only healthcheck."""
from __future__ import annotations

import os


def database_path() -> str:
    # Keep existing installations and the legacy alias on their existing DB.
    # Containers set DB_PATH=/app/data/bot.db explicitly; never move data here.
    return (os.getenv("DB_PATH", "").strip()
            or os.getenv("BOT_DB_PATH", "").strip()
            or "bot.db")
