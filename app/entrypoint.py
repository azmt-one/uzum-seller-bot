from __future__ import annotations

import asyncio

import main as bot_main

from app.loss_debug import register_loss_debug


def run() -> None:
    """Attach extracted handlers, then start the existing bot lifecycle."""

    register_loss_debug(bot_main)
    asyncio.run(bot_main.main())


if __name__ == "__main__":
    run()
