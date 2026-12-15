"""Synchronize the public bot name without blocking polling on Telegram errors."""
import asyncio
import logging
from typing import Any


async def sync_display_name(bot: Any) -> None:
    for language in ("", "ru", "uz"):
        try:
            async with asyncio.timeout(4):
                current = await bot.get_my_name(language_code=language)
                if current.name != "ZUMIQ":
                    await bot.set_my_name(name="ZUMIQ", language_code=language)
                    logging.info("ZUMIQ_NAME_UPDATED language=%s", language or "default")
        except Exception as error:
            logging.warning("ZUMIQ_NAME_FAILED language=%s error=%s",
                            language or "default", type(error).__name__)
            break
