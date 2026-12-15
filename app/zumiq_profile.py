"""Synchronize the public bot name without blocking polling on Telegram errors."""
import asyncio
import logging
from typing import Any

from aiogram.exceptions import TelegramAPIError

logger = logging.getLogger(__name__)


async def sync_display_name(bot: Any) -> None:
    for language in ("", "ru", "uz"):
        try:
            async with asyncio.timeout(4):
                current = await bot.get_my_name(language_code=language)
                if current.name != "ZUMIQ":
                    await bot.set_my_name(name="ZUMIQ", language_code=language)
                    logger.info("ZUMIQ_NAME_UPDATED language=%s", language or "default")
        except (TelegramAPIError, TimeoutError, OSError, AttributeError) as error:
            logger.warning("ZUMIQ_NAME_FAILED language=%s error=%s",
                            language or "default", type(error).__name__)
            break
