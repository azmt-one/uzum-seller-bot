from __future__ import annotations

import asyncio
import os
import sys
import tempfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
STUBS = Path(__file__).resolve().parent / "stubs"
sys.path.insert(0, str(STUBS))
sys.path.insert(1, str(ROOT))

temporary = tempfile.TemporaryDirectory()
os.environ["TELEGRAM_BOT_TOKEN"] = (
    "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
)
os.environ["ENCRYPTION_KEY"] = (
    "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA="
)
os.environ["DB_PATH"] = str(Path(temporary.name) / "startup.db")
os.environ["OWNER_IDS"] = "41999"
os.environ["NEW_ORDER_NOTIFICATIONS"] = "0"
os.environ["SALE_NOTIFICATIONS"] = "0"
os.environ["STOCK_CHANGE_NOTIFICATIONS"] = "0"
os.environ["REVIEW_NOTIFICATIONS"] = "0"
os.environ["FBO_BOOKING_ENABLED"] = "0"

import main  # noqa: E402


class _StubSession:
    async def close(self) -> None:
        return None


# The aiogram QA stub deliberately has no network session. Production Bot does;
# provide the smallest compatible close hook so this test reaches and exits the
# real startup coroutine rather than stopping at import time.
main.bot.session = _StubSession()

asyncio.run(main.main())

assert main.PREMIUM_RELEASE_VERSION == "2026.09.12-r131-manager-shop-verification"
assert main._ADMIN_NAVIGATION_REGISTERED is True
assert main._FSM_NAVIGATION_RUNTIME_INSTALLED is True
regular_font, bold_font = main._fbo_pdf_font_paths()
assert regular_font.is_file()
assert bold_font.is_file()

print("MAIN_STARTUP_SMOKE_OK")
