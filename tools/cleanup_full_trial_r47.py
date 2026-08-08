from __future__ import annotations

from pathlib import Path


path = Path("main.py")
source = path.read_text(encoding="utf-8")

source = source.replace(
    '"успешного подключения магазина; во время демо доступны все возможности Seller Pro. "\n'
    '            "и отчёт за вчера.\\n\\n"',
    '"успешного подключения магазина; во время демо доступны все возможности Seller Pro.\\n\\n"',
)
source = source.replace(
    '"Остальные возможности открываются в полной подписке."',
    '"Во время демо доступны все возможности Seller Pro."',
)

path.write_text(source, encoding="utf-8")
