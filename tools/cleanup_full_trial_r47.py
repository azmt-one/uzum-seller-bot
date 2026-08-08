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
source = source.replace(
    '"Сейчас открыты:\\\n"',
    '"Например, доступны:\\\n"',
)
source = source.replace(
    '"Hozir ochiq:\\\n"',
    '"Masalan, ochiq:\\\n"',
)
source = source.replace(
    '"После успешного подключения начнутся 3 дня полного бесплатного демо:\\n"',
    '"После успешного подключения начнутся 3 дня полного бесплатного демо. Например:\\n"',
)
source = source.replace(
    '"Muvaffaqiyatli ulanishdan keyin 3 kunlik to‘liq bepul demo boshlanadi:\\n"',
    '"Muvaffaqiyatli ulanishdan keyin 3 kunlik to‘liq bepul demo boshlanadi. Masalan:\\n"',
)

path.write_text(source, encoding="utf-8")
