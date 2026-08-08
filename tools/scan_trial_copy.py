from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
OUT = ROOT / "TRIAL_COPY_SCAN.txt"
source = MAIN.read_text(encoding="utf-8")

replacements = (
    (
        '"🎁 <b>Бесплатный демо-доступ с ограничениями</b>\\n"',
        '"🎁 <b>Полный бесплатный демо-доступ</b>\\n"',
    ),
    (
        '"Открыты 3 базовые функции. Остальные доступны по подписке."',
        '"Все функции открыты без ограничений на 3 дня."',
    ),
)
for old, new in replacements:
    count = source.count(old)
    if count == 1:
        source = source.replace(old, new, 1)
    elif new not in source:
        raise RuntimeError(
            f"Unexpected trial copy shape: old_count={count}; refusing blind patch: {old}"
        )

forbidden = (
    "Бесплатный демо-доступ с ограничениями",
    "Ограниченный бесплатный демо-доступ",
    "ограниченного демо-доступа",
    "Открыты 3 базовые функции. Остальные доступны по подписке.",
    "Cheklangan bepul demo",
    "cheklangan demo",
    "Остальные возможности открываются в полной подписке",
    "Qolgan imkoniyatlar to‘liq obunada ochiladi",
    "3 ta asosiy imkoniyat ochiq. Qolganlari to‘liq obunada.",
    "bugungi savdo, savdo xabarlari va kechagi hisobot ochiq",
)

tree = ast.parse(source)
lines = source.splitlines(keepends=True)
targets = {
    "demo_status_banner",
    "subscription_status_text",
    "start",
    "subscribe",
    "button_help",
    "require_premium_subscription",
    "main_menu_for_user",
    "sales_menu_for_user",
    "settings_menu_for_user",
}
hits: list[str] = []
for node in tree.body:
    if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
        continue
    if node.name not in targets:
        continue
    segment = "".join(lines[node.lineno - 1 : int(node.end_lineno or node.lineno)])
    for phrase in forbidden:
        if phrase in segment:
            hits.append(f"{node.name}: {phrase}")

if hits:
    OUT.write_text("\n".join(hits) + "\n", encoding="utf-8")
    raise RuntimeError("Restricted trial copy remains: " + "; ".join(hits))

required = (
    "Полный бесплатный демо-доступ",
    "Все функции открыты без ограничений на 3 дня.",
    "To‘liq bepul demo",
    "Barcha funksiyalar 3 kun davomida cheklovsiz ochiq.",
    'access_level in {"admin", "paid", "trial"}',
)
missing = [phrase for phrase in required if phrase not in source]
if missing:
    raise RuntimeError("Missing full-trial copy/access postconditions: " + repr(missing))

MAIN.write_text(source, encoding="utf-8")
OUT.write_text("NO_HITS\n", encoding="utf-8")
print("trial copy scan clean; full RU/UZ banners normalized")
