from pathlib import Path

# One-time guarded patch helper. It is deleted from the release branch after use.
path = Path('main.py')
source = path.read_text(encoding='utf-8')
replacements = {
    '"3 ta asosiy imkoniyat ochiq. Qolganlari to‘liq obunada."': '"Barcha funksiyalar 3 kun davomida cheklovsiz ochiq."',
    '"• bugungi savdo\\n• savdo xabarlari\\n• kechagi hisobot."': '"• barcha funksiyalar 3 kun davomida cheklovsiz ochiq."',
}
changed = 0
for old, new in replacements.items():
    count = source.count(old)
    if count != 1:
        raise RuntimeError(f'Expected exactly one occurrence, got {count}: {old}')
    source = source.replace(old, new, 1)
    changed += 1

for forbidden in (
    '3 ta asosiy imkoniyat ochiq. Qolganlari to‘liq obunada.',
    '• bugungi savdo\\n• savdo xabarlari\\n• kechagi hisobot.',
):
    if forbidden in source:
        raise RuntimeError(f'Legacy trial restriction copy remains: {forbidden}')

path.write_text(source, encoding='utf-8')
print(f'finalized trial copy replacements={changed}')
