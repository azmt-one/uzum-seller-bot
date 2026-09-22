"""Safe fallback for legacy messages that are still rendered in Russian.

New messages should be rendered in the recipient's language and sent with
auto_translate=False. Never use this fallback to translate arbitrary user text.
"""

from __future__ import annotations

import re

from app.runtime_translation_catalog import RU_UZ_PHRASES

# One pass, longest complete phrase first. A replacement is never fed back into
# the matcher. Unicode word boundaries prevent e.g. подключен -> ulanganия,
# сум -> so‘mка, дня -> сегоkun and сек -> soniyaунд.
_PHRASES = "|".join(
    re.escape(source)
    for source in sorted(RU_UZ_PHRASES, key=len, reverse=True)
)
# Preserve machine-readable values, links, HTML attributes and Telegram commands.
# Include whitespace in code/pre; these often contain full diagnostic payloads.
_PROTECTED = (
    r"<(?P<verbatim>code|pre)\b[^>]*>[\s\S]*?</(?P=verbatim)\s*>"
    r"|<[^>]+>"
    r"|(?:https?://|tg://|www\.)[^\s<>]+"
    r"|(?<!\w)[@\w.+-]+@[\w.-]+\.[\w-]+"
    r"|(?<!\w)@\w+"
    r"|(?<![\w<])/\w+(?:@\w+)?"
)
_PROTECTED_PATTERN = re.compile(_PROTECTED)
_PATTERN = re.compile(
    r"(?P<protected>" + _PROTECTED + r")|(?<![\w’‘'])"
    r"(?P<phrase>" + _PHRASES + r")(?![\w’‘'])"
)


def translate_runtime_text_to_uz(text: str) -> str:
    """Translate known UI phrases without rewriting word stems or markup."""
    if not isinstance(text, str) or not text:
        return text

    def replace(match: re.Match[str]) -> str:
        phrase = match.group("phrase")
        return RU_UZ_PHRASES[phrase] if phrase is not None else match.group(0)

    translated = _PATTERN.sub(replace, text)
    # Missing catalogue entries must not produce e.g. "Xulosa магазина".
    # Leave an unknown legacy message intact; migrate it to a native template.
    # Do not inspect opaque commands, identifiers or customer diagnostic code.
    visible = _PROTECTED_PATTERN.sub("", translated)
    return text if re.search(r"[А-Яа-яЁё]", visible) else translated
