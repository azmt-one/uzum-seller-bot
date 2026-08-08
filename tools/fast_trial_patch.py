from __future__ import annotations

import ast
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"


def function_slice(source: str, name: str) -> tuple[int, int, str]:
    tree = ast.parse(source)
    nodes = [
        node for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == name
    ]
    if len(nodes) != 1:
        raise RuntimeError(f"Expected exactly one {name}, found {len(nodes)}")
    node = nodes[0]
    lines = source.splitlines(keepends=True)
    starts = [0]
    for item in lines:
        starts.append(starts[-1] + len(item))
    start = starts[node.lineno - 1]
    end = starts[int(node.end_lineno or node.lineno)]
    return start, end, source[start:end]


def patch_premium_gate(source: str) -> tuple[str, int]:
    start, end, segment = function_slice(source, "require_premium_subscription")
    old = '''    if level in {"admin", "paid"}:\n        return True\n    if level == "trial":\n        await send_trial_premium_locked(message, telegram_id)\n        return False\n'''
    new = '''    if level in {"admin", "paid", "trial"}:\n        return True\n'''
    if old in segment:
        segment = segment.replace(old, new, 1)
        segment = segment.replace(
            "Allow only a paid subscription or admin access. Trial users receive the plan selector, while expired/blocked users retain the existing access-ended screen.",
            "Allow admin, paid and active full-trial access. Expired/blocked users retain the existing access-ended screen.",
        )
        return source[:start] + segment + source[end:], 1
    if '{"admin", "paid", "trial"}' in segment and "send_trial_premium_locked" not in segment:
        return source, 0
    raise RuntimeError("Unexpected premium subscription gate")


def patch_help(source: str) -> tuple[str, int]:
    start, end, segment = function_slice(source, "button_help")
    segment = segment.replace('    trial = access_level == "trial"\n', "")
    pattern = re.compile(
        r'(?ms)^(?P<indent>[ \t]+)if trial:\n.*?^(?P=indent)elif access_level in \{"admin", "paid"\}:\n'
    )
    segment, count = pattern.subn(
        lambda match: f'{match.group("indent")}if access_level in {{"admin", "paid", "trial"}}:\n',
        segment,
    )
    if count not in {0, 2}:
        raise RuntimeError(f"Expected 0 or 2 trial help branches, found {count}")
    if count == 0 and (
        'access_level in {"admin", "paid", "trial"}' not in segment
        or "if trial:" in segment
    ):
        raise RuntimeError("Full trial help branch postcondition failed")
    return source[:start] + segment + source[end:], count


def patch_copy(source: str) -> tuple[str, int]:
    replacements = {
        "Ограниченный бесплатный демо-доступ": "Полный бесплатный демо-доступ",
        "ограниченный бесплатный демо-доступ": "полный бесплатный демо-доступ",
        "ограниченного демо-доступа": "полного демо-доступа",
        "ограниченный демо-доступ": "полный демо-доступ",
        "Cheklangan bepul demo": "To‘liq bepul demo",
        "cheklangan bepul demo": "to‘liq bepul demo",
        "cheklangan demo": "to‘liq demo",
        "bugungi savdo, savdo xabarlari va kechagi hisobot ochiq.": "barcha funksiyalar cheklovsiz ochiq.",
        "сегодняшние продажи, уведомления о продажах и вчерашний отчёт доступны.": "все функции бота доступны без ограничений.",
        "продажи сегодня, уведомления о продажах и вчерашний отчёт доступны.": "все функции бота доступны без ограничений.",
        "сегодняшние продажи, уведомления о продажах и вчерашний отчёт открыты.": "все функции бота доступны без ограничений.",
    }
    count = 0
    for old, new in replacements.items():
        occurrences = source.count(old)
        if occurrences:
            source = source.replace(old, new)
            count += occurrences
    return source, count


def verify(source: str) -> None:
    ast.parse(source)
    lines = source.splitlines(keepends=True)
    tree = ast.parse(source)
    forbidden = (
        "Остальные возможности",
        "Qolgan imkoniyatlar",
        "ограниченного демо-доступа",
        "Ограниченный бесплатный демо-доступ",
        "Cheklangan bepul demo",
        "cheklangan demo",
    )
    violations: list[str] = []
    for node in tree.body:
        if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            continue
        if node.name == "send_trial_premium_locked":
            continue
        segment = "".join(lines[node.lineno - 1 : int(node.end_lineno or node.lineno)])
        for phrase in forbidden:
            if phrase in segment:
                violations.append(f"{node.name}: {phrase}")
        if node.name == "require_premium_subscription":
            if '{"admin", "paid", "trial"}' not in segment:
                violations.append("require_premium_subscription lacks trial")
            if "send_trial_premium_locked" in segment:
                violations.append("require_premium_subscription locks trial")
    if violations:
        raise RuntimeError("Full trial verification failed: " + "; ".join(violations))
    if len(source.splitlines()) > 40000:
        raise RuntimeError("main.py exceeds architecture line budget")


def main() -> None:
    source = MAIN.read_text(encoding="utf-8")
    source, premium = patch_premium_gate(source)
    source, help_count = patch_help(source)
    source, copy_count = patch_copy(source)
    verify(source)
    MAIN.write_text(source, encoding="utf-8")
    print(
        f"fast full-trial patch premium={premium} help={help_count} "
        f"copy={copy_count} lines={len(source.splitlines())}"
    )


if __name__ == "__main__":
    main()
