from __future__ import annotations

import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = (ROOT / "main.py").read_text(encoding="utf-8")
TREE = ast.parse(SOURCE)
OUT = ROOT / "TRIAL_COPY_SCAN.txt"
MARKERS = (
    "огранич",
    "cheklan",
    "qolgan",
    "остальн",
    "только",
    "faqat",
    "3 основные",
    "3 ta asosiy",
)

lines = SOURCE.splitlines()
hits: list[str] = []
for node in TREE.body:
    if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
        continue
    start = node.lineno - 1
    end = int(node.end_lineno or node.lineno)
    segment = "\n".join(lines[start:end])
    lowered = segment.casefold()
    if "trial" not in lowered and "demo" not in lowered and "демо" not in lowered:
        continue
    for offset, raw in enumerate(lines[start:end], start=node.lineno):
        low = raw.casefold()
        if any(marker in low for marker in MARKERS):
            hits.append(f"{node.name}:{offset}: {raw.strip()}")

OUT.write_text("\n".join(hits) + ("\n" if hits else "NO_HITS\n"), encoding="utf-8")
print(f"trial copy scan hits={len(hits)}")
