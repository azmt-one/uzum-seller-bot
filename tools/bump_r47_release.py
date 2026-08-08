from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAIN = ROOT / "main.py"
MANIFEST = ROOT / "RELEASE_MANIFEST.json"
OLD = "2026.08.06-premium-r46-loss-history"
NEW = "2026.08.08-premium-r47-full-trial-audit"

source = MAIN.read_text(encoding="utf-8")
old_literal = f'PREMIUM_RELEASE_VERSION = "{OLD}"'
new_literal = f'PREMIUM_RELEASE_VERSION = "{NEW}"'
if source.count(old_literal) == 1:
    source = source.replace(old_literal, new_literal, 1)
elif source.count(new_literal) != 1:
    raise RuntimeError("Unexpected PREMIUM_RELEASE_VERSION shape; refusing blind patch")
MAIN.write_text(source, encoding="utf-8")

manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
if manifest.get("release_version") not in {OLD, NEW}:
    raise RuntimeError("Unexpected manifest release_version")
manifest["release_version"] = NEW
manifest["built_at"] = "2026-08-08T23:50:00+05:00"
MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(NEW)
