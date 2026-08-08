from __future__ import annotations

import ast
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
MAIN = (ROOT / "main.py").read_text(encoding="utf-8")
TREE = ast.parse(MAIN)
TARGETS = {
    "_web_sync_request",
    "update_fbo_slot_request",
    "update_product_setting",
    "update_finance_setting",
    "_update_cabinet_review_reply",
    "_update_review_auto_reply_claim",
    "_rotate_encrypted_database_values",
    "broadcast_callback",
    "list_fbo_slot_requests",
}


def main() -> None:
    for node in TREE.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name in TARGETS:
            text = ast.get_source_segment(MAIN, node) or ""
            print(f"SECURITY_CONTEXT_BEGIN {node.name}")
            print(text)
            print(f"SECURITY_CONTEXT_END {node.name}")


if __name__ == "__main__":
    main()
