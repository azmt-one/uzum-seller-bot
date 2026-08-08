from __future__ import annotations

import ast
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def patch_main() -> None:
    path = ROOT / "main.py"
    source = path.read_text(encoding="utf-8")
    tree = ast.parse(source)
    function = next(
        node
        for node in tree.body
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
        and node.name == "_web_sync_request"
    )
    block = ast.get_source_segment(source, function) or ""
    if "_web_request_url = urlparse(" not in block:
        request_call = next(
            node
            for node in ast.walk(function)
            if isinstance(node, ast.Call)
            and isinstance(node.func, ast.Attribute)
            and node.func.attr == "Request"
            and isinstance(node.func.value, ast.Attribute)
            and node.func.value.attr == "request"
            and node.args
        )
        target = ast.get_source_segment(source, request_call.args[0])
        if not target:
            raise RuntimeError("Cannot determine web Request URL expression")
        lines = source.splitlines(keepends=True)
        insert_at = int(request_call.lineno) - 1
        call_line = lines[insert_at]
        indent = call_line[: len(call_line) - len(call_line.lstrip())]
        validation = (
            f"{indent}_web_request_url = urlparse(str({target} or \"\"))\n"
            f"{indent}if _web_request_url.scheme not in {{\"http\", \"https\"}} or not _web_request_url.hostname:\n"
            f"{indent}    raise ValueError(\"Web bridge URL must use http or https and include a hostname\")\n"
        )
        lines.insert(insert_at, validation)
        source = "".join(lines)
    source = source.replace(
        "with urllib.request.urlopen(request, timeout=WEB_SYNC_TIMEOUT_SECONDS) as response:",
        "with urllib.request.urlopen(request, timeout=WEB_SYNC_TIMEOUT_SECONDS) as response:  # nosec B310 - URL scheme and hostname validated above",
        1,
    )
    path.write_text(source, encoding="utf-8")


def patch_cabinet() -> None:
    path = ROOT / "uzum_cabinet.py"
    source = path.read_text(encoding="utf-8")
    source = source.replace(
        "from urllib.parse import urlencode\n",
        "from urllib.parse import urlencode, urlparse\n",
        1,
    )
    anchor = '        self.base_url = str(base_url or "").strip().rstrip("/")\n'
    validation = anchor + (
        "        parsed_base_url = urlparse(self.base_url)\n"
        "        if (\n"
        "            parsed_base_url.scheme not in {\"http\", \"https\"}\n"
        "            or not parsed_base_url.hostname\n"
        "        ):\n"
        "            raise ValueError(\n"
        "                \"Uzum cabinet base_url must use http or https and include a hostname\"\n"
        "            )\n"
    )
    if "parsed_base_url = urlparse(self.base_url)" not in source:
        if anchor not in source:
            raise RuntimeError("Uzum cabinet base_url anchor not found")
        source = source.replace(anchor, validation, 1)
    source = source.replace(
        "with urllib.request.urlopen(request, timeout=self.timeout_seconds) as response:",
        "with urllib.request.urlopen(request, timeout=self.timeout_seconds) as response:  # nosec B310 - base_url validated in __init__",
        1,
    )
    path.write_text(source, encoding="utf-8")


def patch_tests() -> None:
    path = ROOT / "qa" / "test_uzum_cabinet.py"
    source = path.read_text(encoding="utf-8")
    marker = "    def test_request_propagates_per_call_language(self) -> None:\n"
    tests = '''    def test_base_url_rejects_non_http_schemes_and_missing_host(self) -> None:
        for value in ("file:///tmp/cabinet", "ftp://api-seller.uzum.uz/api", "https:///api"):
            with self.subTest(base_url=value):
                with self.assertRaises(ValueError):
                    UzumCabinetClient("access", "refresh", base_url=value)

    def test_base_url_accepts_http_and_https(self) -> None:
        https_client = UzumCabinetClient(
            "access", "refresh", base_url="https://api-seller.uzum.uz/api/"
        )
        http_client = UzumCabinetClient(
            "access", "refresh", base_url="http://localhost:8080/api/"
        )
        self.assertEqual(https_client.base_url, "https://api-seller.uzum.uz/api")
        self.assertEqual(http_client.base_url, "http://localhost:8080/api")

'''
    if "test_base_url_rejects_non_http_schemes_and_missing_host" not in source:
        if marker not in source:
            raise RuntimeError("Cabinet test insertion marker not found")
        source = source.replace(marker, tests + marker, 1)
    path.write_text(source, encoding="utf-8")


def patch_source_test() -> None:
    path = ROOT / "qa" / "test_full_trial_access.py"
    source = path.read_text(encoding="utf-8")
    marker = "    def test_trial_copy_no_longer_describes_restricted_access(self) -> None:\n"
    test = '''    def test_web_bridge_validates_http_scheme_before_urlopen(self) -> None:
        left = MAIN_SOURCE.index("def _web_sync_request(")
        block = MAIN_SOURCE[left:left + 2500]
        self.assertIn('scheme not in {"http", "https"}', block)
        self.assertIn("hostname", block)
        self.assertLess(block.index("scheme not in"), block.index("urlopen"))

'''
    if "test_web_bridge_validates_http_scheme_before_urlopen" not in source:
        if marker not in source:
            raise RuntimeError("Full-trial/source test insertion marker not found")
        source = source.replace(marker, test + marker, 1)
    path.write_text(source, encoding="utf-8")


if __name__ == "__main__":
    patch_main()
    patch_cabinet()
    patch_tests()
    patch_source_test()
    print("HTTP URL scheme hardening applied")
