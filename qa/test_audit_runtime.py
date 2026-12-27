"""The temporary ImageMath mitigation must never hide unrelated audit failures."""
from datetime import datetime, timezone
import json
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import audit_runtime
from app import pillow_runtime


class TestDependencyGate(unittest.TestCase):
    def run_audit(self, *, code=1, cve="CVE-2026-137940", package="pillow", version="13.0.0",
                  fixes=(), extra=(), year=2026, clean=False):
        issue = {"id": cve, "fix_versions": list(fixes)}
        deps = [{"name": package, "version": version, "vulns": [] if clean else [issue]}, *extra]
        scan = SimpleNamespace(returncode=code, stdout=json.dumps({"dependencies": deps}))
        with patch.object(audit_runtime, "check"), patch.object(audit_runtime, "datetime") as clock, \
                patch.object(audit_runtime.subprocess, "run", return_value=scan):
            clock.now.return_value = datetime(year, 12, 28, tzinfo=timezone.utc)
            audit_runtime.audit()

    def test_only_exact_mitigated_advisory(self):
        self.run_audit()
        self.run_audit(code=0, clean=True)
        for kwargs in (dict(code=2), dict(clean=True), dict(year=2027), dict(fixes=["13.1.0"]),
                       dict(package="other"), dict(version="12.0.0"), dict(cve="CVE-OTHER"),
                       dict(extra=[{"skip_reason": "not scanned"}]),
                       dict(extra=[{"name": "other", "version": "1", "vulns": [{"id": "new", "fix_versions": []}]}])):
            with self.subTest(kwargs=kwargs), self.assertRaises(SystemExit):
                self.run_audit(**kwargs)

    def test_native_module_present(self):
        with patch.object(pillow_runtime, "version", return_value="13.0.0"), \
                patch.object(pillow_runtime, "find_spec", return_value=object()), \
                self.assertRaises(RuntimeError):
            audit_runtime.audit()
