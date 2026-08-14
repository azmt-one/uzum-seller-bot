from __future__ import annotations

import traceback
import unittest


_ORIGINAL_FAILURE = unittest.TextTestResult.addFailure
_ORIGINAL_ERROR = unittest.TextTestResult.addError


def _annotation(kind: str, test: unittest.case.TestCase, err) -> None:
    test_id = test.id()
    message = "".join(traceback.format_exception(*err))[-1800:]
    message = message.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
    print(f"::error title={kind}: {test_id}::{message}", flush=True)


def _add_failure(self, test, err):
    _annotation("Unit failure", test, err)
    return _ORIGINAL_FAILURE(self, test, err)


def _add_error(self, test, err):
    _annotation("Unit error", test, err)
    return _ORIGINAL_ERROR(self, test, err)


unittest.TextTestResult.addFailure = _add_failure
unittest.TextTestResult.addError = _add_error


class CiDiagnosticHookTests(unittest.TestCase):
    def test_failure_annotation_hook_is_installed(self) -> None:
        self.assertIs(unittest.TextTestResult.addFailure, _add_failure)
        self.assertIs(unittest.TextTestResult.addError, _add_error)
