from __future__ import annotations

"""Regression coverage for hardened healthcheck environment parsing."""

import os
import unittest
from unittest.mock import patch

from app.healthcheck import _env_int


class HealthcheckConfigTests(unittest.TestCase):
    def test_invalid_integer_uses_default(self) -> None:
        with patch.dict(os.environ, {"HEALTH_WORKER_MAX_AGE_SECONDS": "oops"}, clear=False):
            self.assertEqual(
                _env_int("HEALTH_WORKER_MAX_AGE_SECONDS", 300, 60, 86_400),
                300,
            )

    def test_value_is_clamped_to_minimum(self) -> None:
        with patch.dict(os.environ, {"HEALTH_WORKER_MAX_AGE_SECONDS": "1"}, clear=False):
            self.assertEqual(
                _env_int("HEALTH_WORKER_MAX_AGE_SECONDS", 300, 60, 86_400),
                60,
            )

    def test_value_is_clamped_to_maximum(self) -> None:
        with patch.dict(os.environ, {"HEALTH_WORKER_MAX_AGE_SECONDS": "999999"}, clear=False):
            self.assertEqual(
                _env_int("HEALTH_WORKER_MAX_AGE_SECONDS", 300, 60, 86_400),
                86_400,
            )

    def test_valid_value_is_preserved(self) -> None:
        with patch.dict(os.environ, {"HEALTH_WORKER_MAX_AGE_SECONDS": "600"}, clear=False):
            self.assertEqual(
                _env_int("HEALTH_WORKER_MAX_AGE_SECONDS", 300, 60, 86_400),
                600,
            )


if __name__ == "__main__":
    unittest.main()
