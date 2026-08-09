from __future__ import annotations

import unittest

from uzum_client import UzumApiError, _sanitize_error_body


class UzumClientSecurityTests(unittest.TestCase):
    def test_bearer_token_is_removed_from_error_body(self) -> None:
        secret = "seller-api-token-1234567890"
        sanitized = _sanitize_error_body(f"Authorization: Bearer {secret}")
        self.assertNotIn(secret, sanitized)
        self.assertIn("[redacted]", sanitized)

    def test_assignment_style_secrets_are_removed(self) -> None:
        secret = "top-secret-value-123"
        for field in ("token", "secret", "password", "api_key"):
            sanitized = _sanitize_error_body(f"{field}={secret}")
            self.assertNotIn(secret, sanitized)
            self.assertIn("[redacted]", sanitized)

    def test_exception_string_never_exposes_bearer_token(self) -> None:
        secret = "bearer-secret-abcdefghijk"
        error = UzumApiError(
            401,
            f'{{"message":"invalid", "authorization":"Bearer {secret}"}}',
        )
        rendered = str(error)
        self.assertNotIn(secret, rendered)
        self.assertIn("Uzum API error 401", rendered)
        self.assertIn("[redacted]", rendered)

    def test_error_body_remains_bounded(self) -> None:
        sanitized = _sanitize_error_body("x" * 2_000)
        self.assertEqual(len(sanitized), 700)


if __name__ == "__main__":
    unittest.main()
