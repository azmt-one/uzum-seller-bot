from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from app.access_control import (
    AccessControl,
    ROLE_OWNER,
    ROLE_SUPPORT,
)
from db import Database


class AccessControlSecurityTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory(prefix="sellerpro_access_")
        self.database = Database(str(Path(self.tempdir.name) / "bot.db"))
        self.access = AccessControl(self.database.connect)

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def test_unprivileged_actor_cannot_grant_staff_role(self) -> None:
        with patch.dict(os.environ, {}, clear=True):
            with self.assertRaises(PermissionError):
                self.access.set_role(
                    actor_id=12345,
                    telegram_id=54321,
                    role=ROLE_SUPPORT,
                    enabled=True,
                )
            self.assertNotIn(ROLE_SUPPORT, self.access.roles_for(54321))

    def test_security_role_can_manage_non_owner_roles(self) -> None:
        with patch.dict(os.environ, {"SECURITY_IDS": "12345"}, clear=True):
            self.access.set_role(
                actor_id=12345,
                telegram_id=54321,
                role=ROLE_SUPPORT,
                enabled=True,
            )
            self.assertIn(ROLE_SUPPORT, self.access.roles_for(54321))

    def test_security_role_cannot_grant_owner(self) -> None:
        with patch.dict(os.environ, {"SECURITY_IDS": "12345"}, clear=True):
            with self.assertRaises(PermissionError):
                self.access.set_role(
                    actor_id=12345,
                    telegram_id=54321,
                    role=ROLE_OWNER,
                    enabled=True,
                )
            self.assertNotIn(ROLE_OWNER, self.access.roles_for(54321))

    def test_owner_can_grant_owner(self) -> None:
        with patch.dict(os.environ, {"OWNER_IDS": "12345"}, clear=True):
            self.access.set_role(
                actor_id=12345,
                telegram_id=54321,
                role=ROLE_OWNER,
                enabled=True,
            )
            self.assertIn(ROLE_OWNER, self.access.roles_for(54321))


if __name__ == "__main__":
    unittest.main()
