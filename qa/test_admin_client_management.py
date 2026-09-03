from __future__ import annotations

import inspect
import unittest

from app import admin_client_management as management
from app import business_dynamics_runtime


class _Database:
    def __init__(self) -> None:
        self.users = {
            1139133259: {
                "telegram_id": 1139133259,
                "username": "seller_one",
                "first_name": "Seller",
                "created_at": "2026-08-01T10:00:00+00:00",
                "updated_at": "2026-09-03T10:00:00+00:00",
                "uzum_token_encrypted": "encrypted",
                "token_connected_at": "2026-08-02T10:00:00+00:00",
                "default_shop_id": 60135,
            }
        }
        self.shops = {
            1139133259: [
                {
                    "shop_id": 60135,
                    "title": "Main shop",
                },
                {
                    "shop_id": 60136,
                    "title": "Second shop",
                },
            ]
        }

    def get_user(self, telegram_id: int):
        return self.users.get(telegram_id)

    def list_shops(self, telegram_id: int):
        return self.shops.get(telegram_id, [])


def _runtime(*, permissions: set[str] | None = None):
    allowed = permissions or set()
    database = _Database()
    return {
        "db": database,
        "ensure_subscription": lambda telegram_id: {
            "trial_started_at": "2026-09-01T10:00:00+00:00",
            "trial_until": "2026-09-04T10:00:00+00:00",
            "subscription_until": None,
            "blocked": 0,
        },
        "subscription_access_level": lambda telegram_id: "trial",
        "is_admin": lambda telegram_id: False,
        "get_shop_connection_mode": (
            lambda telegram_id, shop_id: "manager" if shop_id == 60135 else "api"
        ),
        "has_admin_permission": lambda actor_id, permission: permission in allowed,
    }


class AdminClientManagementTests(unittest.TestCase):
    def test_target_id_accepts_only_positive_numeric_telegram_id(self) -> None:
        self.assertEqual(management._target_id("1139133259"), 1139133259)
        self.assertIsNone(management._target_id("@seller"))
        self.assertIsNone(management._target_id("-1"))
        self.assertIsNone(management._target_id(""))

    def test_unknown_user_does_not_create_subscription_row(self) -> None:
        runtime = _runtime()
        calls: list[int] = []
        runtime["ensure_subscription"] = lambda telegram_id: calls.append(telegram_id)

        result = management._client_snapshot(runtime, 999999999)

        self.assertIsNone(result)
        self.assertEqual(calls, [])

    def test_card_uses_telegram_identity_and_lists_connection_modes(self) -> None:
        runtime = _runtime()
        snapshot = management._client_snapshot(runtime, 1139133259)
        self.assertIsNotNone(snapshot)
        snapshot["manager_mode"] = "manager"

        text = management._client_card(
            snapshot,
            lang="ru",
            format_datetime=lambda value: str(value or "—"),
        )

        self.assertIn("Управление клиентом", text)
        self.assertIn("1139133259", text)
        self.assertIn("@seller_one", text)
        self.assertIn("60135", text)
        self.assertIn("полное", text)
        self.assertIn("60136", text)
        self.assertIn("API", text)
        self.assertNotIn("ИП", text)
        self.assertNotIn("Фирма", text)

    def test_buttons_are_limited_by_admin_permissions(self) -> None:
        runtime = _runtime(permissions={"subscriptions.manage"})
        snapshot = management._client_snapshot(runtime, 1139133259)
        self.assertIsNotNone(snapshot)

        markup = management._actions_markup(
            runtime,
            actor_id=700001,
            snapshot=snapshot,
            lang="ru",
        )
        buttons = [button for row in markup.inline_keyboard for button in row]
        callbacks = {button.callback_data for button in buttons}

        self.assertIn("acma:d:1139133259", callbacks)
        self.assertIn("acma:3:1139133259", callbacks)
        self.assertIn("acma:9:1139133259", callbacks)
        self.assertNotIn("acma:b:1139133259", callbacks)

    def test_admin_targets_are_protected_from_mutating_buttons(self) -> None:
        runtime = _runtime(
            permissions={"subscriptions.manage", "users.block"}
        )
        snapshot = management._client_snapshot(runtime, 1139133259)
        self.assertIsNotNone(snapshot)
        snapshot["is_admin"] = True

        markup = management._actions_markup(
            runtime,
            actor_id=700001,
            snapshot=snapshot,
            lang="ru",
        )
        callbacks = {
            button.callback_data
            for row in markup.inline_keyboard
            for button in row
        }

        self.assertEqual(callbacks, {"acmr:1139133259", "acms"})

    def test_confirmation_callback_stays_below_telegram_limit(self) -> None:
        markup = management._confirmation_markup(
            "d",
            99999999999999999999,
            "A" * 32,
            lang="ru",
        )
        callback_data = markup.inline_keyboard[0][0].callback_data

        self.assertLessEqual(len(callback_data), 64)

    def test_old_admin_analytics_handlers_are_not_registered(self) -> None:
        source = inspect.getsource(
            business_dynamics_runtime.register_business_dynamics_runtime
        )

        self.assertNotIn("client_dynamics", source)
        self.assertNotIn("Аналитика клиентов", source)
        self.assertNotIn("bdcl:", source)
        self.assertNotIn('startswith("bdc:")', source)


if __name__ == "__main__":
    unittest.main()
