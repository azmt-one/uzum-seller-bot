"""R131: live shop membership, safe errors, and two independent access checks."""

from __future__ import annotations

import asyncio
import os
import sys
import tempfile
import unittest
from contextlib import ExitStack, contextmanager
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "qa" / "stubs"))
sys.path.insert(1, str(ROOT))
_TEMP = tempfile.TemporaryDirectory()
os.environ.setdefault(
    "TELEGRAM_BOT_TOKEN", "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi"
)
os.environ.setdefault("ENCRYPTION_KEY", "qa-connection-only")
os.environ.setdefault("DB_PATH", str(Path(_TEMP.name) / "connection.db"))
os.environ.setdefault("FBO_BOOKING_LIVE_ENABLED", "0")

import httpx

import main
from app.connection_verification import (
    OpenApiShopVerificationError,
    log_shop_verification_failure,
    shop_verification_error_text,
    verify_openapi_shop_membership,
)
from uzum_client import UzumApiError, UzumNetworkUnavailableError


def client_with(payload):
    return SimpleNamespace(
        get_shops=AsyncMock(return_value=payload),
        get_products=AsyncMock(
            side_effect=UzumApiError(422, "test product validation")
        ),
        get_finance_orders=AsyncMock(
            side_effect=UzumApiError(403, "test finance permission")
        ),
    )


class MembershipTests(unittest.IsolatedAsyncioTestCase):
    async def test_live_membership_works_for_all_four_shops_without_products_or_finance(
        self,
    ):
        ids = (123197, 123519, 124675, 125323)
        client = client_with({"payload": [{"id": value} for value in ids]})
        for shop_id in ids:
            await verify_openapi_shop_membership(client, shop_id)
        self.assertEqual(client.get_shops.await_count, 4)
        client.get_products.assert_not_called()
        client.get_finance_orders.assert_not_called()

    async def test_supported_envelopes_and_integer_string_ids(self):
        payloads = [
            [{"id": 123519}],
            {"payload": [{"shopId": "123519"}]},
            {"data": {"content": [{"shop_id": " 123519 "}]}},
            {"items": [{"storeId": 123519}], "totalElements": 1},
            {"payload": [{"id": 123519, "shopId": "123519"}]},
        ]
        for payload in payloads:
            with self.subTest(payload=payload):
                await verify_openapi_shop_membership(client_with(payload), 123519)

    async def test_only_complete_successful_list_proves_absence(self):
        for payload in ([], {"payload": []}, {"payload": [{"id": 123197}]}):
            with self.subTest(payload=payload):
                with self.assertRaises(OpenApiShopVerificationError) as caught:
                    await verify_openapi_shop_membership(client_with(payload), 123519)
                self.assertEqual(caught.exception.reason, "shop_not_in_personal_api")

    async def test_invalid_payloads_fail_closed_without_claiming_shop_absent(self):
        payloads = (
            None,
            b"html",
            "html",
            {},
            {"message": "upstream error"},
            {"payload": None},
            {"payload": {}},
            {"payload": [None]},
            {"payload": [{"name": "no ID"}]},
            {"success": False, "payload": [{"id": 123519}]},
            {"error": "denied", "payload": []},
            {"payload": [{"id": 123519.5}]},
            {"payload": [{"id": True}]},
            {"payload": [{"id": 0}]},
            {"payload": [{"id": "not a number"}]},
            {"payload": [{"id": 123519, "shopId": 999}]},
            {"payload": [], "content": [{"id": 123519}]},
        )
        for payload in payloads:
            with self.subTest(payload=payload):
                with self.assertRaises(OpenApiShopVerificationError) as caught:
                    await verify_openapi_shop_membership(client_with(payload), 123519)
                self.assertEqual(caught.exception.reason, "invalid_shop_response")

    async def test_partial_lists_do_not_prove_absence(self):
        partials = (
            {"payload": [], "total": 4},
            {"payload": [], "page": {"totalElements": 4}},
            {"payload": [], "pagination": {"totalPages": 2}},
            {"payload": [], "pageable": {"pageNumber": 1}},
            {"payload": [], "last": False},
            {"payload": [], "hasNext": True},
        )
        for payload in partials:
            with self.subTest(payload=payload):
                with self.assertRaises(OpenApiShopVerificationError) as caught:
                    await verify_openapi_shop_membership(client_with(payload), 123519)
                self.assertEqual(caught.exception.reason, "incomplete_shop_response")
        # A positive match is sufficient even when more shops exist.
        await verify_openapi_shop_membership(
            client_with({"payload": [{"id": 123519}], "total": 4}),
            123519,
        )

    async def test_http_failures_keep_status_and_classification(self):
        cases = (
            (401, "personal_api_unauthorized"),
            (403, "personal_api_forbidden"),
            (429, "shop_check_rate_limited"),
            (500, "shop_check_unavailable"),
            (502, "shop_check_unavailable"),
            (503, "shop_check_unavailable"),
            (400, "shop_check_failed"),
            (404, "shop_check_failed"),
            (422, "shop_check_failed"),
        )
        for status, reason in cases:
            with self.subTest(status=status):
                client = client_with([])
                original = UzumApiError(status, "test failure")
                client.get_shops.side_effect = original
                with self.assertRaises(OpenApiShopVerificationError) as caught:
                    await verify_openapi_shop_membership(client, 123519)
                self.assertEqual(caught.exception.reason, reason)
                self.assertEqual(caught.exception.status, status)
                self.assertIs(caught.exception.__cause__, original)

    async def test_network_and_internal_failures_are_not_ownership_errors(self):
        cases = (
            (TimeoutError("timeout"), "shop_check_unavailable"),
            (httpx.ConnectError("offline"), "shop_check_unavailable"),
            (UzumNetworkUnavailableError("retry exhausted"), "shop_check_unavailable"),
            (RuntimeError("internal"), "shop_check_failed"),
        )
        for original, reason in cases:
            with self.subTest(error=type(original).__name__):
                client = client_with([])
                client.get_shops.side_effect = original
                with self.assertRaises(OpenApiShopVerificationError) as caught:
                    await verify_openapi_shop_membership(client, 123519)
                self.assertEqual(caught.exception.reason, reason)
                self.assertEqual(caught.exception.error_type, type(original).__name__)

    async def test_cancellation_is_not_swallowed(self):
        client = client_with([])
        client.get_shops.side_effect = asyncio.CancelledError()
        with self.assertRaises(asyncio.CancelledError):
            await verify_openapi_shop_membership(client, 123519)

    async def test_log_and_localized_messages_never_expose_upstream_secrets(self):
        secret = "synthetic-sensitive-test-value-do-not-log"
        client = client_with([])
        client.get_shops.side_effect = RuntimeError(secret)
        with self.assertRaises(OpenApiShopVerificationError) as caught:
            await verify_openapi_shop_membership(client, 123519)
        with self.assertLogs("app.connection_verification", level="WARNING") as logs:
            log_shop_verification_failure(
                caught.exception, 131001, 123519, stage="connect"
            )
        output = "\n".join(logs.output)
        self.assertIn("endpoint=/v1/shops", output)
        self.assertIn("user=131001 shop=123519", output)
        self.assertIn("error_type=RuntimeError", output)
        self.assertNotIn(secret, output)
        for lang in ("ru", "uz"):
            self.assertNotIn(
                secret, shop_verification_error_text(caught.exception, lang)
            )


@contextmanager
def connection_context(client, *, lang="ru", token="test-personal-api-token"):
    mocks = {}
    with ExitStack() as stack:
        values = {
            "STAFF_CONNECT_ENABLED": True,
            "FBO_SERVICE_PHONE": "+998000000000",
        }
        for name, value in values.items():
            stack.enter_context(patch.object(main, name, value))
        returns = {
            "upsert_from_message": 131001,
            "get_user_language": lang,
            "get_fbo_cabinet_client": object(),
            "subscription_access_level": "paid",
            "_saved_user_token": token,
            "UzumClient": client,
            "menu_for_message": None,
            "connection_choice_markup": None,
            "_upsert_connected_shop": None,
            "_clear_verified_uzum_access": None,
            "activate_demo_after_connection": {"status": "paid", "started": False},
            "set_shop_connection_mode": None,
            "save_staff_shop_status": None,
            "save_manager_connection_request": {"id": 13101},
            "update_manager_connection_request": True,
        }
        for name, value in returns.items():
            mocks[name] = stack.enter_context(
                patch.object(main, name, return_value=value)
            )
        for name in (
            "_cabinet_shop_visible",
            "answer_message",
            "notify_admins_connection_success",
        ):
            mocks[name] = stack.enter_context(
                patch.object(main, name, new_callable=AsyncMock)
            )
        mocks["_cabinet_shop_visible"].return_value = {
            "id": 123519,
            "title": "Test shop",
        }
        stack.enter_context(patch.object(main.db, "set_default_shop_id", create=True))
        stack.enter_context(patch.object(main.access_control, "audit"))
        mocks["finance"] = stack.enter_context(
            patch.object(main, "_load_finance_orders", new_callable=AsyncMock)
        )
        mocks["state"] = SimpleNamespace(clear=AsyncMock())
        mocks["message"] = SimpleNamespace(from_user=SimpleNamespace(id=131001))
        yield mocks


class ConnectionFlowTests(unittest.IsolatedAsyncioTestCase):
    async def test_success_requires_both_checks_and_finance_is_never_used(self):
        client = client_with({"payload": [{"id": 123197}, {"id": 123519}]})
        with connection_context(client) as mocks:
            await main.connect_shop_by_staff(mocks["message"], "123519", mocks["state"])
            self.assertEqual(client.get_shops.await_count, 2)
            self.assertEqual(mocks["_cabinet_shop_visible"].await_count, 2)
            mocks["set_shop_connection_mode"].assert_called_once_with(
                131001,
                123519,
                main.CONNECTION_MODE_MANAGER,
                verified_by=0,
            )
            mocks["state"].clear.assert_awaited_once()
            mocks["finance"].assert_not_called()
            client.get_products.assert_not_called()

    async def test_no_personal_key_cannot_use_manager_access_alone(self):
        client = client_with([{"id": 123519}])
        with connection_context(client, token=None) as mocks:
            await main.connect_shop_by_staff(mocks["message"], "123519", mocks["state"])
            client.get_shops.assert_not_called()
            mocks["_cabinet_shop_visible"].assert_not_called()
            mocks["set_shop_connection_mode"].assert_not_called()

    async def test_other_users_shop_is_blocked_even_when_manager_can_see_it(self):
        client = client_with([{"id": 123197}])
        with connection_context(client) as mocks:
            await main.connect_shop_by_staff(mocks["message"], "123519", mocks["state"])
            mocks["_cabinet_shop_visible"].assert_not_called()
            mocks["set_shop_connection_mode"].assert_not_called()
            mocks["save_staff_shop_status"].assert_called_with(
                131001,
                123519,
                "no_access",
                "shop_not_in_personal_api",
            )

    async def test_missing_manager_blocks_full_mode_after_personal_check(self):
        with connection_context(client_with([{"id": 123519}])) as mocks:
            mocks["_cabinet_shop_visible"].return_value = None
            await main.connect_shop_by_staff(mocks["message"], "123519", mocks["state"])
            mocks["set_shop_connection_mode"].assert_not_called()
            mocks["state"].clear.assert_not_called()

    async def test_initial_and_final_check_failures_keep_retry_state_and_safe_messages(
        self,
    ):
        for lang in ("ru", "uz"):
            for final_check in (False, True):
                for status in (401, 403, 429, 422, 503):
                    with self.subTest(lang=lang, final=final_check, status=status):
                        client = client_with([])
                        error = UzumApiError(status, "synthetic-upstream-secret")
                        client.get_shops.side_effect = (
                            [[{"id": 123519}], error] if final_check else error
                        )
                        with connection_context(client, lang=lang) as mocks:
                            with self.assertLogs(
                                "app.connection_verification", level="WARNING"
                            ) as logs:
                                await main.connect_shop_by_staff(
                                    mocks["message"], "123519", mocks["state"]
                                )
                            mocks["set_shop_connection_mode"].assert_not_called()
                            mocks["_upsert_connected_shop"].assert_not_called()
                            mocks["state"].clear.assert_not_called()
                            text = mocks["answer_message"].call_args.args[1]
                            self.assertNotIn("Этого Shop ID нет", text)
                            self.assertNotIn("ro‘yxatida yo‘q", text)
                            self.assertNotIn(
                                "synthetic-upstream-secret",
                                "\n".join(logs.output) + text,
                            )
                            self.assertEqual(
                                mocks["save_staff_shop_status"].call_args.args[2],
                                "verification_failed",
                            )

    async def test_live_recheck_uses_updated_key_and_rejects_removed_shop(self):
        old = client_with([{"id": 123519}])
        updated = client_with([{"id": 123197}])
        with connection_context(old) as mocks:
            mocks["_saved_user_token"].side_effect = [
                "old-test-key",
                "updated-test-key",
            ]
            mocks["UzumClient"].side_effect = [old, updated]
            await main.connect_shop_by_staff(mocks["message"], "123519", mocks["state"])
            self.assertEqual(
                mocks["UzumClient"].call_args_list[1].args[0], "updated-test-key"
            )
            mocks["set_shop_connection_mode"].assert_not_called()
            mocks["_upsert_connected_shop"].assert_not_called()
            mocks["state"].clear.assert_not_called()


if __name__ == "__main__":
    unittest.main()
