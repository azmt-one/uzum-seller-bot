from __future__ import annotations

import asyncio
from datetime import datetime, timezone
from urllib.parse import parse_qs, urlsplit

from app.finance_expense_probe import probe_finance_expenses, render_finance_expenses


class FakeCabinet:
    def __init__(self) -> None:
        self.paths: list[str] = []

    async def request(self, method: str, path: str, **_kwargs):
        assert method == "GET"
        self.paths.append(path)
        assert "/seller/fbs/" not in path
        assert "/seller/dbs/" not in path
        parsed = urlsplit(path)
        assert parsed.path == "/seller/finance/expenses"
        query = parse_qs(parsed.query)
        assert query.get("shopIds") == ["41000"]
        if query.get("page") != ["0"]:
            return {"payload": {"payments": []}}
        return {
            "payload": {
                "payments": [
                    {
                        "scheme": "FBO",
                        "name": "Компенсация за недостачу товара SECRET-SKU",
                        "source": "WAREHOUSE",
                        "code": "MISSING_COMPENSATION",
                        "type": "COMPENSATION",
                        "status": "COMPLETED",
                        "externalId": "secret-external-id",
                    },
                    {
                        "scheme": "FBS",
                        "name": "Недостача FBS",
                        "source": "FBS",
                        "code": "LOSS",
                        "type": "WRITE_OFF",
                    },
                    {
                        "name": "Возмещение за потерянный товар UNKNOWN-SKU",
                        "source": "WAREHOUSE",
                        "code": "REIMBURSEMENT",
                        "type": "PAYMENT",
                    },
                    {
                        "scheme": "FBO",
                        "name": "Обычная логистика",
                        "source": "LOGISTICS",
                        "code": "DELIVERY",
                        "type": "SERVICE",
                    },
                ]
            }
        }


def test_r106_expenses_are_fbo_safe_and_redacted(monkeypatch):
    cabinet = FakeCabinet()

    class FrozenDateTime(datetime):
        @classmethod
        def now(cls, tz=None):
            value = cls(2026, 8, 22, 7, 0, tzinfo=timezone.utc)
            return value if tz is None else value.astimezone(tz)

    import app.finance_expense_probe as module

    monkeypatch.setattr(module, "datetime", FrozenDateTime)
    result = asyncio.run(probe_finance_expenses(cabinet, 41000, lookback_days=1))

    assert result["total_rows"] == 4
    assert result["explicit_fbo_rows"] == 2
    assert result["unknown_scheme_rows"] == 1
    assert result["ignored_non_fbo_rows"] == 1
    assert result["category_counts_fbo"]["LOSS_SHORTAGE"] == 1
    assert result["category_counts_fbo"]["COMPENSATION"] == 1
    assert result["category_counts_unknown"]["LOSS_SHORTAGE"] == 1
    assert result["category_counts_unknown"]["COMPENSATION"] == 1
    assert result["fbs_dbs_order_requests"] == 0
    assert result["confirmed_losses"] == 0
    assert result["client_state_changed"] is False

    rendered = render_finance_expenses(result)
    assert "SECRET-SKU" not in rendered
    assert "UNKNOWN-SKU" not in rendered
    assert "secret-external-id" not in rendered
    assert "MISSING_COMPENSATION" in rendered
    assert "WAREHOUSE" in rendered


def test_r106_unknown_scheme_is_not_promoted_to_fbo(monkeypatch):
    class UnknownOnlyCabinet:
        async def request(self, method: str, path: str, **_kwargs):
            return {
                "payload": {
                    "payments": [
                        {
                            "name": "Недостача товара",
                            "source": "WAREHOUSE",
                            "code": "SHORTAGE",
                            "type": "COMPENSATION",
                        }
                    ]
                }
            }

    class FrozenDateTime(datetime):
        @classmethod
        def now(cls, tz=None):
            value = cls(2026, 8, 22, 7, 0, tzinfo=timezone.utc)
            return value if tz is None else value.astimezone(tz)

    import app.finance_expense_probe as module

    monkeypatch.setattr(module, "datetime", FrozenDateTime)
    result = asyncio.run(probe_finance_expenses(UnknownOnlyCabinet(), 41000, lookback_days=1))
    assert result["explicit_fbo_rows"] == 0
    assert result["unknown_scheme_rows"] == 1
    assert result["category_counts_fbo"] == {}
    assert result["category_counts_unknown"]["LOSS_SHORTAGE"] == 1
