"""Start/stop the production entrypoint in two separate processes, no network."""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PROBE = r'''
import asyncio
import json
import os
import socket
from pathlib import Path
from unittest.mock import AsyncMock, patch

def no_network(*args, **kwargs):
    raise AssertionError("startup probe attempted network")
socket.socket.connect = no_network
socket.create_connection = no_network
import main
from app.healthcheck import DEFAULT_REQUIRED_WORKERS, main as healthcheck

checkpoint = Path(os.environ["QA_CHECKPOINT"])
expected = json.loads(checkpoint.read_text()) if checkpoint.exists() else None
if expected is not None:
    assert main._saved_user_token(780001) == "qa-restart-personal-key"
    assert [row["shop_id"] for row in main.db.list_shops(780001)] == [880001, 880002]
    row = main.get_subscription_row(780001)
    assert row["trial_started_at"] == expected["trial_started_at"]
    assert row["trial_until"] == expected["trial_until"]
    with main.db.connect() as connection:
        assert connection.execute("SELECT COUNT(*) FROM notification_outbox WHERE event_key='qa-restart'").fetchone()[0] == 1

async def quiet_worker():
    await asyncio.Event().wait()

spawn = main._spawn_background_worker
def isolated_spawn(factory, name):
    # Keep the real supervisor and health persistence; replace external work.
    return spawn(quiet_worker, name)

async def polling(bot):
    await asyncio.sleep(0.02)
    await asyncio.gather(*(task for task in asyncio.all_tasks()
                           if task.get_name().startswith("worker-state:")))
    assert DEFAULT_REQUIRED_WORKERS <= set(main._BACKGROUND_SUPERVISOR.tasks)
    assert all(not task.done() for task in main._BACKGROUND_SUPERVISOR.tasks.values())
    with main.db.connect() as connection:
        states = [tuple(row) for row in connection.execute("SELECT worker_name, state FROM worker_health")]
    assert healthcheck() == 0, states

with patch.object(main, "_spawn_background_worker", isolated_spawn), \
     patch.object(main.bot, "get_my_name", new_callable=AsyncMock), \
     patch.object(main.bot, "set_my_name", new_callable=AsyncMock), \
     patch.object(main.bot, "delete_webhook", new_callable=AsyncMock), \
     patch.object(main.dp, "start_polling", side_effect=polling):
    asyncio.run(main.main())
assert not main._BACKGROUND_SUPERVISOR.tasks
assert not main.UzumClient._shared_clients
assert not main.UzumCabinetClient._shared_clients
if expected is None:
    main.db.upsert_user(780001, first_name="QA restart")
    main.db.save_connection(780001, main.cipher.encrypt("qa-restart-personal-key"),
                            [{"id": 880001, "title": "First"}, {"id": 880002, "title": "Second"}])
    main.set_trial_days(780001, 3)
    main._enqueue_system_message(780001, "qa-restart", "Restart fixture")
    row = main.get_subscription_row(780001)
    checkpoint.write_text(json.dumps({key: row[key] for key in ("trial_started_at", "trial_until")}))
with main.db.connect() as connection:
    assert connection.execute("PRAGMA integrity_check").fetchone()[0] == "ok"
print("real startup/reopen ok: supervisor, health, encrypted multishop connection, trial dates, outbox, shutdown")
'''


def main() -> None:
    with tempfile.TemporaryDirectory(prefix="sellerpro-reopen-") as directory:
        environment = {key: value for key, value in os.environ.items()
                       if key in {"PATH", "LANG", "LC_ALL", "SYSTEMROOT"}}
        environment.update({
            "PYTHONPATH": str(ROOT),
            "TELEGRAM_BOT_TOKEN": "123456789:ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghi",
            "ENCRYPTION_KEY": "MDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDAwMDA=",
            "DB_PATH": str(Path(directory) / "restart.db"),
            "QA_CHECKPOINT": str(Path(directory) / "expected.json"),
            "OWNER_IDS": "700001", "FBO_BOOKING_LIVE_ENABLED": "0",
            "REVIEW_AUTO_REPLY_ENABLED": "0",
        })
        for _ in range(2):
            subprocess.run([sys.executable, "-c", PROBE], cwd=ROOT, env=environment,
                           check=True, timeout=60)


if __name__ == "__main__":
    main()
