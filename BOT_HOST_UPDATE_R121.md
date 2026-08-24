# BotHost update: R121 FSM entrypoint hotfix

Release: `2026.08.24-r121-fsm-entrypoint-hotfix`

## Root cause

R120 installed the global FSM navigation middleware only from `run_bot.py`.
BotHost can override the container command and start `main.py` directly, so the
middleware was skipped and the Shop ID state consumed ordinary menu buttons.

## Fix

- both `python main.py` and `python run_bot.py` install the same middleware;
- installation is idempotent and cannot register duplicate middleware layers;
- `☰ Yana`, `⚙️ Sozlamalar` and API-update buttons escape the Shop ID state;
- common typed aliases from the production screenshot are canonicalized before
  normal menu routing (`≡ Yana`, `Настройки`, `Обновить api`);
- numeric Shop IDs and unrelated input remain strict FSM input.

## BotHost

1. Pull the current `main` branch and restart the service.
2. Confirm the startup marker:
   `FSM_NAVIGATION_RUNTIME_LOADED: entrypoint_agnostic=True`
3. Reproduce the connection flow and press `☰ Yana` while Shop ID is requested.
   The bot must open the More menu instead of showing a numeric Shop ID error.
