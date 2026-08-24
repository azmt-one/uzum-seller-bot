# BotHost update: R122 stale access notice hotfix

Release: `2026.08.24-r122-stale-access-notice-hotfix`

## Root cause

A background watcher could retain the previous API key in memory while a
seller was saving a replacement. If the old request returned HTTP 403, its
durable warning could be delivered after the new key had already been verified.
The client then saw contradictory messages: seven shops connected, followed by
one of those shops being reported unavailable.

## Fix

- access-warning recipients are resolved only from the current encrypted key
  stored in the database, never from a stale in-memory watcher group;
- saving a verified replacement key cancels queued warnings belonging to the
  previous key;
- the outbox validates the incident against the user's current key immediately
  before Telegram delivery and suppresses stale or already-resolved notices;
- shared API keys remain isolated correctly: users who still use the old key
  continue to receive a genuine warning, while a user who replaced it does not.

## BotHost

1. Pull the current `main` branch and restart the service.
2. Confirm the startup marker:
   `ACCESS_NOTICE_R122_LOADED: current_token_guard=True`
3. Updating an API key while watchers are active must no longer produce an old
   `shop unavailable` warning after the successful connection message.
