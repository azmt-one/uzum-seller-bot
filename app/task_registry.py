from __future__ import annotations

import asyncio
import logging
from collections.abc import Coroutine
from typing import Any

LOGGER = logging.getLogger(__name__)


class AsyncTaskRegistry:
    """Retain fire-and-forget tasks and make their failures observable.

    asyncio keeps only weak references to tasks.  A registry prevents callback
    tasks from disappearing early, consumes/logs exceptions, and provides a
    bounded shutdown so BotHost restarts do not leave important writes or
    alerts orphaned indefinitely.
    """

    def __init__(self, name: str) -> None:
        self.name = str(name)
        self._tasks: set[asyncio.Task[Any]] = set()
        self._closing = False

    def track(self, task: asyncio.Task[Any]) -> asyncio.Task[Any]:
        if self._closing:
            task.cancel()
            return task
        self._tasks.add(task)
        task.add_done_callback(self._on_done)
        return task

    def create(
        self,
        coroutine: Coroutine[Any, Any, Any],
        *,
        name: str | None = None,
    ) -> asyncio.Task[Any]:
        return self.track(asyncio.create_task(coroutine, name=name))

    def _on_done(self, task: asyncio.Task[Any]) -> None:
        self._tasks.discard(task)
        if task.cancelled():
            return
        try:
            task.result()
        except Exception:
            LOGGER.exception(
                "Background callback task failed registry=%s task=%s",
                self.name,
                task.get_name(),
            )

    async def shutdown(self, timeout: float = 10.0) -> None:
        self._closing = True
        tasks = tuple(self._tasks)
        if not tasks:
            return
        _, pending = await asyncio.wait(
            tasks,
            timeout=max(0.0, float(timeout)),
        )
        if not pending:
            return
        for task in pending:
            task.cancel()
        await asyncio.gather(*pending, return_exceptions=True)
        LOGGER.warning(
            "Cancelled pending callback tasks registry=%s count=%s",
            self.name,
            len(pending),
        )


worker_callback_tasks = AsyncTaskRegistry("worker-callback")
