from __future__ import annotations

import asyncio
import unittest

from app.task_registry import AsyncTaskRegistry


class AsyncTaskRegistryTests(unittest.IsolatedAsyncioTestCase):
    async def test_completed_task_is_released(self) -> None:
        registry = AsyncTaskRegistry("qa")

        async def work() -> int:
            await asyncio.sleep(0)
            return 7

        task = registry.create(work(), name="qa-success")
        self.assertEqual(await task, 7)
        await asyncio.sleep(0)
        self.assertEqual(len(registry._tasks), 0)
        await registry.shutdown()

    async def test_shutdown_cancels_pending_task(self) -> None:
        registry = AsyncTaskRegistry("qa")
        started = asyncio.Event()

        async def work() -> None:
            started.set()
            await asyncio.sleep(60)

        task = registry.create(work(), name="qa-pending")
        await started.wait()
        await registry.shutdown(timeout=0.0)
        self.assertTrue(task.cancelled())
        self.assertEqual(len(registry._tasks), 0)

    async def test_track_after_shutdown_cancels_new_task(self) -> None:
        registry = AsyncTaskRegistry("qa")
        await registry.shutdown()

        async def work() -> None:
            await asyncio.sleep(0)

        task = asyncio.create_task(work(), name="qa-after-close")
        registry.track(task)
        await asyncio.gather(task, return_exceptions=True)
        self.assertTrue(task.cancelled())


if __name__ == "__main__":
    unittest.main()
