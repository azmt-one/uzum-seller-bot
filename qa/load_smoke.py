from __future__ import annotations

import asyncio
import statistics
import time
from concurrent.futures import ThreadPoolExecutor

from app.artifacts import artifact_path, private_artifact_workspace
from app.request_scheduler import PriorityRequestScheduler


async def scheduler_smoke(total: int = 500) -> tuple[float, float]:
    scheduler = PriorityRequestScheduler(
        min_interval=0,
        max_concurrent=32,
    )
    latencies: list[float] = []

    async def one(index: int) -> None:
        started = time.perf_counter()
        await scheduler.wait(
            f"token-{index % 8}",
            priority=index % 4,
        )
        latencies.append(time.perf_counter() - started)

    started = time.perf_counter()
    await asyncio.gather(*(one(index) for index in range(total)))
    elapsed = time.perf_counter() - started
    if scheduler.queue_depth() != 0:
        raise SystemExit("Scheduler queue did not drain")
    p95 = statistics.quantiles(latencies, n=20)[18]
    if elapsed > 3 or p95 > 1:
        raise SystemExit(
            f"Scheduler smoke exceeded budget: elapsed={elapsed:.3f}s "
            f"p95={p95:.3f}s"
        )
    return elapsed, p95


def artifact_smoke(total: int = 200) -> float:
    paths: list[str] = []

    def one(index: int) -> str:
        with private_artifact_workspace(
            telegram_id=10_000 + index,
            shop_id=20_000 + (index % 5),
            purpose="load",
        ) as workspace:
            path = artifact_path(workspace, "daily.xlsx")
            path.write_bytes(f"owner={index}".encode())
            if path.stat().st_mode & 0o777 != 0o600:
                raise RuntimeError("Artifact permissions are not private")
            return str(path)

    started = time.perf_counter()
    with ThreadPoolExecutor(max_workers=20) as executor:
        paths.extend(executor.map(one, range(total)))
    elapsed = time.perf_counter() - started
    if len(set(paths)) != total:
        raise SystemExit("Parallel artifact paths collided")
    if elapsed > 5:
        raise SystemExit(
            f"Artifact smoke exceeded budget: elapsed={elapsed:.3f}s"
        )
    return elapsed


def main() -> None:
    scheduler_elapsed, scheduler_p95 = asyncio.run(scheduler_smoke())
    artifact_elapsed = artifact_smoke()
    print(
        "load smoke ok: 500 scheduled requests "
        f"(p95={scheduler_p95 * 1000:.1f}ms, "
        f"elapsed={scheduler_elapsed:.3f}s), "
        f"200 isolated artifacts (elapsed={artifact_elapsed:.3f}s)"
    )


if __name__ == "__main__":
    main()
