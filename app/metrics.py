from __future__ import annotations

import math
import re
import time
from collections import Counter, deque
from dataclasses import dataclass
from typing import Any


_PATH_ID = re.compile(r"/(?:\d{3,}|[0-9a-f]{16,})(?=/|$)", re.IGNORECASE)


@dataclass(frozen=True)
class ApiSample:
    endpoint: str
    status: int
    duration_ms: float
    queue_wait_ms: float
    priority: int
    observed_at: float


class ApiMetrics:
    """Bounded, secret-free operational samples for live diagnostics."""

    def __init__(self, max_samples: int = 20_000) -> None:
        self._samples: deque[ApiSample] = deque(
            maxlen=max(100, int(max_samples))
        )

    @staticmethod
    def endpoint(path: str) -> str:
        clean = str(path or "").split("?", 1)[0][:200]
        return _PATH_ID.sub("/:id", clean)

    def record(
        self,
        *,
        path: str,
        status: int,
        duration_ms: float,
        queue_wait_ms: float = 0.0,
        priority: int,
    ) -> None:
        self._samples.append(
            ApiSample(
                endpoint=self.endpoint(path),
                status=max(0, int(status)),
                duration_ms=max(0.0, float(duration_ms)),
                queue_wait_ms=max(0.0, float(queue_wait_ms)),
                priority=int(priority),
                observed_at=time.time(),
            )
        )

    def snapshot(self, *, window_seconds: int = 3600) -> dict[str, Any]:
        cutoff = time.time() - max(60, int(window_seconds))
        rows = [row for row in self._samples if row.observed_at >= cutoff]
        durations = sorted(row.duration_ms for row in rows)
        waits = sorted(row.queue_wait_ms for row in rows)
        if durations:
            index = max(0, math.ceil(len(durations) * 0.95) - 1)
            p95 = durations[index]
        else:
            p95 = 0.0
        if waits:
            p50_wait = waits[max(0, math.ceil(len(waits) * 0.50) - 1)]
            p95_wait = waits[max(0, math.ceil(len(waits) * 0.95) - 1)]
        else:
            p50_wait = 0.0
            p95_wait = 0.0
        endpoint_errors: Counter[str] = Counter(
            row.endpoint for row in rows if row.status >= 400 or row.status == 0
        )
        statuses: Counter[int] = Counter(row.status for row in rows)
        return {
            "count": len(rows),
            "p95_ms": round(p95, 1),
            "queue_wait_p50_ms": round(p50_wait, 1),
            "queue_wait_p95_ms": round(p95_wait, 1),
            "error_count": sum(endpoint_errors.values()),
            "statuses": dict(statuses),
            "errors_by_endpoint": endpoint_errors.most_common(10),
        }
