from __future__ import annotations

import asyncio
import hashlib
import heapq
import itertools
import time
from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass, field
from typing import Any

_REQUEST_PRIORITY: ContextVar[int | None] = ContextVar(
    "uzum_request_priority", default=None
)


@contextmanager
def request_priority_scope(priority: int) -> Iterator[None]:
    """Keep an explicit priority across awaits and child tasks, not other users."""
    token = _REQUEST_PRIORITY.set(int(priority))
    try:
        yield
    finally:
        _REQUEST_PRIORITY.reset(token)


@dataclass
class _TokenGate:
    min_interval: float
    queue: list[tuple[int, int, asyncio.Future[None]]] = field(default_factory=list)
    condition: asyncio.Condition = field(default_factory=asyncio.Condition)
    last_release: float = 0.0
    cooldown_until: float = 0.0
    reduced_interval: float = 0.0
    reduced_until: float = 0.0
    pump: asyncio.Task[Any] | None = None


class PriorityRequestScheduler:
    """Fair per-token throttling with foreground request priority."""

    def __init__(self, *, min_interval: float, max_concurrent: int = 8) -> None:
        self.min_interval = max(0.0, float(min_interval))
        self._gates: dict[tuple[int, str], _TokenGate] = {}
        self._sequence = itertools.count()
        self._semaphores: dict[int, asyncio.Semaphore] = {}
        self.max_concurrent = max(1, int(max_concurrent))

    @staticmethod
    def token_key(token: str) -> str:
        return hashlib.sha256(str(token or "").encode("utf-8")).hexdigest()

    def _loop_key(self) -> int:
        return id(asyncio.get_running_loop())

    def _gate(self, token_key: str) -> _TokenGate:
        key = (self._loop_key(), str(token_key))
        gate = self._gates.get(key)
        if gate is None:
            gate = _TokenGate(min_interval=self.min_interval)
            self._gates[key] = gate
        return gate

    def semaphore(self) -> asyncio.Semaphore:
        key = self._loop_key()
        value = self._semaphores.get(key)
        if value is None:
            value = asyncio.Semaphore(self.max_concurrent)
            self._semaphores[key] = value
        return value

    async def wait(self, token_key: str, *, priority: int) -> None:
        gate = self._gate(token_key)
        loop = asyncio.get_running_loop()
        future: asyncio.Future[None] = loop.create_future()
        async with gate.condition:
            heapq.heappush(
                gate.queue,
                (int(priority), next(self._sequence), future),
            )
            if gate.pump is None or gate.pump.done():
                gate.pump = asyncio.create_task(
                    self._pump(gate),
                    name=f"uzum-rate:{str(token_key)[:8]}",
                )
            gate.condition.notify_all()
        await future

    async def _pump(self, gate: _TokenGate) -> None:
        while True:
            async with gate.condition:
                if not gate.queue:
                    return
            now = time.monotonic()
            interval = max(
                gate.min_interval,
                gate.reduced_interval if now < gate.reduced_until else 0.0,
            )
            delay = max(
                0.0,
                gate.cooldown_until - now,
                interval - (now - gate.last_release),
            )
            if delay:
                await asyncio.sleep(delay)
                # A foreground request or a longer Retry-After cooldown may
                # have arrived while waiting. Re-evaluate the heap first.
                continue
            async with gate.condition:
                if not gate.queue:
                    return
                _, _, future = heapq.heappop(gate.queue)
            gate.last_release = time.monotonic()
            if not future.done():
                future.set_result(None)

    def cooldown(
        self,
        token_key: str,
        seconds: float,
        *,
        reduce_rate: bool = False,
    ) -> None:
        gate = self._gate(token_key)
        now = time.monotonic()
        gate.cooldown_until = max(
            gate.cooldown_until,
            now + max(0.0, float(seconds)),
        )
        if reduce_rate:
            previous = (
                gate.reduced_interval if now < gate.reduced_until else gate.min_interval
            )
            # A pause alone immediately resumes the rate Uzum just rejected.
            # Reduce pressure for five minutes after the cooldown; further
            # 429s slow this token to at most one request per five seconds.
            # An operator's already slower base rate must never be increased.
            gate.reduced_interval = max(
                gate.min_interval,
                min(5.0, max(1.0, previous * 2)),
            )
            gate.reduced_until = max(gate.reduced_until, gate.cooldown_until + 300.0)

    def cooldown_remaining(self, token_key: str) -> float:
        """Inspect a shared pause without waiting or extending its deadline."""
        return max(0.0, self._gate(token_key).cooldown_until - time.monotonic())

    def queue_depth(self) -> int:
        loop_key = self._loop_key()
        return sum(
            len(gate.queue)
            for (owner_loop, _), gate in self._gates.items()
            if owner_loop == loop_key
        )


def request_priority(path: str) -> int:
    """0=user action, 10=notification, 20=watcher, 30=deep reconciliation."""

    explicit = _REQUEST_PRIORITY.get()
    if explicit is not None:
        return explicit
    task = asyncio.current_task()
    name = task.get_name().lower() if task else ""
    endpoint = str(path or "").lower()
    if any(value in name for value in ("deep", "reconciliation", "report")):
        return 30
    if "supervisor:" in name or any(
        value in name
        for value in (
            "watch",
            "reminder",
            "lifecycle",
            "scheduled",
        )
    ):
        return 20
    if any(value in endpoint for value in ("/v1/shops", "/v2/fbs/orders/count")):
        return 0
    return 5
