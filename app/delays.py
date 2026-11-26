from __future__ import annotations

import random
import time
from datetime import datetime, timedelta

from app.settings import settings


def human_pause(min_s: float | None = None, max_s: float | None = None) -> None:
    lo = settings.delay_min if min_s is None else min_s
    hi = settings.delay_max if max_s is None else max_s
    if hi < lo:
        hi = lo
    time.sleep(random.uniform(lo, hi))


def jittered_retry_at(base: datetime | None = None) -> datetime:
    now = base or datetime.now()
    jitter = random.randint(0, max(0, settings.retry_jitter_seconds))
    return now + timedelta(seconds=settings.retry_interval_seconds + jitter)


def circuit_pause() -> float:
    return random.uniform(settings.circuit_pause_min, settings.circuit_pause_max)
