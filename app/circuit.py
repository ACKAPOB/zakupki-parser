from __future__ import annotations

import logging
import random
import time
from datetime import datetime, timedelta

from app.settings import settings

logger = logging.getLogger(__name__)


class CircuitBreaker:
    """
    Если подряд N ошибок — пауза на M минут.
    После паузы — сброс счётчика, пробуем снова.
    """

    def __init__(self) -> None:
        self.errors = 0
        self.opened_until: datetime | None = None

    def record_success(self) -> None:
        if self.errors:
            logger.info("Circuit: успех, счётчик ошибок сброшен (%s -> 0)", self.errors)
        self.errors = 0
        self.opened_until = None

    def record_error(self) -> None:
        self.errors += 1
        threshold = settings.circuit_errors
        if self.errors >= threshold and not self.is_open():
            pause_sec = random.uniform(settings.circuit_pause_min, settings.circuit_pause_max)
            self.opened_until = datetime.now() + timedelta(seconds=pause_sec)
            logger.warning(
                "Circuit OPEN: %s ошибок подряд, пауза %.0f сек (до %s)",
                self.errors,
                pause_sec,
                self.opened_until.strftime("%H:%M:%S"),
            )

    def is_open(self) -> bool:
        if self.opened_until is None:
            return False
        if datetime.now() >= self.opened_until:
            logger.info("Circuit CLOSE: пауза закончилась, пробуем снова")
            self.opened_until = None
            self.errors = 0
            return False
        return True

    def wait_if_open(self) -> None:
        """Блокирующий сон, пока circuit открыт."""
        while self.is_open():
            remaining = (self.opened_until - datetime.now()).total_seconds()
            if remaining <= 0:
                break
            sleep_for = min(remaining, 60)
            logger.info("Circuit open, сплю %.0f сек (осталось ~%.0f сек)", sleep_for, remaining)
            time.sleep(sleep_for)


breaker = CircuitBreaker()
