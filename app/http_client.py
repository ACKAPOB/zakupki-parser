from __future__ import annotations

import logging
import random
import time
from typing import Any

import requests
import urllib3

from app.delays import human_pause
from app.settings import settings

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger(__name__)

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:130.0) Gecko/20100101 Firefox/130.0",
]

HEADERS = {
    "user-agent": USER_AGENTS[0],
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
    "Accept-Language": "ru-RU,ru;q=0.8,en-US;q=0.5,en;q=0.3",
}


class HttpError(Exception):
    def __init__(self, message: str, status: int | None = None):
        super().__init__(message)
        self.status = status


class CircuitBreaker:
    def __init__(self) -> None:
        self.errors = 0
        self.paused_until = 0.0

    def before_request(self) -> None:
        now = time.time()
        if now < self.paused_until:
            wait = self.paused_until - now
            logger.warning("Пауза защиты сайта: ждём %.0f с", wait)
            time.sleep(wait)

    def success(self) -> None:
        self.errors = 0

    def fail(self, waf: bool = False) -> None:
        self.errors += 1
        if waf:
            logger.warning("Шлюз ЕИС/WAF: пауза %s с", settings.waf_cooldown_seconds)
            time.sleep(settings.waf_cooldown_seconds)
        if self.errors >= settings.circuit_errors:
            from app.delays import circuit_pause

            pause = circuit_pause()
            logger.error("Слишком много ошибок подряд, пауза %.0f с", pause)
            self.paused_until = time.time() + pause
            self.errors = 0


breaker = CircuitBreaker()


def safe_get(url: str, params: dict | None = None, retries: int | None = None) -> requests.Response:
    retries = settings.max_retries if retries is None else retries
    last_error: Exception | None = None
    last_status: int | None = None
    for attempt in range(1, retries + 1):
        breaker.before_request()
        if attempt > 1:
            logger.info("Повтор %s/%s: %s", attempt, retries, url[:80])
            time.sleep(settings.delay_retry)
        else:
            human_pause()
        headers = HEADERS.copy()
        headers["User-Agent"] = random.choice(USER_AGENTS)
        try:
            kwargs: dict[str, Any] = {
                "headers": headers,
                "params": params,
                "timeout": settings.request_timeout,
                "verify": settings.ssl_verify,
            }
            if settings.ca_bundle:
                kwargs["verify"] = settings.ca_bundle
            response = requests.get(url, **kwargs)
            last_status = response.status_code
            if response.status_code == 200 and response.text and "captcha" not in response.text.lower()[:2000]:
                breaker.success()
                return response
            waf = response.status_code in (403, 429, 503, 502, 504) or "доступ ограничен" in response.text.lower()
            logger.warning("HTTP %s для %s", response.status_code, url[:80])
            breaker.fail(waf=waf)
            last_error = HttpError(f"HTTP {response.status_code}", response.status_code)
        except Exception as exc:
            last_error = exc
            logger.warning("Ошибка запроса: %s", exc)
            breaker.fail(waf=True)
    raise HttpError(str(last_error) if last_error else "request failed", last_status)
