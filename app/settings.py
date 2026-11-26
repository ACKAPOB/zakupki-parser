from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = Path(os.environ.get("ZAKUPKI_CONFIG", ROOT / "config.yaml"))


def _deep_get(data: dict, *keys: str, default: Any = None) -> Any:
    cur: Any = data
    for key in keys:
        if not isinstance(cur, dict) or key not in cur:
            return default
        cur = cur[key]
    return cur


class Settings:
    def __init__(self, data: dict | None = None):
        self.raw = data or {}
        w = self.raw.get("worker") or {}
        db = self.raw.get("database") or {}
        web = self.raw.get("web") or {}
        export = self.raw.get("export") or {}
        email = self.raw.get("email") or {}
        ssl = self.raw.get("ssl") or {}

        self.database_url = db.get(
            "url",
            os.environ.get(
                "DATABASE_URL",
                "mysql+pymysql://zakupki:zakupki@127.0.0.1:3306/zakupki?charset=utf8mb4",
            ),
        )
        self.echo_sql = bool(db.get("echo", False))

        self.web_host = web.get("host", "0.0.0.0")
        self.web_port = int(web.get("port", 8080))

        self.delay_min = float(w.get("delay_min", 1.0))
        self.delay_max = float(w.get("delay_max", 2.5))
        self.delay_between_inn = float(w.get("delay_between_inn", 5))
        self.delay_between_purchases = float(w.get("delay_between_purchases", 1.5))
        self.delay_between_lots = float(w.get("delay_between_lots", 1.2))
        self.delay_between_plans = float(w.get("delay_between_plans", 3))
        self.delay_between_pages = float(w.get("delay_between_pages", 2))
        self.delay_after_position = float(w.get("delay_after_position", 1.5))
        self.delay_retry = float(w.get("delay_retry", 5))
        self.max_retries = int(w.get("max_retries", 3))
        self.request_timeout = int(w.get("request_timeout", 30))
        self.page_load_timeout = int(w.get("page_load_timeout", 45000))
        self.waf_cooldown_seconds = int(w.get("waf_cooldown_seconds", 60))
        self.circuit_errors = int(w.get("circuit_errors", 8))
        self.circuit_pause_min = int(w.get("circuit_pause_min", 300))
        self.circuit_pause_max = int(w.get("circuit_pause_max", 900))
        self.stale_after_hours = int(w.get("stale_after_hours", 48))
        self.retry_interval_seconds = int(w.get("retry_interval_seconds", 3600))
        self.retry_jitter_seconds = int(w.get("retry_jitter_seconds", 180))
        self.idle_sleep_seconds = int(w.get("idle_sleep_seconds", 20))
        self.browser_recycle_every = int(w.get("browser_recycle_every", 25))
        self.headless = bool(w.get("headless", True))
        self.default_year = int(w.get("default_year", 2026))
        self.page_size = int(w.get("page_size", 50))
        self.max_pages = int(w.get("max_pages", 50))
        self.max_search_pages_plans = int(w.get("max_search_pages_plans", 5))
        self.max_pagination_pages = int(w.get("max_pagination_pages", 50))
        self.collect_lots = bool(w.get("collect_lots", True))
        self.collect_plan_details = bool(w.get("collect_plan_details", True))

        self.output_dir = Path(export.get("output_dir", "output"))
        if not self.output_dir.is_absolute():
            self.output_dir = ROOT / self.output_dir
        self.export_hour = int(export.get("daily_hour", 2))
        self.export_minute = int(export.get("daily_minute", 15))
        self.export_format = str(export.get("format", "xlsx"))
        self.email_enabled = bool(export.get("email_enabled", False))

        self.smtp_server = email.get("smtp_server", "")
        self.smtp_port = int(email.get("smtp_port", 465))
        self.sender_email = email.get("sender_email", "")
        self.sender_password = email.get("sender_password", "")
        self.recipient_email = email.get("recipient_email", "")

        self.ssl_verify = bool(ssl.get("verify", False))
        self.ca_bundle = ssl.get("ca_bundle") or None

        self.inn_list_file = ROOT / "inn_list.txt"
        self.base_url = "https://zakupki.gov.ru"
        self.search_purchases_url = f"{self.base_url}/epz/order/extendedsearch/results.html"
        self.search_plans_url = f"{self.base_url}/epz/orderplan/search/results.html"


def load_settings(path: Path | None = None) -> Settings:
    cfg_path = path or CONFIG_PATH
    data: dict = {}
    if cfg_path.exists():
        with open(cfg_path, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
    return Settings(data)


settings = load_settings()
