from __future__ import annotations

import re
from datetime import date, datetime


def parse_price(price_text: str | None) -> float:
    if not price_text:
        return 0.0
    cleaned = re.sub(r"[₽\s]", "", price_text)
    cleaned = cleaned.replace(",", ".").replace(chr(160), "")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def parse_date(date_text: str | None) -> date | None:
    if not date_text:
        return None
    try:
        return datetime.strptime(date_text.strip(), "%d.%m.%Y").date()
    except ValueError:
        return None
