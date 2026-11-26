from __future__ import annotations

import logging

from sqlalchemy.orm import Session

from app.models import Organization
from app.settings import settings

logger = logging.getLogger(__name__)


def load_inn_file() -> list[tuple[str, str]]:
    items: list[tuple[str, str]] = []
    path = settings.inn_list_file
    if not path.exists():
        return items
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = line.split("|", 1)
        inn = parts[0].strip()
        name = parts[1].strip() if len(parts) > 1 else inn
        if inn.isdigit() and len(inn) in (10, 12):
            items.append((inn, name))
    return items


def seed_organizations(session: Session) -> int:
    count = 0
    for inn, name in load_inn_file():
        org = session.query(Organization).filter_by(inn=inn).one_or_none()
        if org:
            org.name = name
            org.is_active = True
        else:
            session.add(Organization(inn=inn, name=name, is_active=True))
            count += 1
    session.flush()
    logger.info("Организаций в файле: %s, новых: %s", len(load_inn_file()), count)
    return count
