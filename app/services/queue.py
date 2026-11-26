from __future__ import annotations

from datetime import datetime, timedelta

from sqlalchemy.orm import Session

from app.delays import jittered_retry_at
from app.models import FetchTask
from app.settings import settings

PRIORITY_RETRY = 90
PRIORITY_MANUAL = 100
PRIORITY_REGULAR = 40

def enqueue(
    session: Session,
    task_type: str,
    entity_key: str,
    payload: dict | None = None,
    priority: int = PRIORITY_REGULAR,
    run_at: datetime | None = None,
    replace_pending: bool = True,
) -> FetchTask:
    # ИСПРАВЛЕНИЕ: используем .first() вместо .one_or_none()
    # Это предотвращает краш при наличии дубликатов в БД
    existing = (
        session.query(FetchTask)
        .filter(
            FetchTask.task_type == task_type,
            FetchTask.entity_key == entity_key,
            FetchTask.status.in_(["pending", "retry"]),
        )
        .first()  # <--- БЫЛО .one_or_none(), СТАЛО .first()
    )
    
    if existing:
        if replace_pending:
            existing.priority = max(existing.priority, priority)
            existing.payload = payload or existing.payload
            if run_at:
                existing.next_run_at = run_at
            existing.status = "pending"
        return existing
        
    task = FetchTask(
        task_type=task_type,
        entity_key=entity_key,
        payload=payload or {},
        priority=priority,
        status="pending",
        next_run_at=run_at or datetime.now(),
    )
    session.add(task)
    session.flush()
    return task

def claim_next(session: Session) -> FetchTask | None:
    now = datetime.now()
    q = (
        session.query(FetchTask)
        .filter(FetchTask.status.in_(["pending", "retry"]), FetchTask.next_run_at <= now)
        .order_by(FetchTask.priority.desc(), FetchTask.next_run_at.asc())
    )
    try:
        task = q.with_for_update(skip_locked=True).first()
    except Exception:
        task = q.first()
    if not task:
        return None
    task.status = "running"
    task.locked_at = now
    task.attempts += 1
    session.flush()
    return task


def mark_done(session: Session, task: FetchTask) -> None:
    task.status = "done"
    task.last_error = None
    task.updated_at = datetime.now()


def mark_retry(session: Session, task: FetchTask, error: str, high_priority: bool = False) -> None:
    task.status = "retry"
    task.last_error = error[:2000]
    task.next_run_at = jittered_retry_at()
    if high_priority:
        task.priority = max(task.priority, PRIORITY_RETRY)
    task.updated_at = datetime.now()


def stale_cutoff() -> datetime:
    return datetime.now() - timedelta(hours=settings.stale_after_hours)
