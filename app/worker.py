from __future__ import annotations

import logging
import signal
import time
from datetime import datetime, time as dtime, timedelta

from sqlalchemy import or_

from app.database import session_scope
from app.delays import human_pause
from app.models import AppState, FetchTask, Organization, Plan, PlanPosition, Purchase
from app.parsers.plans import BrowserSession
from app.services.export import export_all
from app.services.ingest import (
    collect_plan_positions,
    collect_plans_for_inn,
    collect_purchase_lots,
    collect_purchases_for_inn,
    collect_single_position,
)
from app.services.mail import send_export
from app.services.queue import PRIORITY_REGULAR, PRIORITY_RETRY, claim_next, enqueue, mark_done, mark_retry, stale_cutoff
from app.services.seed import seed_organizations
from app.settings import settings
from app.statuses import is_final_stage
from app.circuit import breaker

logger = logging.getLogger(__name__)
_STOP = False


def _handle_stop(signum, frame) -> None:  # noqa: ARG001
    global _STOP
    logger.info("Получен сигнал %s, завершаем после текущей задачи", signum)
    _STOP = True


def _get_state(session, key: str, default: str = "0") -> str:
    row = session.get(AppState, key)
    return row.value if row else default


def _set_state(session, key: str, value: str) -> None:
    row = session.get(AppState, key)
    if not row:
        row = AppState(key=key, value=value)
        session.add(row)
    else:
        row.value = value
        row.updated_at = datetime.now()


from datetime import time as dtime, timedelta


def _last_done_at(session, task_type: str, entity_key: str) -> datetime | None:
    """Когда последний раз задача этого типа для этого ключа УСПЕШНО завершилась."""
    row = (
        session.query(FetchTask)
        .filter(
            FetchTask.task_type == task_type,
            FetchTask.entity_key == entity_key,
            FetchTask.status == "done",
        )
        .order_by(FetchTask.updated_at.desc())
        .first()
    )
    return row.updated_at if row else None


def _is_after_noon_threshold(dt: datetime | None, now: datetime) -> bool:
    """
    Правило 12:00:
    - если сейчас >= 12:00 → «свежо», если dt >= сегодня 12:00
    - если сейчас <  12:00 → «свежо», если dt >= вчера 12:00
    """
    if dt is None:
        return False
    noon_today = datetime.combine(now.date(), dtime(12, 0))
    threshold = noon_today if now >= noon_today else noon_today - timedelta(days=1)
    return dt >= threshold


def schedule_regular_work(session) -> None:
    """Круговая очередь по ИНН + внеочередные просроченные позиции."""
    orgs = session.query(Organization).filter_by(is_active=True).order_by(Organization.id).all()
    if not orgs:
        return

    now = datetime.now()
    pending_count = session.query(FetchTask).filter(
        FetchTask.status.in_(["pending", "retry"])
    ).count()

    # ── 1. Круговая очередь по ИНН: ставим ТОЛЬКО если по ИНН давно не собирали ──
    if pending_count < 3:
        idx = int(_get_state(session, "inn_cursor", "0") or 0) % len(orgs)
        org = orgs[idx]

        last_p = _last_done_at(session, "inn_purchases", org.inn)
        if not _is_after_noon_threshold(last_p, now):
            enqueue(session, "inn_purchases", org.inn, {"inn": org.inn}, priority=PRIORITY_REGULAR)

        last_pl = _last_done_at(session, "inn_plans", f"plans:{org.inn}")
        if not _is_after_noon_threshold(last_pl, now):
            enqueue(session, "inn_plans", f"plans:{org.inn}", {"inn": org.inn}, priority=PRIORITY_REGULAR)

        # курсор двигаем ВСЕГДА — иначе застрянет на «свежей» организации
        _set_state(session, "inn_cursor", str(idx + 1))

    # ── 2. Закупки с ошибкой — retry по next_retry_at, но НЕ завершённые ──
    cutoff = stale_cutoff()
    stale_purchases = (
        session.query(Purchase)
        .filter(
            Purchase.fetch_status == "error",
            or_(Purchase.last_success_at.is_(None), Purchase.last_success_at < cutoff),
            or_(Purchase.next_retry_at.is_(None), Purchase.next_retry_at <= now),
        )
        .limit(20)
        .all()
    )
    for p in stale_purchases:
        if is_final_stage(p.stage):
            continue
        enqueue(session, "purchase_lots", p.number, {"number": p.number},
                priority=PRIORITY_RETRY, run_at=p.next_retry_at or now)

    # ── 3. Закупки «ok, но давно не проверялись» — плановый refresh ──
    refresh_due = (
        session.query(Purchase)
        .filter(
            Purchase.fetch_status == "ok",
            or_(Purchase.last_success_at.is_(None), Purchase.last_success_at < cutoff),
        )
        .limit(20)
        .all()
    )
    for p in refresh_due:
        if is_final_stage(p.stage):
            # финалим: помечаем, что больше не трогаем
            p.fetch_status = "final"
            continue
        enqueue(session, "purchase_lots", p.number, {"number": p.number}, priority=PRIORITY_REGULAR)

    # ── 4. Планы с ошибкой/partial — retry ──
    stale_plans = (
        session.query(Plan)
        .filter(
            Plan.fetch_status.in_(["error", "partial", "pending"]),
            or_(Plan.last_success_at.is_(None), Plan.last_success_at < cutoff),
            or_(Plan.next_retry_at.is_(None), Plan.next_retry_at <= now),
        )
        .limit(10)
        .all()
    )
    for plan in stale_plans:
        enqueue(session, "plan_positions", plan.number, {"number": plan.number},
                priority=PRIORITY_RETRY, run_at=plan.next_retry_at or now)

    # ── 5. Планы «ok, но давно не проверялись» — плановый refresh (вдруг добавили позиции) ──
    plan_refresh = (
        session.query(Plan)
        .filter(
            Plan.fetch_status == "ok",
            or_(Plan.last_success_at.is_(None), Plan.last_success_at < cutoff),
        )
        .limit(5)
        .all()
    )
    for plan in plan_refresh:
        enqueue(session, "plan_positions", plan.number, {"number": plan.number}, priority=PRIORITY_REGULAR)

    # ── 6. Позиции с ошибкой — retry ──
    stale_pos = (
        session.query(PlanPosition)
        .filter(
            PlanPosition.fetch_status == "error",
            or_(PlanPosition.last_success_at.is_(None), PlanPosition.last_success_at < cutoff),
            or_(PlanPosition.next_retry_at.is_(None), PlanPosition.next_retry_at <= now),
        )
        .limit(15)
        .all()
    )
    for pos in stale_pos:
        plan = pos.plan
        enqueue(session, "plan_position",
                f"{plan.number}:{pos.table_type}:{pos.number}",
                {"plan": plan.number, "table_type": pos.table_type, "number": pos.number},
                priority=PRIORITY_RETRY, run_at=pos.next_retry_at or now)

def maybe_daily_export(session) -> None:
    last = _get_state(session, "last_export_date", "")
    now = datetime.now()
    today = now.strftime("%Y-%m-%d")
    if last == today:
        return
    target = now.replace(hour=settings.export_hour, minute=settings.export_minute, second=0, microsecond=0)
    if now < target:
        return
    paths = export_all(session, include_control=False)
    _set_state(session, "last_export_date", today)
    try:
        send_export(
            f"Отчет по закупкам от {now.strftime('%d.%m.%Y')}",
            f"Автоматическая выгрузка {now.strftime('%d.%m.%Y %H:%M:%S')}\nФайлов: {len(paths)}",
            paths,
        )
    except Exception as exc:
        logger.error("Ошибка почты: %s", exc)


def run_task(session, task, browser: BrowserSession) -> None:
    payload = task.payload or {}
    t = task.task_type
    if t == "inn_purchases":
        collect_purchases_for_inn(session, payload.get("inn") or task.entity_key)
        human_pause(settings.delay_between_inn, settings.delay_between_inn + 2)
    elif t == "inn_plans":
        inn = payload.get("inn") or task.entity_key.replace("plans:", "")
        collect_plans_for_inn(session, inn)
        human_pause(settings.delay_between_inn, settings.delay_between_inn + 2)
    elif t == "purchase_lots":
        if settings.collect_lots:
            collect_purchase_lots(session, payload.get("number") or task.entity_key)
            human_pause(settings.delay_between_purchases, settings.delay_between_purchases + 1)
    elif t == "plan_positions":
        collect_plan_positions(session, payload.get("number") or task.entity_key, browser)
        human_pause(settings.delay_between_plans, settings.delay_between_plans + 2)
    elif t == "plan_position":
        collect_single_position(
            session,
            payload["plan"],
            payload["table_type"],
            payload["number"],
            browser,
        )
        human_pause(settings.delay_after_position, settings.delay_after_position + 1)
    elif t == "export":
        export_all(session, payload.get("format"))
    else:
        raise RuntimeError(f"Неизвестный тип задачи: {t}")


def run_worker() -> None:
    signal.signal(signal.SIGTERM, _handle_stop)
    signal.signal(signal.SIGINT, _handle_stop)
    from app.logging_setup import setup_logging

    setup_logging("worker")
    logger.info("Воркер сбора данных запущен")
    browser = BrowserSession()
    try:
        with session_scope() as session:
            seed_organizations(session)
        while not _STOP:
            with session_scope() as session:
                # если circuit открыт — ждём паузу
                if breaker.is_open():
                    breaker.wait_if_open()
                    if _STOP:
                        break

                schedule_regular_work(session)
                maybe_daily_export(session)
                task = claim_next(session)
                if not task:
                    session.commit()
                    time.sleep(settings.idle_sleep_seconds)
                    continue
                logger.info("Задача %s %s (prio=%s)", task.task_type, task.entity_key, task.priority)
                try:
                    run_task(session, task, browser)
                    mark_done(session, task)
                    breaker.record_success()
                except Exception as exc:
                    logger.exception("Ошибка задачи %s", task.entity_key)
                    mark_retry(session, task, str(exc), high_priority=True)
                    breaker.record_error()    
    finally:
        browser.stop()
        logger.info("Воркер остановлен")
