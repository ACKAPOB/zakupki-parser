from __future__ import annotations

import logging
import time
from datetime import datetime

from sqlalchemy.orm import Session

from app.delays import jittered_retry_at
from app.http_client import HttpError
from app.models import (
    FetchLog,
    Organization,
    Plan,
    PlanPosition,
    Purchase,
    PurchaseLot,
    PurchaseStatusHistory,
)
from app.parsers.plans import BrowserSession, search_plans
from app.parsers.purchases import fetch_purchase_lots, search_purchases
from app.services.queue import PRIORITY_REGULAR, PRIORITY_RETRY, enqueue, stale_cutoff
from app.settings import settings
from app.statuses import is_final_stage

logger = logging.getLogger(__name__)


def _log(session: Session, task_type: str, key: str, success: bool, error: str | None, started: float) -> None:
    session.add(
        FetchLog(
            task_type=task_type,
            entity_key=key,
            success=success,
            error=error,
            duration_ms=int((time.time() - started) * 1000),
        )
    )


def _org_by_inn(session: Session, inn: str) -> Organization | None:
    return session.query(Organization).filter_by(inn=inn).one_or_none()


def record_status(session: Session, purchase: Purchase, new_status: str, source: str) -> None:
    old = (purchase.stage or "").strip()
    new = (new_status or "").strip()
    if not new:
        return
    if old == new and purchase.statuses:
        return
    if old != new:
        session.add(
            PurchaseStatusHistory(
                purchase=purchase,
                status=new,
                previous_status=old or None,
                detected_at=datetime.now(),
                source=source,
            )
        )
        purchase.stage = new
    elif not purchase.statuses:
        session.add(
            PurchaseStatusHistory(
                purchase=purchase,
                status=new,
                previous_status=None,
                detected_at=datetime.now(),
                source=source,
            )
        )
        purchase.stage = new


def upsert_purchase(session: Session, inn: str, data: dict, org: Organization | None) -> Purchase:
    now = datetime.now()
    purchase = session.query(Purchase).filter_by(number=data["number"]).one_or_none()
    created = False
    if not purchase:
        purchase = Purchase(number=data["number"], first_seen_at=now, inn=inn)
        session.add(purchase)
        created = True
    purchase.organization_id = org.id if org else purchase.organization_id
    purchase.inn = inn or purchase.inn
    purchase.name = data.get("name") or purchase.name
    purchase.agency = data.get("agency") or purchase.agency
    if data.get("price") is not None:
        purchase.price = data.get("price") or 0
    purchase.fz = data.get("fz") or purchase.fz
    purchase.type = data.get("type") or purchase.type
    purchase.published_date = data.get("published_date") or purchase.published_date
    purchase.eis_updated_date = data.get("updated_date") or purchase.eis_updated_date
    purchase.end_date = data.get("end_date") or purchase.end_date
    purchase.link = data.get("link") or purchase.link
    purchase.notice_id = data.get("notice_id") or purchase.notice_id
    purchase.last_fetched_at = now
    purchase.last_success_at = now
    purchase.last_error = None
    purchase.last_error_at = None
    purchase.fetch_status = "ok"
    purchase.next_retry_at = None
    if is_final_stage(purchase.stage):
        purchase.fetch_status = "final"    
    record_status(session, purchase, data.get("stage") or "", "search")
    session.flush()
    if created or purchase.lots_status == "pending":
        enqueue(
            session,
            "purchase_lots",
            purchase.number,
            {"number": purchase.number},
            priority=PRIORITY_REGULAR,
        )
    return purchase

def mark_purchase_error(session: Session, purchase: Purchase, error: str) -> None:
    now = datetime.now()
    purchase.last_fetched_at = now
    purchase.last_error = error[:2000]
    purchase.last_error_at = now
    purchase.retry_count = (purchase.retry_count or 0) + 1
    purchase.next_retry_at = jittered_retry_at(now)

    if is_final_stage(purchase.stage):
        purchase.fetch_status = "final"
        return

    purchase.fetch_status = "error"
    high = purchase.last_success_at is None or purchase.last_success_at < stale_cutoff()
    enqueue(
        session,
        "purchase_lots",
        purchase.number,
        {"number": purchase.number},
        priority=PRIORITY_RETRY if high else PRIORITY_REGULAR,
        run_at=purchase.next_retry_at,
    )

def collect_purchases_for_inn(session: Session, inn: str) -> int:
    started = time.time()
    org = _org_by_inn(session, inn)
    try:
        items = search_purchases(inn)
        for data in items:
            upsert_purchase(session, inn, data, org)
        if org:
            org.last_purchase_search_at = datetime.now()
            org.last_error = None
        _log(session, "inn_purchases", inn, True, None, started)
        logger.info("ИНН %s: сохранено закупок %s", inn, len(items))
        return len(items)
    except Exception as exc:
        if org:
            org.last_error = str(exc)[:2000]
            org.last_error_at = datetime.now()
        _log(session, "inn_purchases", inn, False, str(exc)[:2000], started)
        enqueue(
            session,
            "inn_purchases",
            inn,
            {"inn": inn},
            priority=PRIORITY_RETRY,
            run_at=jittered_retry_at(),
        )
        raise


def collect_purchase_lots(session: Session, number: str) -> int:
    started = time.time()
    purchase = session.query(Purchase).filter_by(number=number).one_or_none()
    if not purchase:
        raise HttpError(f"Закупка {number} не найдена в БД")
    data = {
        "number": purchase.number,
        "link": purchase.link,
        "fz": purchase.fz,
    }
    try:
        notice_guid, lots = fetch_purchase_lots(data)
        purchase.notice_guid = notice_guid
        purchase.last_fetched_at = datetime.now()

        ok_count = 0
        err_count = 0

        for lot in lots:
            lot_guid = lot.get("lot_guid") or ""
            try:
                row = (
                    session.query(PurchaseLot)
                    .filter_by(purchase_id=purchase.id, lot_guid=lot_guid)
                    .one_or_none()
                )
                if not row:
                    row = PurchaseLot(purchase_id=purchase.id, lot_guid=lot_guid)
                    session.add(row)
                row.lot_number = lot.get("lot_number") or row.lot_number
                row.lot_name = lot.get("lot_name") or row.lot_name
                row.plan_number = lot.get("plan_number") or ""
                row.plan_position_number = lot.get("plan_position_number") or ""
                row.initial_price = lot.get("initial_price")
                row.planning_period = lot.get("planning_period") or ""
                row.planning_start_date = lot.get("planning_start_date")
                row.planning_end_date = lot.get("planning_end_date")
                row.published_date = lot.get("published_date")
                row.updated_date = lot.get("updated_date")
                row.delivery_region = lot.get("delivery_region") or ""
                row.delivery_address = lot.get("delivery_address") or ""
                row.last_fetched_at = datetime.now()
                row.last_error = None
                row.last_error_at = None
                row.fetch_status = "ok"
                ok_count += 1
            except Exception as lot_exc:
                logger.exception(
                    "Ошибка лота %s (закупка %s): %s",
                    lot_guid, number, lot_exc,
                )
                # пытаемся записать хотя бы «пустой» лот с ошибкой
                try:
                    if "row" not in locals() or row is None:
                        row = PurchaseLot(
                            purchase_id=purchase.id,
                            lot_guid=lot_guid,
                            plan_position_number=lot.get("plan_position_number") or "",
                        )
                        session.add(row)
                    row.fetch_status = "error"
                    row.last_error = str(lot_exc)[:2000]
                    row.last_error_at = datetime.now()
                    row.last_fetched_at = datetime.now()
                except Exception:
                    logger.exception("Не удалось записать ошибку лота %s", lot_guid)
                err_count += 1

        # статус закупки по результатам лотов
        if not lots:
            purchase.lots_status = "ok"
            purchase.lots_error = None
            purchase.fetch_status = "ok"
            purchase.last_success_at = datetime.now()
            purchase.last_error = None
            purchase.next_retry_at = None
        elif err_count == 0:
            purchase.lots_status = "ok"
            purchase.lots_error = None
            purchase.fetch_status = "ok"
            purchase.last_success_at = datetime.now()
            purchase.last_error = None
            purchase.next_retry_at = None
        elif ok_count > 0:
            purchase.lots_status = "partial"
            purchase.lots_error = f"{err_count} из {len(lots)} лотов с ошибкой"
            purchase.fetch_status = "partial"
            purchase.last_success_at = datetime.now()
            purchase.next_retry_at = None
        else:
            # все лоты упали — закупка в ошибку, retry
            purchase.lots_status = "error"
            purchase.lots_error = f"Все {len(lots)} лотов с ошибкой"
            mark_purchase_error(session, purchase, purchase.lots_error)

        _log(session, "purchase_lots", number, err_count == 0, purchase.lots_error, started)
        return ok_count
    except Exception as exc:
        purchase.lots_status = "error"
        purchase.lots_error = str(exc)[:2000]
        mark_purchase_error(session, purchase, str(exc))
        _log(session, "purchase_lots", number, False, str(exc)[:2000], started)
        raise

def upsert_plan(session: Session, inn: str, data: dict, org: Organization | None) -> Plan:
    plan = session.query(Plan).filter_by(number=data["number"]).one_or_none()
    now = datetime.now()
    created = False
    if not plan:
        plan = Plan(number=data["number"], first_seen_at=now)
        session.add(plan)
        created = True
    plan.guid = data.get("guid") or plan.guid
    plan.organization_id = org.id if org else plan.organization_id
    plan.inn = inn
    plan.organization_name = data.get("organization") or (org.name if org else plan.organization_name)
    plan.fz = data.get("fz") or plan.fz
    plan.type = data.get("type") or plan.type
    plan.name = data.get("name") or plan.name
    plan.published_date = data.get("published_date") or plan.published_date
    plan.eis_updated_date = data.get("updated_date") or plan.eis_updated_date
    plan.link = data.get("link") or plan.link
    plan.last_fetched_at = now
    session.flush()
    if created or plan.fetch_status == "pending":
        enqueue(session, "plan_positions", plan.number, {"number": plan.number}, priority=PRIORITY_REGULAR)
    return plan


def collect_plans_for_inn(session: Session, inn: str) -> int:
    started = time.time()
    org = _org_by_inn(session, inn)
    try:
        items = search_plans(inn)
        for data in items:
            upsert_plan(session, inn, data, org)
        if org:
            org.last_plan_search_at = datetime.now()
            org.last_error = None
        _log(session, "inn_plans", inn, True, None, started)
        return len(items)
    except Exception as exc:
        if org:
            org.last_error = str(exc)[:2000]
            org.last_error_at = datetime.now()
        _log(session, "inn_plans", inn, False, str(exc)[:2000], started)
        enqueue(session, "inn_plans", inn, {"inn": inn}, priority=PRIORITY_RETRY, run_at=jittered_retry_at())
        raise

def collect_plan_positions(session: Session, number: str, browser: BrowserSession) -> int:
    started = time.time()
    plan = session.query(Plan).filter_by(number=number).one_or_none()
    if not plan:
        raise HttpError(f"План {number} не найден")
    data = {"number": plan.number, "guid": plan.guid, "fz": plan.fz}
    try:
        positions, errors = browser.extract_positions(
            data, skip_details=not settings.collect_plan_details
        )
        now = datetime.now()
        plan.last_fetched_at = now

        # сколько позиций уже в БД
        db_count = (
            session.query(PlanPosition)
            .filter_by(plan_id=plan.id)
            .count()
        )
        site_count = len(positions)
        logger.info(
            "План %s: с сайта %s позиций, в БД %s",
            plan.number, site_count, db_count,
        )

        # ── upsert позиций с сайта ──
        for pos in positions:
            row = (
                session.query(PlanPosition)
                .filter_by(
                    plan_id=plan.id,
                    table_type=pos.get("table_type") or "Основная",
                    number=pos["number"],
                )
                .one_or_none()
            )
            if not row:
                row = PlanPosition(
                    plan_id=plan.id,
                    table_type=pos.get("table_type") or "Основная",
                    number=pos["number"],
                )
                session.add(row)
            row.name = pos.get("name") or ""
            row.price = pos.get("price") or 0
            row.placement_term = pos.get("Срок размещения") or ""
            row.purchase_method = pos.get("Способ закупки") or ""
            row.term = pos.get("term") or ""
            row.customer = pos.get("customer") or ""
            row.position_link = pos.get("position_link") or ""
            details = pos.get("details") or {}
            row.last_fetched_at = now
            if details.get("_error"):
                row.last_error = str(details["_error"])[:2000]
                row.last_error_at = now
                row.fetch_status = "error"
                row.retry_count = (row.retry_count or 0) + 1
                row.next_retry_at = jittered_retry_at(now)
                high = row.last_success_at is None or row.last_success_at < stale_cutoff()
                enqueue(
                    session,
                    "plan_position",
                    f"{plan.number}:{row.table_type}:{row.number}",
                    {"plan": plan.number, "table_type": row.table_type, "number": row.number},
                    priority=PRIORITY_RETRY if high else PRIORITY_REGULAR,
                    run_at=row.next_retry_at,
                )
            else:
                row.details = details
                row.last_success_at = now
                row.last_error = None
                row.last_error_at = None
                row.fetch_status = "ok"
                row.next_retry_at = None

        # ── пометка «пропавших» позиций ──
        deleted_count = 0
        if site_count > 0:
            site_keys = {
                (pos.get("table_type") or "Основная", pos["number"])
                for pos in positions
            }
            db_positions = (
                session.query(PlanPosition)
                .filter_by(plan_id=plan.id)
                .all()
            )
            for db_pos in db_positions:
                key = (db_pos.table_type, db_pos.number)
                if key not in site_keys and db_pos.fetch_status != "deleted":
                    logger.info(
                        "План %s: позиция %s/%s исчезла с сайта",
                        plan.number, db_pos.table_type, db_pos.number,
                    )
                    db_pos.fetch_status = "deleted"
                    db_pos.last_fetched_at = now
                    deleted_count += 1
        elif db_count > 0:
            logger.warning(
                "План %s: сайт вернул 0 позиций, а в БД %s — пропускаем пометку deleted",
                plan.number, db_count,
            )

        # ── статус плана ──
        plan.last_error = "; ".join(errors)[:2000] if errors else None
        if errors:
            plan.fetch_status = "partial"
        elif deleted_count > 0:
            plan.fetch_status = "partial"
            plan.last_error = f"Удалено позиций: {deleted_count}"
        else:
            plan.fetch_status = "ok"
        if not errors:
            plan.last_success_at = now
        plan.next_retry_at = None

        _log(session, "plan_positions", number, not errors, plan.last_error, started)
        return site_count
    except Exception as exc:
        plan.last_fetched_at = datetime.now()
        plan.last_error = str(exc)[:2000]
        plan.last_error_at = datetime.now()
        plan.fetch_status = "error"
        plan.retry_count = (plan.retry_count or 0) + 1
        plan.next_retry_at = jittered_retry_at()
        high = plan.last_success_at is None or plan.last_success_at < stale_cutoff()
        enqueue(
            session,
            "plan_positions",
            plan.number,
            {"number": plan.number},
            priority=PRIORITY_RETRY if high else PRIORITY_REGULAR,
            run_at=plan.next_retry_at,
        )
        _log(session, "plan_positions", number, False, str(exc)[:2000], started)
        raise

def collect_single_position(session: Session, plan_number: str, table_type: str, number: str, browser: BrowserSession) -> None:
    plan = session.query(Plan).filter_by(number=plan_number).one_or_none()
    if not plan:
        raise HttpError("План не найден")
    pos = (
        session.query(PlanPosition)
        .filter_by(plan_id=plan.id, table_type=table_type, number=number)
        .one_or_none()
    )
    if not pos or not pos.position_link:
        raise HttpError("Позиция или ссылка не найдены")
    browser.ensure()
    details = browser.fetch_position_details(pos.position_link)
    now = datetime.now()
    pos.last_fetched_at = now
    if details.get("_error"):
        pos.last_error = str(details["_error"])[:2000]
        pos.last_error_at = now
        pos.fetch_status = "error"
        pos.next_retry_at = jittered_retry_at(now)
        raise HttpError(pos.last_error)
    pos.details = details
    pos.last_success_at = now
    pos.last_error = None
    pos.fetch_status = "ok"
    pos.next_retry_at = None
