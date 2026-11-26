from __future__ import annotations

from datetime import datetime
from pathlib import Path

from fastapi import FastAPI, Form, Query, Request
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from sqlalchemy import func, or_

from app.database import SessionLocal, init_db
from app.models import (
    ExportFile,
    FetchLog,
    FetchTask,
    Organization,
    Plan,
    PlanPosition,
    Purchase,
    PurchaseStatusHistory,
)
from app.services.export import export_all
from app.services.queue import PRIORITY_MANUAL, enqueue
from app.services.seed import seed_organizations
from app.settings import settings

TEMPLATES_DIR = Path(__file__).parent / "templates"
STATIC_DIR = Path(__file__).parent / "static"

app = FastAPI(title="Сбор закупок ЕИС")
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))


@app.on_event("startup")
def startup() -> None:
    init_db()
    db = SessionLocal()
    try:
        seed_organizations(db)
        db.commit()
    finally:
        db.close()


def _ctx(request: Request, **kwargs):
    kwargs["request"] = request
    kwargs["now"] = datetime.now()
    return kwargs


@app.get("/", response_class=HTMLResponse)
def dashboard(request: Request):
    db = SessionLocal()
    try:
        stats = {
            "orgs": db.query(func.count(Organization.id)).scalar() or 0,
            "purchases": db.query(func.count(Purchase.id)).scalar() or 0,
            "plans": db.query(func.count(Plan.id)).scalar() or 0,
            "positions": db.query(func.count(PlanPosition.id)).scalar() or 0,
            "errors": db.query(func.count(Purchase.id)).filter(Purchase.fetch_status == "error").scalar() or 0,
            "queue": db.query(func.count(FetchTask.id)).filter(FetchTask.status.in_(["pending", "retry"])).scalar()
            or 0,
            "ok": db.query(func.count(Purchase.id)).filter(Purchase.fetch_status == "ok").scalar() or 0,
        }
        recent_logs = db.query(FetchLog).order_by(FetchLog.created_at.desc()).limit(20).all()
        recent_status = (
            db.query(PurchaseStatusHistory)
            .order_by(PurchaseStatusHistory.detected_at.desc())
            .limit(15)
            .all()
        )
        return templates.TemplateResponse(
            request, "dashboard.html",
            _ctx(request, stats=stats, logs=recent_logs, statuses=recent_status),
        )
    finally:
        db.close()


@app.get("/purchases", response_class=HTMLResponse)
def purchases(
    request: Request,
    q: str = "",
    status: str = "",
    inn: str = "",
    page: int = Query(1, ge=1),
):
    db = SessionLocal()
    try:
        query = db.query(Purchase)
        if q:
            like = f"%{q}%"
            query = query.filter(or_(Purchase.number.like(like), Purchase.name.like(like), Purchase.agency.like(like)))
        if status:
            query = query.filter(Purchase.fetch_status == status)
        if inn:
            query = query.filter(Purchase.inn == inn)
        total = query.count()
        per = 40
        items = query.order_by(Purchase.last_fetched_at.desc(), Purchase.id.desc()).offset(
            (page - 1) * per
        ).limit(per).all()
        orgs = db.query(Organization).order_by(Organization.name).all()
        pages = max(1, (total + per - 1) // per)
        return templates.TemplateResponse(
            request, "purchases.html",
            _ctx(
                request,
                items=items,
                q=q,
                status=status,
                inn=inn,
                page=page,
                pages=pages,
                total=total,
                orgs=orgs,
            ),
        )
    finally:
        db.close()


@app.get("/purchases/{purchase_id}", response_class=HTMLResponse)
def purchase_detail(request: Request, purchase_id: int):
    db = SessionLocal()
    try:
        item = db.get(Purchase, purchase_id)
        if not item:
            return RedirectResponse("/purchases", status_code=302)
        history = (
            db.query(PurchaseStatusHistory)
            .filter_by(purchase_id=item.id)
            .order_by(PurchaseStatusHistory.detected_at.asc())
            .all()
        )
        return templates.TemplateResponse(
            request, "purchase_detail.html",
            _ctx(request, item=item, history=history),
        )
    finally:
        db.close()


@app.get("/plans", response_class=HTMLResponse)
def plans(request: Request, q: str = "", status: str = "", page: int = Query(1, ge=1)):
    db = SessionLocal()
    try:
        query = db.query(Plan)
        if q:
            like = f"%{q}%"
            query = query.filter(or_(Plan.number.like(like), Plan.organization_name.like(like), Plan.inn.like(like)))
        if status:
            query = query.filter(Plan.fetch_status == status)
        total = query.count()
        per = 30
        items = query.order_by(Plan.last_fetched_at.desc()).offset((page - 1) * per).limit(per).all()
        pages = max(1, (total + per - 1) // per)
        return templates.TemplateResponse(
            request, "plans.html",
            _ctx(request, items=items, q=q, status=status, page=page, pages=pages, total=total),
        )
    finally:
        db.close()


@app.get("/plans/{plan_id}", response_class=HTMLResponse)
def plan_detail(request: Request, plan_id: int):
    db = SessionLocal()
    try:
        item = db.get(Plan, plan_id)
        if not item:
            return RedirectResponse("/plans", status_code=302)
        return templates.TemplateResponse("plan_detail.html", _ctx(request, item=item))
    finally:
        db.close()


@app.get("/errors", response_class=HTMLResponse)
def errors_page(request: Request):
    db = SessionLocal()
    try:
        purchases = (
            db.query(Purchase)
            .filter(Purchase.fetch_status == "error")
            .order_by(Purchase.last_error_at.desc())
            .limit(100)
            .all()
        )
        plans = (
            db.query(Plan)
            .filter(Plan.fetch_status.in_(["error", "partial"]))
            .order_by(Plan.last_error_at.desc())
            .limit(100)
            .all()
        )
        tasks = (
            db.query(FetchTask)
            .filter(FetchTask.status.in_(["pending", "retry", "running"]))
            .order_by(FetchTask.priority.desc(), FetchTask.next_run_at.asc())
            .limit(80)
            .all()
        )
        return templates.TemplateResponse(
            request, "errors.html",
            _ctx(request, purchases=purchases, plans=plans, tasks=tasks),
        )
    finally:
        db.close()


@app.get("/orgs", response_class=HTMLResponse)
def orgs_page(request: Request):
    db = SessionLocal()
    try:
        items = db.query(Organization).order_by(Organization.name).all()
        return templates.TemplateResponse("orgs.html", _ctx(request, items=items))
    finally:
        db.close()


@app.get("/exports", response_class=HTMLResponse)
def exports_page(request: Request):
    db = SessionLocal()
    try:
        items = db.query(ExportFile).order_by(ExportFile.created_at.desc()).limit(50).all()
        return templates.TemplateResponse("exports.html", _ctx(request, items=items))
    finally:
        db.close()


@app.post("/actions/enqueue-inn")
def action_enqueue_inn(inn: str = Form(...), kind: str = Form("all")):
    db = SessionLocal()
    try:
        if kind in ("purchases", "all"):
            enqueue(db, "inn_purchases", inn, {"inn": inn}, priority=PRIORITY_MANUAL)
        if kind in ("plans", "all"):
            enqueue(db, "inn_plans", f"plans:{inn}", {"inn": inn}, priority=PRIORITY_MANUAL)
        db.commit()
    finally:
        db.close()
    return RedirectResponse("/orgs", status_code=303)


@app.post("/actions/enqueue-purchase")
def action_enqueue_purchase(number: str = Form(...)):
    db = SessionLocal()
    try:
        enqueue(db, "purchase_lots", number, {"number": number}, priority=PRIORITY_MANUAL)
        db.commit()
    finally:
        db.close()
    return RedirectResponse("/errors", status_code=303)


@app.post("/actions/enqueue-plan")
def action_enqueue_plan(number: str = Form(...)):
    db = SessionLocal()
    try:
        enqueue(db, "plan_positions", number, {"number": number}, priority=PRIORITY_MANUAL)
        db.commit()
    finally:
        db.close()
    return RedirectResponse("/errors", status_code=303)


@app.post("/actions/export")
def action_export(fmt: str = Form("xlsx")):
    db = SessionLocal()
    try:
        export_all(db, fmt)
        db.commit()
    finally:
        db.close()
    return RedirectResponse("/exports", status_code=303)


@app.get("/download/{export_id}")
def download_export(export_id: int):
    db = SessionLocal()
    try:
        item = db.get(ExportFile, export_id)
        if not item:
            return RedirectResponse("/exports", status_code=302)
        path = Path(item.path)
        if not path.exists():
            return RedirectResponse("/exports", status_code=302)
        return FileResponse(path, filename=path.name)
    finally:
        db.close()


@app.get("/report", response_class=HTMLResponse)
def report_page(request: Request):
    return templates.TemplateResponse("report.html", _ctx(request))
