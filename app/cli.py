from __future__ import annotations

import argparse
import sys

from app.database import init_db, session_scope
from app.models import Organization, Purchase
from app.parsers.plans import BrowserSession
from app.services.export import export_all
from app.services.ingest import (
    collect_plan_positions,
    collect_plans_for_inn,
    collect_purchase_lots,
    collect_purchases_for_inn,
)
from app.services.queue import PRIORITY_MANUAL, enqueue
from app.services.seed import seed_organizations
from app.settings import settings


def _log() -> None:
    from app.logging_setup import setup_logging

    setup_logging("cli")


def cmd_init_db(_args) -> None:
    init_db()
    with session_scope() as session:
        n = seed_organizations(session)
    print(f"Таблицы созданы, новых организаций: {n}")


def cmd_seed(_args) -> None:
    with session_scope() as session:
        n = seed_organizations(session)
    print(f"Добавлено организаций: {n}")


def cmd_worker(_args) -> None:
    from app.worker import run_worker

    run_worker()


def cmd_web(args) -> None:
    import uvicorn

    from app.web.main import app

    uvicorn.run(app, host=args.host or settings.web_host, port=args.port or settings.web_port)


def cmd_fetch(args) -> None:
    init_db()
    inns = args.inn or []
    with session_scope() as session:
        if not inns:
            inns = [o.inn for o in session.query(Organization).filter_by(is_active=True).all()]
        if args.enqueue:
            for inn in inns:
                if args.kind in ("purchases", "all"):
                    enqueue(session, "inn_purchases", inn, {"inn": inn}, priority=PRIORITY_MANUAL)
                if args.kind in ("plans", "all"):
                    enqueue(session, "inn_plans", f"plans:{inn}", {"inn": inn}, priority=PRIORITY_MANUAL)
            print(f"В очередь добавлено ИНН: {len(inns)}")
            return
        for inn in inns:
            if args.kind in ("purchases", "all"):
                n = collect_purchases_for_inn(session, inn)
                print(f"{inn}: закупок {n}")
            if args.kind in ("plans", "all"):
                n = collect_plans_for_inn(session, inn)
                print(f"{inn}: планов {n}")


def cmd_fetch_one(args) -> None:
    init_db()
    with session_scope() as session:
        if args.purchase:
            if args.enqueue:
                enqueue(
                    session,
                    "purchase_lots",
                    args.purchase,
                    {"number": args.purchase},
                    priority=PRIORITY_MANUAL,
                )
                print("Задача добавлена в очередь")
                return
            n = collect_purchase_lots(session, args.purchase)
            print(f"Лотов: {n}")
        elif args.plan:
            browser = BrowserSession()
            try:
                n = collect_plan_positions(session, args.plan, browser)
                print(f"Позиций: {n}")
            finally:
                browser.stop()
        else:
            print("Укажите --purchase или --plan")
            sys.exit(1)


def cmd_export(args) -> None:
    init_db()
    with session_scope() as session:
        paths = export_all(session, args.format)
    for p in paths:
        print(p)


def cmd_status(_args) -> None:
    init_db()
    from sqlalchemy import func

    from app.models import FetchTask, Plan

    with session_scope() as session:
        print("Закупок:", session.query(func.count(Purchase.id)).scalar())
        print("Планов:", session.query(func.count(Plan.id)).scalar())
        print(
            "Ошибок закупок:",
            session.query(func.count(Purchase.id)).filter(Purchase.fetch_status == "error").scalar(),
        )
        print(
            "Задач в очереди:",
            session.query(func.count(FetchTask.id)).filter(FetchTask.status.in_(["pending", "retry"])).scalar(),
        )


def main(argv: list[str] | None = None) -> None:
    _log()
    parser = argparse.ArgumentParser(description="Сбор закупок ЕИС 2.0")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("init-db", help="Создать таблицы MariaDB и загрузить ИНН")
    sub.add_parser("seed", help="Обновить организации из inn_list.txt")
    sub.add_parser("worker", help="Фоновый сбор")
    p_web = sub.add_parser("web", help="Веб-интерфейс")
    p_web.add_argument("--host")
    p_web.add_argument("--port", type=int)

    p_fetch = sub.add_parser("fetch", help="Собрать данные по ИНН")
    p_fetch.add_argument("-i", "--inn", nargs="+")
    p_fetch.add_argument("--kind", choices=["purchases", "plans", "all"], default="all")
    p_fetch.add_argument("--enqueue", action="store_true", help="Только поставить в очередь воркера")

    p_one = sub.add_parser("fetch-one", help="Собрать одну закупку или план")
    p_one.add_argument("--purchase")
    p_one.add_argument("--plan")
    p_one.add_argument("--enqueue", action="store_true")

    p_exp = sub.add_parser("export", help="Выгрузка XLSX/CSV")
    p_exp.add_argument("--format", choices=["xlsx", "csv", "both"])

    sub.add_parser("status", help="Краткая статистика БД")

    args = parser.parse_args(argv)
    {
        "init-db": cmd_init_db,
        "seed": cmd_seed,
        "worker": cmd_worker,
        "web": cmd_web,
        "fetch": cmd_fetch,
        "fetch-one": cmd_fetch_one,
        "export": cmd_export,
        "status": cmd_status,
    }[args.cmd](args)


if __name__ == "__main__":
    main()
