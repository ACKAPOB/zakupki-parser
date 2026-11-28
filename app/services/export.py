from __future__ import annotations

import logging
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from sqlalchemy.orm import Session, joinedload

from app.models import Plan, Purchase, PurchaseLot
from app.settings import settings

logger = logging.getLogger(__name__)

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
ERROR_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")


def _autosize(ws, max_width: int = 50) -> None:
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max_len + 2, max_width)


def _write_header(ws, headers: list[str]) -> None:
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _fmt_date(d):
    if not d:
        return None
    if isinstance(d, datetime):
        return d.strftime("%d.%m.%Y %H:%M")
    return d.strftime("%d.%m.%Y")


REPORT_HEADERS = [
    "ID", "Номер закупки", "Дата размещения", "Дата обновления",
    "Дата окончания", "Название", "Организация", "Цена (руб.)",
    "Стадия", "ФЗ", "Тип", "Ссылка",
    "Номер плана", "Номер позиции плана", "Период планирования",
    "Начальная цена лота", "Место поставки (субъект)", "Место поставки (адрес)",
    "Дата получения",
]


def _build_report_sheet(ws, session: Session) -> int:
    _write_header(ws, REPORT_HEADERS)
    rows = (
        session.query(PurchaseLot, Purchase)
        .join(Purchase, PurchaseLot.purchase_id == Purchase.id)
        .filter(PurchaseLot.fetch_status != "error")
        .order_by(Purchase.number.asc(), PurchaseLot.lot_number.asc())
        .all()
    )
    for idx, (lot, purchase) in enumerate(rows, start=2):
        values = [
            idx - 1,
            purchase.number,
            _fmt_date(purchase.published_date),
            _fmt_date(purchase.eis_updated_date),
            _fmt_date(purchase.end_date),
            purchase.name,
            purchase.agency,
            float(purchase.price) if purchase.price else None,
            purchase.stage,
            purchase.fz,
            purchase.type,
            purchase.link,
            lot.plan_number,
            lot.plan_position_number,
            lot.planning_period,
            float(lot.initial_price) if lot.initial_price else None,
            lot.delivery_region,
            lot.delivery_address,
            _fmt_date(lot.last_fetched_at),
        ]
        for col, v in enumerate(values, start=1):
            ws.cell(row=idx, column=col, value=v)
    _autosize(ws)
    return len(rows)


CONTROL_HEADERS = [
    "Номер закупки", "Номер лота", "GUID лота",
    "Дата получения", "Статус сбора", "Закупка завершена",
    "Ошибка лота", "Ошибка закупки",
]


def _build_control_sheet(ws, session: Session) -> int:
    _write_header(ws, CONTROL_HEADERS)
    rows = (
        session.query(PurchaseLot, Purchase)
        .join(Purchase, PurchaseLot.purchase_id == Purchase.id)
        .order_by(Purchase.number.asc(), PurchaseLot.lot_number.asc())
        .all()
    )
    for idx, (lot, purchase) in enumerate(rows, start=2):
        is_final = "да" if purchase.fetch_status == "final" else "нет"
        values = [
            purchase.number, lot.lot_number, lot.lot_guid,
            _fmt_date(lot.last_fetched_at), lot.fetch_status, is_final,
            lot.last_error, purchase.last_error,
        ]
        for col, v in enumerate(values, start=1):
            ws.cell(row=idx, column=col, value=v)
        if lot.fetch_status == "error" or purchase.fetch_status == "error":
            for col in range(1, len(CONTROL_HEADERS) + 1):
                ws.cell(row=idx, column=col).fill = ERROR_FILL
    _autosize(ws)
    return len(rows)


def _build_errors_sheet(ws, session: Session) -> int:
    _write_header(ws, CONTROL_HEADERS)
    rows = (
        session.query(PurchaseLot, Purchase)
        .join(Purchase, PurchaseLot.purchase_id == Purchase.id)
        .filter(
            (PurchaseLot.fetch_status == "error")
            | (Purchase.fetch_status == "error")
        )
        .order_by(Purchase.number.asc(), PurchaseLot.lot_number.asc())
        .all()
    )
    for idx, (lot, purchase) in enumerate(rows, start=2):
        is_final = "да" if purchase.fetch_status == "final" else "нет"
        values = [
            purchase.number, lot.lot_number, lot.lot_guid,
            _fmt_date(lot.last_fetched_at), lot.fetch_status, is_final,
            lot.last_error, purchase.last_error,
        ]
        for col, v in enumerate(values, start=1):
            ws.cell(row=idx, column=col, value=v)
            ws.cell(row=idx, column=col).fill = ERROR_FILL
    _autosize(ws)
    return len(rows)

PLANS_HEADERS = [
    "ИНН", "Организация", "№ плана", "ФЗ", "Тип", "Название плана",
    "Тип позиции", "№ позиции", "Наименование", "Цена (руб.)",
    "Срок размещения", "Способ закупки", "Срок", "Заказчик",
    "Статус сбора", "Дата получения", "Ошибка",
]


def _build_plans_sheet(ws, session: Session) -> int:
    _write_header(ws, PLANS_HEADERS)

    plans = (
        session.query(Plan)
        .options(joinedload(Plan.positions))
        .order_by(Plan.inn.asc(), Plan.number.asc())
        .all()
    )

    row = 2
    for plan in plans:
        base = [
            plan.inn or "",
            plan.organization_name or "",
            plan.number or "",
            plan.fz or "",
            plan.type or "",
            plan.name or "",
        ]
        if not plan.positions:
            # план без позиций — одна строка
            values = base + [
                "", "", "", None, "", "", "", "",
                plan.fetch_status or "",
                _fmt_date(plan.last_fetched_at),
                plan.last_error or "",
            ]
            for col, v in enumerate(values, start=1):
                ws.cell(row=row, column=col, value=v)
            if plan.fetch_status == "error":
                for col in range(1, len(PLANS_HEADERS) + 1):
                    ws.cell(row=row, column=col).fill = ERROR_FILL
            row += 1
            continue

        for pos in plan.positions:
            values = base + [
                pos.table_type or "",
                pos.number or "",
                pos.name or "",
                float(pos.price) if pos.price else None,
                pos.placement_term or "",
                pos.purchase_method or "",
                pos.term or "",
                pos.customer or "",
                pos.fetch_status or "",
                _fmt_date(pos.last_fetched_at),
                pos.last_error or "",
            ]
            for col, v in enumerate(values, start=1):
                ws.cell(row=row, column=col, value=v)
            if pos.fetch_status in ("error", "deleted"):
                for col in range(1, len(PLANS_HEADERS) + 1):
                    ws.cell(row=row, column=col).fill = ERROR_FILL
            row += 1

    _autosize(ws)
    return row - 2

def export_all(session: Session, fmt: str | None = None, include_control: bool = True) -> list[Path]:
    output_dir = settings.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)

    ws_report = wb.create_sheet("report")
    n_report = _build_report_sheet(ws_report, session)

    ws_plans = wb.create_sheet("plans")
    n_plans = _build_plans_sheet(ws_plans, session)

    n_control = n_errors = 0
    if include_control:
        ws_control = wb.create_sheet("control")
        n_control = _build_control_sheet(ws_control, session)

        ws_errors = wb.create_sheet("errors")
        n_errors = _build_errors_sheet(ws_errors, session)
        if n_errors == 0:
            wb.remove(ws_errors)

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    suffix = "full" if include_control else "clean"
    filename = output_dir / f"zakupki_report_{timestamp}_{suffix}.xlsx"
    wb.save(filename)

    logger.info(
        "Экспорт готов: %s (report=%s, plans=%s, control=%s, errors=%s)",
        filename, n_report, n_plans, n_control, n_errors,
    )

    # запись в историю экспортов (для /exports и /download/{id})
    from app.models import ExportFile
    session.add(ExportFile(
        format="xlsx",
        path=str(filename),
        purchases=n_report,
        plans=n_plans,
    ))
    session.flush()

    return [filename]
