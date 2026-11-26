from __future__ import annotations

from datetime import datetime

from sqlalchemy import (
    JSON,
    Boolean,
    Date,
    DateTime,
    ForeignKey,
    Index,
    Integer,
    Numeric,
    String,
    Text,
    UniqueConstraint,
    func,
)
from sqlalchemy.orm import Mapped, mapped_column, relationship

from app.database import Base


def utcnow() -> datetime:
    return datetime.now()


class Organization(Base):
    __tablename__ = "organizations"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    inn: Mapped[str] = mapped_column(String(12), unique=True, nullable=False, index=True)
    name: Mapped[str] = mapped_column(String(512), default="")
    is_active: Mapped[bool] = mapped_column(Boolean, default=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow, onupdate=utcnow)
    last_purchase_search_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_plan_search_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    last_error_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)


class Purchase(Base):
    __tablename__ = "purchases"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    number: Mapped[str] = mapped_column(String(64), unique=True, nullable=False, index=True)
    organization_id: Mapped[int | None] = mapped_column(ForeignKey("organizations.id"), nullable=True)
    inn: Mapped[str] = mapped_column(String(12), default="", index=True)
    name: Mapped[str] = mapped_column(Text, default="")
    agency: Mapped[str] = mapped_column(String(1024), default="")
    price: Mapped[float] = mapped_column(Numeric(18, 2), default=0)
    stage: Mapped[str] = mapped_column(String(255), default="")
    fz: Mapped[str] = mapped_column(String(64), default="")
    type: Mapped[str] = mapped_column(String(255), default="")
    published_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    eis_updated_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    end_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    link: Mapped[str] = mapped_column(Text, default="")
    notice_id: Mapped[str | None] = mapped_column(String(64), nullable=True)
    notice_guid: Mapped[str | None] = mapped_column(String(64), nullable=True)
    first_seen_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    last_fetched_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_success_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    last_error_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    fetch_status: Mapped[str] = mapped_column(String(32), default="pending", index=True)
    next_retry_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True, index=True)
    retry_count: Mapped[int] = mapped_column(Integer, default=0)
    lots_status: Mapped[str] = mapped_column(String(32), default="pending")
    lots_error: Mapped[str | None] = mapped_column(Text, nullable=True)

    organization = relationship("Organization")
    statuses = relationship("PurchaseStatusHistory", back_populates="purchase", cascade="all, delete-orphan")
    lots = relationship("PurchaseLot", back_populates="purchase", cascade="all, delete-orphan")


class PurchaseStatusHistory(Base):
    __tablename__ = "purchase_status_history"
    __table_args__ = (
        Index("ix_status_purchase_detected", "purchase_id", "detected_at"),
    )

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    purchase_id: Mapped[int] = mapped_column(ForeignKey("purchases.id"), nullable=False)
    status: Mapped[str] = mapped_column(String(255), nullable=False)
    previous_status: Mapped[str | None] = mapped_column(String(255), nullable=True)
    detected_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow, index=True)
    source: Mapped[str] = mapped_column(String(64), default="search")

    purchase = relationship("Purchase", back_populates="statuses")


class PurchaseLot(Base):
    __tablename__ = "purchase_lots"
    __table_args__ = (UniqueConstraint("purchase_id", "lot_guid", name="uq_lot_guid"),)

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    purchase_id: Mapped[int] = mapped_column(ForeignKey("purchases.id"), nullable=False)
    lot_guid: Mapped[str] = mapped_column(String(64), default="")
    lot_number: Mapped[str] = mapped_column(String(64), default="")
    lot_name: Mapped[str] = mapped_column(Text, default="")
    plan_number: Mapped[str] = mapped_column(String(64), default="")
    plan_position_number: Mapped[str] = mapped_column(String(64), default="")
    initial_price: Mapped[float | None] = mapped_column(Numeric(18, 2), nullable=True)
    planning_period: Mapped[str] = mapped_column(String(255), default="")
    planning_start_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    planning_end_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    published_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    updated_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    delivery_region: Mapped[str] = mapped_column(Text, default="")
    delivery_address: Mapped[str] = mapped_column(Text, default="")
    last_fetched_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)

    purchase = relationship("Purchase", back_populates="lots")
    fetch_status: Mapped[str] = mapped_column(String(16), default="ok")
    last_error_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)

class Plan(Base):
    __tablename__ = "plans"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    number: Mapped[str] = mapped_column(String(64), unique=True, nullable=False, index=True)
    guid: Mapped[str | None] = mapped_column(String(64), nullable=True, index=True)
    organization_id: Mapped[int | None] = mapped_column(ForeignKey("organizations.id"), nullable=True)
    inn: Mapped[str] = mapped_column(String(12), default="", index=True)
    organization_name: Mapped[str] = mapped_column(String(1024), default="")
    fz: Mapped[str] = mapped_column(String(64), default="")
    type: Mapped[str] = mapped_column(String(255), default="")
    name: Mapped[str] = mapped_column(Text, default="")
    published_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    eis_updated_date: Mapped[datetime | None] = mapped_column(Date, nullable=True)
    link: Mapped[str] = mapped_column(Text, default="")
    first_seen_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    last_fetched_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_success_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    last_error_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    fetch_status: Mapped[str] = mapped_column(String(32), default="pending", index=True)
    next_retry_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True, index=True)
    retry_count: Mapped[int] = mapped_column(Integer, default=0)

    positions = relationship("PlanPosition", back_populates="plan", cascade="all, delete-orphan")


class PlanPosition(Base):
    __tablename__ = "plan_positions"
    __table_args__ = (UniqueConstraint("plan_id", "table_type", "number", name="uq_plan_pos"),)

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    plan_id: Mapped[int] = mapped_column(ForeignKey("plans.id"), nullable=False)
    number: Mapped[str] = mapped_column(String(32), default="")
    name: Mapped[str] = mapped_column(Text, default="")
    price: Mapped[float] = mapped_column(Numeric(18, 2), default=0)
    table_type: Mapped[str] = mapped_column(String(64), default="Основная")
    placement_term: Mapped[str] = mapped_column(String(128), default="")
    purchase_method: Mapped[str] = mapped_column(String(255), default="")
    term: Mapped[str] = mapped_column(Text, default="")
    customer: Mapped[str] = mapped_column(Text, default="")
    position_link: Mapped[str] = mapped_column(Text, default="")
    details: Mapped[dict | None] = mapped_column(JSON, nullable=True)
    first_seen_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    last_fetched_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_success_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    last_error_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    fetch_status: Mapped[str] = mapped_column(String(32), default="ok")
    next_retry_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True, index=True)
    retry_count: Mapped[int] = mapped_column(Integer, default=0)

    plan = relationship("Plan", back_populates="positions")


class FetchTask(Base):
    __tablename__ = "fetch_tasks"
    __table_args__ = (Index("ix_task_due", "status", "priority", "next_run_at"),)

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    task_type: Mapped[str] = mapped_column(String(64), nullable=False)
    entity_key: Mapped[str] = mapped_column(String(128), nullable=False, index=True)
    payload: Mapped[dict | None] = mapped_column(JSON, nullable=True)
    priority: Mapped[int] = mapped_column(Integer, default=50)
    status: Mapped[str] = mapped_column(String(32), default="pending")
    next_run_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    locked_at: Mapped[datetime | None] = mapped_column(DateTime, nullable=True)
    attempts: Mapped[int] = mapped_column(Integer, default=0)
    last_error: Mapped[str | None] = mapped_column(Text, nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow, onupdate=utcnow)


class FetchLog(Base):
    __tablename__ = "fetch_logs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    task_type: Mapped[str] = mapped_column(String(64), default="")
    entity_key: Mapped[str] = mapped_column(String(128), default="", index=True)
    success: Mapped[bool] = mapped_column(Boolean, default=False)
    error: Mapped[str | None] = mapped_column(Text, nullable=True)
    http_status: Mapped[int | None] = mapped_column(Integer, nullable=True)
    duration_ms: Mapped[int] = mapped_column(Integer, default=0)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow, index=True)


class AppState(Base):
    __tablename__ = "app_state"

    key: Mapped[str] = mapped_column(String(64), primary_key=True)
    value: Mapped[str] = mapped_column(Text, default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow, onupdate=utcnow)


class ExportFile(Base):
    __tablename__ = "export_files"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=utcnow)
    format: Mapped[str] = mapped_column(String(16), default="xlsx")
    path: Mapped[str] = mapped_column(Text, default="")
    purchases: Mapped[int] = mapped_column(Integer, default=0)
    plans: Mapped[int] = mapped_column(Integer, default=0)
    note: Mapped[str] = mapped_column(Text, default="")
