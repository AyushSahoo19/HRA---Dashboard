"""
saas_module/db.py
=================
SQLAlchemy database layer supporting:
  - Neon PostgreSQL (via DATABASE_URL env var in Cloud Run production)
  - Automatic local SQLite fallback (saas_local.db) for zero-config local dev

Models:
  - User: registered mine users & owner admin accounts
  - Subscription: Monthly (30d) & Yearly (365d) paid Razorpay or admin-granted plans
  - AnalysisHistory: per-user log of Gradient & Undulations runs
"""

from __future__ import annotations

import json
import os
from datetime import datetime, timezone
from typing import Any, Dict, Optional

from sqlalchemy import (
    Column,
    DateTime,
    ForeignKey,
    Integer,
    String,
    Text,
    create_engine,
    text,
)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker, scoped_session
from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_SQLITE_PATH = os.path.join(BASE_DIR, "saas_local.db")


def _load_local_dotenv() -> None:
    """Load key=value pairs from local .env / .env.local without overwriting real env vars."""
    for fname in (".env.local", ".env"):
        env_path = os.path.join(BASE_DIR, fname)
        if not os.path.isfile(env_path):
            continue
        try:
            with open(env_path, "r", encoding="utf-8") as fh:
                for raw_line in fh:
                    line = raw_line.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    if line.startswith("export "):
                        line = line[len("export "):].strip()
                    key, val = line.split("=", 1)
                    key = key.strip()
                    val = val.strip()
                    if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
                        val = val[1:-1]
                    if key:
                        os.environ.setdefault(key, val)
        except OSError:
            pass


_load_local_dotenv()

# Configurable Subscription Plans (INR)
MONTHLY_INR = int(os.environ.get("PLAN_MONTHLY_INR", "449"))
YEARLY_INR  = int(os.environ.get("PLAN_YEARLY_INR", "3999"))

PLANS: Dict[str, Dict[str, Any]] = {
    "monthly": {
        "code":         "monthly",
        "name":         "Monthly Plan",
        "price_inr":    MONTHLY_INR,
        "amount_paise": MONTHLY_INR * 100,
        "duration_days": 30,
        "billing_label": "per month",
        "badge":        "Flexible",
        "savings_note": "Full access for 30 days",
    },
    "yearly": {
        "code":         "yearly",
        "name":         "Yearly Plan",
        "price_inr":    YEARLY_INR,
        "amount_paise": YEARLY_INR * 100,
        "duration_days": 365,
        "billing_label": "per year",
        "badge":        "Best Value • Save 26%",
        "savings_note": f"Only ₹{round(YEARLY_INR / 12)}/month — save ₹{max(0, MONTHLY_INR * 12 - YEARLY_INR):,}/year",
    },
}

Base = declarative_base()


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


class User(Base):
    __tablename__ = "users"

    id            = Column(Integer, primary_key=True, autoincrement=True)
    email         = Column(String(255), unique=True, nullable=False, index=True)
    password_hash = Column(String(255), nullable=False)
    full_name     = Column(String(160), nullable=False)
    mine_name     = Column(String(200), nullable=True, default="")
    role          = Column(String(32), nullable=False, default="user")  # "user" | "admin"
    created_at    = Column(DateTime, nullable=False, default=_utc_now)

    subscriptions = relationship("Subscription", back_populates="user", cascade="all, delete-orphan")
    history       = relationship("AnalysisHistory", back_populates="user", cascade="all, delete-orphan")


class Subscription(Base):
    __tablename__ = "subscriptions"

    id                  = Column(Integer, primary_key=True, autoincrement=True)
    user_id             = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
    plan_type           = Column(String(32), nullable=False)  # "monthly" | "yearly"
    status              = Column(String(32), nullable=False, default="active")  # "active" | "expired" | "revoked"
    amount_inr          = Column(Integer, nullable=False, default=0)
    razorpay_order_id   = Column(String(128), nullable=True, index=True)
    razorpay_payment_id = Column(String(128), nullable=True, index=True)
    starts_at           = Column(DateTime, nullable=False, default=_utc_now)
    expires_at          = Column(DateTime, nullable=False)
    created_at          = Column(DateTime, nullable=False, default=_utc_now)

    user = relationship("User", back_populates="subscriptions")

    def is_currently_active(self) -> bool:
        return self.status == "active" and self.expires_at > _utc_now()


class AnalysisHistory(Base):
    __tablename__ = "analysis_history"

    id            = Column(Integer, primary_key=True, autoincrement=True)
    user_id       = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
    suite         = Column(String(32), nullable=False)  # "gradient" | "undulations"
    filename      = Column(String(255), nullable=False)
    dataset_label = Column(String(120), nullable=True, default="")
    summary_json  = Column(Text, nullable=True, default="{}")
    created_at    = Column(DateTime, nullable=False, default=_utc_now)

    user = relationship("User", back_populates="history")


def _normalize_db_url(raw_url: Optional[str]) -> str:
    if not raw_url or not raw_url.strip():
        return f"sqlite:///{DEFAULT_SQLITE_PATH}"
    url = raw_url.strip()
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    return url


_engine = None
_SessionFactory = None


def init_db(database_url: Optional[str] = None):
    """Initialize SQLAlchemy engine, create tables, and seed default Owner Admin."""
    global _engine, _SessionFactory
    url = _normalize_db_url(database_url or os.environ.get("DATABASE_URL"))

    connect_args = {"check_same_thread": False} if url.startswith("sqlite") else {}
    _engine = create_engine(
        url,
        pool_pre_ping=True,   # Crucial for Neon serverless Postgres auto-wake
        connect_args=connect_args,
    )
    _SessionFactory = scoped_session(sessionmaker(bind=_engine, autocommit=False, autoflush=False))
    Base.metadata.create_all(_engine)

    # Seed default Owner Admin if not present
    admin_email = (os.environ.get("ADMIN_EMAIL") or "admin@hra-dashboard.local").strip().lower()
    admin_pass  = os.environ.get("ADMIN_PASSWORD") or "Admin@12345"
    admin_name  = os.environ.get("ADMIN_NAME") or "Platform Owner"

    sess = _SessionFactory()
    try:
        existing = sess.query(User).filter(User.email == admin_email).first()
        if not existing:
            sess.add(User(
                email=admin_email,
                password_hash=generate_password_hash(admin_pass),
                full_name=admin_name,
                mine_name="Admin",
                role="admin",
            ))
            sess.commit()
    finally:
        sess.close()
    return _engine


def get_session():
    if _SessionFactory is None:
        init_db()
    return _SessionFactory()


def check_db_health() -> bool:
    try:
        sess = get_session()
        try:
            sess.execute(text("SELECT 1"))
            return True
        finally:
            sess.close()
    except Exception:
        return False


def record_analysis_history(
    user_id: int,
    suite: str,
    filename: str,
    dataset_label: str,
    summary: Dict[str, Any],
) -> None:
    try:
        sess = get_session()
        try:
            sess.add(AnalysisHistory(
                user_id=user_id,
                suite=suite,
                filename=filename,
                dataset_label=dataset_label or "",
                summary_json=json.dumps(summary),
            ))
            sess.commit()
        finally:
            sess.close()
    except Exception:
        pass
