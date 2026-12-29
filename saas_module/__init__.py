"""
saas_module
===========
Self-contained SaaS Authentication, Neon PostgreSQL / SQLite Database,
Monthly/Yearly Razorpay Subscription Paywall, and Owner Admin Panel.
"""

from .db import (
    init_db,
    get_session,
    User,
    Subscription,
    AnalysisHistory,
    PLANS,
    record_analysis_history,
)
from .auth import auth_bp, get_current_user, get_active_subscription, has_active_access
from .billing import billing_bp
from .admin import admin_bp

__all__ = [
    "init_db",
    "get_session",
    "User",
    "Subscription",
    "AnalysisHistory",
    "PLANS",
    "record_analysis_history",
    "auth_bp",
    "billing_bp",
    "admin_bp",
    "get_current_user",
    "get_active_subscription",
    "has_active_access",
]
