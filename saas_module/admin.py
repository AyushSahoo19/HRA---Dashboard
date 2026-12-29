"""
saas_module/admin.py
====================
Owner Admin Panel Blueprint (/admin, /api/admin/users, /api/admin/grant, /api/admin/revoke).
Allows the platform owner to inspect all registered users, check subscription expiry dates,
and manually activate/extend Monthly or Yearly plans (e.g. for offline NEFT/PO payments).
"""

from __future__ import annotations

from datetime import datetime, timedelta, timezone
from flask import Blueprint, jsonify, redirect, render_template, request

from .auth import get_active_subscription, get_current_user
from .db import AnalysisHistory, PLANS, Subscription, User, get_session

admin_bp = Blueprint("saas_admin", __name__)


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _require_admin():
    user = get_current_user()
    if not user or user.role != "admin":
        return None
    return user


@admin_bp.route("/admin", methods=["GET"])
def admin_panel():
    admin = _require_admin()
    if not admin:
        return redirect("/login")
    return render_template("admin.html", user=admin, plans=PLANS)


@admin_bp.route("/api/admin/users", methods=["GET"])
def api_admin_users():
    if not _require_admin():
        return jsonify({"error": "Admin access required."}), 403

    sess = get_session()
    try:
        users = sess.query(User).order_by(User.created_at.desc()).all()
        out = []
        for u in users:
            sub = get_active_subscription(u.id)
            run_count = sess.query(AnalysisHistory).filter(AnalysisHistory.user_id == u.id).count()
            out.append({
                "id":         u.id,
                "full_name":  u.full_name,
                "email":      u.email,
                "mine_name":  u.mine_name or "—",
                "role":       u.role,
                "created_at": u.created_at.strftime("%Y-%m-%d"),
                "runs":       run_count,
                "plan_type":  sub.plan_type if sub else "none",
                "expires_at": sub.expires_at.strftime("%Y-%m-%d") if sub else "—",
                "is_active":  u.role == "admin" or sub is not None,
            })
        return jsonify({"users": out})
    finally:
        sess.close()


@admin_bp.route("/api/admin/grant", methods=["POST"])
def api_admin_grant():
    if not _require_admin():
        return jsonify({"error": "Admin access required."}), 403

    body = request.get_json(silent=True) or {}
    user_id = body.get("user_id")
    plan_code = (body.get("plan") or "monthly").strip().lower()
    if not user_id or plan_code not in PLANS:
        return jsonify({"error": "Valid user_id and plan ('monthly' or 'yearly') required."}), 400

    plan = PLANS[plan_code]
    now = _utc_now()
    sess = get_session()
    try:
        target = sess.query(User).filter(User.id == int(user_id)).first()
        if not target:
            return jsonify({"error": "User not found."}), 404

        current = (
            sess.query(Subscription)
            .filter(
                Subscription.user_id == target.id,
                Subscription.status == "active",
                Subscription.expires_at > now,
            )
            .order_by(Subscription.expires_at.desc())
            .first()
        )
        start_base = current.expires_at if current else now
        expires_at = start_base + timedelta(days=plan["duration_days"])

        sess.add(Subscription(
            user_id=target.id,
            plan_type=plan_code,
            status="active",
            amount_inr=plan["price_inr"],
            razorpay_order_id="admin_manual_grant",
            razorpay_payment_id="admin_manual_grant",
            starts_at=now,
            expires_at=expires_at,
        ))
        sess.commit()
        return jsonify({"status": "granted", "expires_at": expires_at.strftime("%Y-%m-%d")})
    finally:
        sess.close()


@admin_bp.route("/api/admin/revoke", methods=["POST"])
def api_admin_revoke():
    if not _require_admin():
        return jsonify({"error": "Admin access required."}), 403

    body = request.get_json(silent=True) or {}
    user_id = body.get("user_id")
    if not user_id:
        return jsonify({"error": "user_id required."}), 400

    sess = get_session()
    try:
        subs = (
            sess.query(Subscription)
            .filter(Subscription.user_id == int(user_id), Subscription.status == "active")
            .all()
        )
        for s in subs:
            s.status = "revoked"
        sess.commit()
        return jsonify({"status": "revoked", "count": len(subs)})
    finally:
        sess.close()
