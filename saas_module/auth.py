"""
saas_module/auth.py
===================
Authentication Blueprint (/login, /signup, /logout, /api/me, /api/history)
and subscription access helpers.
"""

from __future__ import annotations

import json
from datetime import datetime, timezone
from typing import Optional

from flask import Blueprint, jsonify, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from .db import AnalysisHistory, Subscription, User, get_session

auth_bp = Blueprint("saas_auth", __name__)


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def get_current_user() -> Optional[User]:
    uid = session.get("user_id")
    if not uid:
        return None
    sess = get_session()
    try:
        return sess.query(User).filter(User.id == uid).first()
    finally:
        sess.close()


def get_active_subscription(user_id: int) -> Optional[Subscription]:
    sess = get_session()
    try:
        now = _utc_now()
        return (
            sess.query(Subscription)
            .filter(
                Subscription.user_id == user_id,
                Subscription.status == "active",
                Subscription.expires_at > now,
            )
            .order_by(Subscription.expires_at.desc())
            .first()
        )
    finally:
        sess.close()


def has_active_access(user: Optional[User]) -> bool:
    """Admins always have full access; regular users require an active Monthly/Yearly plan."""
    if user is None:
        return False
    if user.role == "admin":
        return True
    return get_active_subscription(user.id) is not None


@auth_bp.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "GET":
        user = get_current_user()
        if user:
            return redirect("/" if has_active_access(user) else "/pricing")
        return render_template("login.html", error=None, email="")

    email = (request.form.get("email") or "").strip().lower()
    password = request.form.get("password") or ""

    if not email or not password:
        return render_template("login.html", error="Please enter both email and password.", email=email), 400

    sess = get_session()
    try:
        user = sess.query(User).filter(User.email == email).first()
        if not user or not check_password_hash(user.password_hash, password):
            return render_template("login.html", error="Invalid email or password.", email=email), 401
        session["user_id"] = user.id
        session.permanent = True
        can_access = user.role == "admin" or get_active_subscription(user.id) is not None
    finally:
        sess.close()

    return redirect("/" if can_access else "/pricing")


@auth_bp.route("/signup", methods=["GET", "POST"])
def signup():
    if request.method == "GET":
        user = get_current_user()
        if user:
            return redirect("/" if has_active_access(user) else "/pricing")
        return render_template("signup.html", error=None, form={})

    full_name = (request.form.get("full_name") or "").strip()
    mine_name = (request.form.get("mine_name") or "").strip()
    email     = (request.form.get("email") or "").strip().lower()
    password  = request.form.get("password") or ""
    form_data = {"full_name": full_name, "mine_name": mine_name, "email": email}

    if not full_name or not email or len(password) < 6:
        return render_template(
            "signup.html",
            error="Full name, valid email, and a password of at least 6 characters are required.",
            form=form_data,
        ), 400

    sess = get_session()
    try:
        if sess.query(User).filter(User.email == email).first():
            return render_template(
                "signup.html",
                error="An account with this email already exists. Please log in.",
                form=form_data,
            ), 409

        new_user = User(
            email=email,
            password_hash=generate_password_hash(password),
            full_name=full_name,
            mine_name=mine_name,
            role="user",
        )
        sess.add(new_user)
        sess.commit()
        session["user_id"] = new_user.id
        session.permanent = True
    finally:
        sess.close()

    # Paywall: new users go straight to Monthly/Yearly subscription checkout
    return redirect("/pricing")


@auth_bp.route("/logout", methods=["GET", "POST"])
def logout():
    session.clear()
    return redirect(url_for("saas_auth.login"))


@auth_bp.route("/api/me", methods=["GET"])
def api_me():
    user = get_current_user()
    if not user:
        return jsonify({"authenticated": False}), 401

    sub = get_active_subscription(user.id)
    return jsonify({
        "authenticated": True,
        "id":            user.id,
        "email":         user.email,
        "full_name":     user.full_name,
        "mine_name":     user.mine_name or "",
        "role":          user.role,
        "has_access":    user.role == "admin" or sub is not None,
        "subscription":  {
            "plan_type":  sub.plan_type,
            "status":     sub.status,
            "amount_inr": sub.amount_inr,
            "expires_at": sub.expires_at.strftime("%Y-%m-%d"),
        } if sub else None,
    })


@auth_bp.route("/api/history", methods=["GET"])
def api_history():
    user = get_current_user()
    if not user:
        return jsonify({"error": "Authentication required."}), 401
    if not has_active_access(user):
        return jsonify({"error": "Active subscription required."}), 402

    sess = get_session()
    try:
        rows = (
            sess.query(AnalysisHistory)
            .filter(AnalysisHistory.user_id == user.id)
            .order_by(AnalysisHistory.created_at.desc())
            .limit(30)
            .all()
        )
        items = []
        for r in rows:
            try:
                summary = json.loads(r.summary_json or "{}")
            except Exception:
                summary = {}
            items.append({
                "id":            r.id,
                "suite":         r.suite,
                "filename":      r.filename,
                "dataset_label": r.dataset_label,
                "summary":       summary,
                "created_at":    r.created_at.strftime("%Y-%m-%d %H:%M"),
            })
        return jsonify({"history": items})
    finally:
        sess.close()
