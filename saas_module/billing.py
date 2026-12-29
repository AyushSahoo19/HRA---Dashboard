"""
saas_module/billing.py
======================
Monthly (₹449/mo) & Yearly (₹3,999/yr) Subscription Paywall & Razorpay Integration:
  - GET  /pricing                   -> Subscription paywall page
  - POST /api/billing/create-order  -> Creates Razorpay Order (or local demo order if keys unset)
  - POST /api/billing/verify-payment-> Verifies Razorpay HMAC-SHA256 signature & activates plan
  - POST /api/billing/webhook       -> Verifies Razorpay X-Razorpay-Signature webhook events
"""

from __future__ import annotations

import hashlib
import hmac
import os
import uuid
from datetime import datetime, timedelta, timezone

import requests
from flask import Blueprint, jsonify, redirect, render_template, request

from .auth import get_active_subscription, get_current_user, has_active_access
from .db import PLANS, Subscription, get_session

billing_bp = Blueprint("saas_billing", __name__)


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _razorpay_keys() -> tuple[str, str]:
    return (
        (os.environ.get("RAZORPAY_KEY_ID") or "").strip(),
        (os.environ.get("RAZORPAY_KEY_SECRET") or "").strip(),
    )


def _activate_subscription(
    user_id: int,
    plan_code: str,
    order_id: str,
    payment_id: str,
) -> Subscription:
    plan = PLANS[plan_code]
    now = _utc_now()

    sess = get_session()
    try:
        # Extend from existing expiry if user is renewing early
        current = (
            sess.query(Subscription)
            .filter(
                Subscription.user_id == user_id,
                Subscription.status == "active",
                Subscription.expires_at > now,
            )
            .order_by(Subscription.expires_at.desc())
            .first()
        )
        start_base = current.expires_at if current else now
        expires_at = start_base + timedelta(days=plan["duration_days"])

        sub = Subscription(
            user_id=user_id,
            plan_type=plan_code,
            status="active",
            amount_inr=plan["price_inr"],
            razorpay_order_id=order_id,
            razorpay_payment_id=payment_id,
            starts_at=now,
            expires_at=expires_at,
        )
        sess.add(sub)
        sess.commit()
        sess.refresh(sub)
        return sub
    finally:
        sess.close()


@billing_bp.route("/pricing", methods=["GET"])
def pricing_page():
    user = get_current_user()
    if not user:
        return redirect("/login")
    key_id, _ = _razorpay_keys()
    active_sub = get_active_subscription(user.id)
    return render_template(
        "pricing.html",
        user=user,
        active_sub=active_sub,
        has_access=has_active_access(user),
        plans=PLANS,
        razorpay_key_id=key_id,
        demo_mode=not bool(key_id),
    )


@billing_bp.route("/api/billing/create-order", methods=["POST"])
def create_order():
    user = get_current_user()
    if not user:
        return jsonify({"error": "Please log in to subscribe."}), 401

    body = request.get_json(silent=True) or {}
    plan_code = (body.get("plan") or "").strip().lower()
    if plan_code not in PLANS:
        return jsonify({"error": "Invalid plan selected. Choose 'monthly' or 'yearly'."}), 400

    plan = PLANS[plan_code]
    key_id, key_secret = _razorpay_keys()

    # Live / Test Razorpay Orders API when keys are configured
    if key_id and key_secret:
        try:
            resp = requests.post(
                "https://api.razorpay.com/v1/orders",
                auth=(key_id, key_secret),
                json={
                    "amount":   plan["amount_paise"],
                    "currency": "INR",
                    "receipt":  f"hra_{user.id}_{plan_code}_{uuid.uuid4().hex[:8]}",
                    "notes": {
                        "user_id":   str(user.id),
                        "email":     user.email,
                        "plan_code": plan_code,
                    },
                },
                timeout=12,
            )
            data = resp.json()
            if resp.status_code not in (200, 201):
                msg = (data.get("error") or {}).get("description") or "Razorpay order creation failed."
                return jsonify({"error": msg}), 502

            return jsonify({
                "mode":         "razorpay",
                "key_id":       key_id,
                "order_id":     data["id"],
                "amount_paise": data["amount"],
                "currency":     data["currency"],
                "plan":         plan,
                "prefill": {
                    "name":  user.full_name,
                    "email": user.email,
                },
            })
        except Exception as exc:
            return jsonify({"error": f"Unable to connect to Razorpay: {exc}"}), 502

    # Local Demo Mode (only active when RAZORPAY_KEY_ID is NOT configured)
    demo_order_id = f"order_demo_{uuid.uuid4().hex[:12]}"
    return jsonify({
        "mode":         "demo",
        "order_id":     demo_order_id,
        "amount_paise": plan["amount_paise"],
        "currency":     "INR",
        "plan":         plan,
    })


@billing_bp.route("/api/billing/verify-payment", methods=["POST"])
def verify_payment():
    user = get_current_user()
    if not user:
        return jsonify({"error": "Authentication required."}), 401

    body       = request.get_json(silent=True) or {}
    plan_code  = (body.get("plan") or "").strip().lower()
    order_id   = (body.get("razorpay_order_id") or "").strip()
    payment_id = (body.get("razorpay_payment_id") or "").strip()
    signature  = (body.get("razorpay_signature") or "").strip()

    if plan_code not in PLANS or not order_id:
        return jsonify({"error": "Missing plan or order details."}), 400

    key_id, key_secret = _razorpay_keys()

    if key_id and key_secret:
        if not payment_id or not signature:
            return jsonify({"error": "Missing Razorpay payment signature."}), 400
        expected = hmac.new(
            key_secret.encode("utf-8"),
            f"{order_id}|{payment_id}".encode("utf-8"),
            hashlib.sha256,
        ).hexdigest()
        if not hmac.compare_digest(expected, signature):
            return jsonify({"error": "Payment signature verification failed."}), 400
    else:
        # Demo mode verification (only when Razorpay keys are not set)
        if not order_id.startswith("order_demo_"):
            return jsonify({"error": "Invalid demo order ID."}), 400
        payment_id = payment_id or f"pay_demo_{uuid.uuid4().hex[:10]}"

    sub = _activate_subscription(user.id, plan_code, order_id, payment_id)
    return jsonify({
        "status":     "activated",
        "plan_type":  sub.plan_type,
        "expires_at": sub.expires_at.strftime("%Y-%m-%d"),
        "redirect":   "/",
    })


@billing_bp.route("/api/billing/webhook", methods=["POST"])
def razorpay_webhook():
    webhook_secret = (os.environ.get("RAZORPAY_WEBHOOK_SECRET") or "").strip()
    raw_body = request.get_data()
    received_sig = request.headers.get("X-Razorpay-Signature", "")

    if webhook_secret:
        expected = hmac.new(
            webhook_secret.encode("utf-8"),
            raw_body,
            hashlib.sha256,
        ).hexdigest()
        if not hmac.compare_digest(expected, received_sig):
            return jsonify({"error": "Invalid webhook signature"}), 400

    payload = request.get_json(silent=True) or {}
    event = payload.get("event", "")
    if event == "payment.captured":
        entity = ((payload.get("payload") or {}).get("payment") or {}).get("entity") or {}
        notes = entity.get("notes") or {}
        uid = notes.get("user_id")
        plan_code = notes.get("plan_code")
        order_id = entity.get("order_id", "")
        payment_id = entity.get("id", "")
        if uid and plan_code in PLANS:
            sess = get_session()
            try:
                already = sess.query(Subscription).filter(Subscription.razorpay_payment_id == payment_id).first()
            finally:
                sess.close()
            if not already:
                _activate_subscription(int(uid), plan_code, order_id, payment_id)

    return jsonify({"received": True}), 200
