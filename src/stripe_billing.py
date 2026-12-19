"""Stripe billing wiring. ALL secrets come from environment variables, never
hardcode keys here or anywhere else in this repo.

Required env vars (see .env.example):
    STRIPE_SECRET_KEY      sk_live_... / sk_test_...
    STRIPE_PRICE_ID        price_...  (the recurring Pro price)
    STRIPE_WEBHOOK_SECRET  whsec_...  (from the webhook endpoint in the Stripe dashboard)
    BASE_URL               e.g. https://tablelift.example.com (used for redirect URLs)
"""
from __future__ import annotations

import os

STRIPE_SECRET_KEY = os.environ.get("STRIPE_SECRET_KEY", "")
STRIPE_PRICE_ID = os.environ.get("STRIPE_PRICE_ID", "")
STRIPE_WEBHOOK_SECRET = os.environ.get("STRIPE_WEBHOOK_SECRET", "")
BASE_URL = os.environ.get("BASE_URL", "http://localhost:8000").rstrip("/")


def is_configured() -> bool:
    return bool(STRIPE_SECRET_KEY and STRIPE_PRICE_ID)


def _stripe():
    if not STRIPE_SECRET_KEY:
        raise RuntimeError(
            "Stripe is not configured: set STRIPE_SECRET_KEY (and STRIPE_PRICE_ID) "
            "in the environment. See .env.example."
        )
    import stripe

    stripe.api_key = STRIPE_SECRET_KEY
    return stripe


def create_checkout_session(email: str) -> str:
    """Create a Stripe Checkout Session for the Pro subscription. Returns the URL."""
    stripe = _stripe()
    if not STRIPE_PRICE_ID:
        raise RuntimeError("STRIPE_PRICE_ID is not set in the environment.")
    session = stripe.checkout.Session.create(
        mode="subscription",
        customer_email=email,
        line_items=[{"price": STRIPE_PRICE_ID, "quantity": 1}],
        success_url=f"{BASE_URL}/?upgraded=1&email={{CHECKOUT_SESSION_ID}}",
        cancel_url=f"{BASE_URL}/#pricing",
        metadata={"product": "tablelift-pro"},
    )
    return session.url


def verify_webhook_event(payload: bytes, sig_header: str):
    """Verify the Stripe webhook signature. Raises on failure. Returns the Event."""
    stripe = _stripe()
    if not STRIPE_WEBHOOK_SECRET:
        raise RuntimeError("STRIPE_WEBHOOK_SECRET is not set in the environment.")
    return stripe.Webhook.construct_event(payload, sig_header, STRIPE_WEBHOOK_SECRET)
