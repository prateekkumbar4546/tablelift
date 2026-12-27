"""TableLift backend: PDF-to-Excel micro-SaaS + ChatGPT plugin host.

Run locally from the project root:
    .venv/bin/uvicorn src.main:app --reload --port 8000

Endpoints:
    GET  /health                          liveness check
    GET  /                                landing page (informational pricing; Stripe buttons live HERE, never in ChatGPT)
    POST /convert                         multipart PDF upload -> xlsx/csv/tsv/json download
    POST /billing/checkout                create a Stripe Checkout Session for Pro
    POST /waitlist                        join the Pro launch waitlist (pre-billing demand capture)
    POST /billing/webhook                 Stripe webhook (provisions / revokes Pro)
    GET  /billing/status?email=           account tier + quota (for the site)
    GET  /.well-known/openai-apps-challenge  domain verification for the plugin's MCP URL
    /mcp                                  MCP streamable-HTTP endpoint (what the ChatGPT plugin calls)
"""
from __future__ import annotations

import os
import re
import time
import uuid
from collections import defaultdict, deque

from fastapi import FastAPI, File, Form, Header, HTTPException, Query, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, Response
from fastapi.templating import Jinja2Templates

from . import accounts, ai_extractor, analytics, auth, stripe_billing, waitlist
from .accounts import AIQuotaError, QuotaExceededError
from .ai_extractor import AIDisabledError, AIExtractionError, convert_pdf_ai
from .converter import (
    InvalidPDFError,
    PageLimitError,
    ScannedPDFError,
    convert_pdf,
    count_pages,
)
from .pdf_tool import mcp

APP_VERSION = "0.2.0"
CHALLENGE_TOKEN = os.environ.get("OPENAI_APPS_CHALLENGE_TOKEN", "")

app = FastAPI(title="TableLift", version=APP_VERSION)
templates = Jinja2Templates(directory=os.path.join(os.path.dirname(__file__), "templates"))

# The ChatGPT plugin talks to the MCP tool over HTTPS here.
app.mount("/mcp", mcp.streamable_http_app())

MAX_UPLOAD_BYTES = int(os.environ.get("MAX_UPLOAD_MB", "25")) * 1024 * 1024
_RATE_LIMITS = {"/convert": int(os.environ.get("RATE_LIMIT_CONVERT_PER_MINUTE", "30"))}
_RATE_DEFAULT = int(os.environ.get("RATE_LIMIT_PER_MINUTE", "120"))
_hits: dict[str, deque] = defaultdict(deque)


@app.middleware("http")
async def guardrails(request: Request, call_next):
    """Security headers, request IDs, and per-IP rate limiting.

    In-memory limiter: correct for the single-instance deployment this
    product ships as; move to a shared store before scaling out.
    """
    path = request.url.path
    if path not in ("/health", "/healthz", "/readyz"):
        limit = _RATE_LIMITS.get(path, _RATE_DEFAULT)
        key = f"{request.client.host if request.client else 'unknown'}:{path}"
        now = time.time()
        window = _hits[key]
        while window and window[0] < now - 60:
            window.popleft()
        if len(window) >= limit:
            return JSONResponse(
                status_code=429,
                content={"detail": "Too many requests. Please wait a minute and try again."},
                headers={"Retry-After": "60"},
            )
        window.append(now)
    response = await call_next(request)
    response.headers["X-Request-ID"] = uuid.uuid4().hex[:16]
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
    return response


def _require_auth(request: Request, email: str) -> None:
    """In AUTH_MODE=token, the caller must hold a token minted for this email."""
    if auth.auth_mode() != "token":
        return
    header = request.headers.get("authorization", "")
    token = header[7:] if header.lower().startswith("bearer ") else ""
    if not token or not auth.verify_token(token, email):
        raise HTTPException(
            status_code=401,
            detail="A valid account token is required. Sign in and try again.",
        )


@app.get("/health")
def health():
    return {"ok": True, "service": "tablelift", "version": APP_VERSION}


@app.get("/healthz")
def healthz():
    return {"ok": True}


@app.get("/readyz")
def readyz():
    """Readiness: data dir writable + config summary (no secret values)."""
    try:
        os.makedirs(accounts.DATA_DIR, exist_ok=True)
        probe = os.path.join(accounts.DATA_DIR, ".readyz")
        with open(probe, "w", encoding="utf-8") as fh:
            fh.write("ok")
        os.remove(probe)
        storage_ok = True
    except OSError:
        storage_ok = False
    body = {
        "ok": storage_ok,
        "storage_writable": storage_ok,
        "billing_configured": stripe_billing.is_configured(),
        "ai_configured": ai_extractor.ai_enabled(),
        "auth_mode": auth.auth_mode(),
    }
    return JSONResponse(status_code=200 if storage_ok else 503, content=body)


@app.get("/privacy", response_class=HTMLResponse)
def privacy(request: Request):
    return templates.TemplateResponse(request, "privacy.html", {})


@app.get("/terms", response_class=HTMLResponse)
def terms(request: Request):
    return templates.TemplateResponse(request, "terms.html", {})


@app.get("/sitemap.xml")
def sitemap():
    base = os.environ.get("BASE_URL", "http://localhost:8000").rstrip("/")
    urls = "".join(f"<url><loc>{base}{path}</loc></url>"
                   for path in ("/", "/privacy", "/terms"))
    return Response(
        content=f'<?xml version="1.0" encoding="UTF-8"?>'
                f'<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">{urls}</urlset>',
        media_type="application/xml",
    )


@app.get("/", response_class=HTMLResponse)
def landing(request: Request):
    return templates.TemplateResponse(
        request,
        "index.html",
        {"billing_configured": stripe_billing.is_configured()},
    )


@app.get("/robots.txt")
def robots():
    # AEO: let Meta's search indexer (meta-webindexer) cite TableLift in
    # Meta AI answers. Verified against Meta's published crawler docs.
    return Response(
        content="User-agent: meta-webindexer\nAllow: /\n\nUser-agent: *\nAllow: /\n",
        media_type="text/plain",
    )


@app.get("/.well-known/openai-apps-challenge")
def openai_domain_challenge():
    # OpenAI issues a token per domain when you register the production MCP URL.
    # Paste it into OPENAI_APPS_CHALLENGE_TOKEN and this endpoint serves it.
    if not CHALLENGE_TOKEN:
        raise HTTPException(status_code=404, detail="Domain verification not configured yet.")
    return Response(content=CHALLENGE_TOKEN, media_type="text/plain")


def _resolve_email(header_email: str | None, form_email: str | None) -> str:
    email = (header_email or form_email or "").strip()
    if not email:
        raise HTTPException(
            status_code=400,
            detail="Email is required (X-Account-Email header or 'email' field) for the free tier quota.",
        )
    return email


@app.post("/convert")
async def convert(
    request: Request,
    file: UploadFile = File(...),
    email: str | None = Form(None),
    x_account_email: str | None = Header(None, alias="X-Account-Email"),
    output_format: str = Query("xlsx", pattern="^(xlsx|csv|tsv|json)$"),
):
    """Upload a PDF, get back a spreadsheet.

    Free tier: 50 pages/month, 5 files/day, 10 pages/file.
    """
    user_email = _resolve_email(x_account_email, email)
    _require_auth(request, user_email)

    pdf_bytes = await file.read()
    if not pdf_bytes:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")
    if len(pdf_bytes) > MAX_UPLOAD_BYTES:
        raise HTTPException(
            status_code=413,
            detail=f"File is larger than {MAX_UPLOAD_BYTES // (1024 * 1024)} MB.",
        )

    # Page count first, so quota + page-limit checks run before extraction.
    try:
        n_pages = count_pages(pdf_bytes)
    except InvalidPDFError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    try:
        acct = accounts.check_quota(user_email, n_pages)
    except QuotaExceededError as exc:
        raise HTTPException(status_code=429, detail=str(exc))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    _, page_cap = accounts.tier_limits(acct)
    ai_used = False
    try:
        file_bytes, ext, pages, tables = convert_pdf(
            pdf_bytes, max_pages=page_cap, output_format=output_format
        )
    except ScannedPDFError as exc:
        # Scanned / image-only PDF: fall back to AI extraction when configured.
        if not ai_extractor.ai_enabled():
            raise HTTPException(status_code=422, detail=str(exc))
        try:
            included_fit, overage_fit = accounts.check_ai_quota(user_email, n_pages)
        except AIQuotaError as qexc:
            raise HTTPException(status_code=402, detail=str(qexc))
        try:
            file_bytes, ext, pages, tables = convert_pdf_ai(
                pdf_bytes, max_pages=page_cap, output_format=output_format
            )
        except AIDisabledError as dexc:
            raise HTTPException(status_code=503, detail=str(dexc))
        except AIExtractionError as aexc:
            raise HTTPException(status_code=502, detail=str(aexc))
        # Record only after success: failed model calls never burn quota.
        accounts.record_ai_usage(user_email, included_fit, overage_fit)
        ai_used = True
    except (InvalidPDFError, PageLimitError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception:
        raise HTTPException(status_code=500, detail="Conversion failed. Please try a different file.")

    # Success only past this point: now record quota + analytics.
    accounts.record_conversion(user_email, pages)
    analytics.track("conversion_completed", user_email, pages=pages,
                    tables=tables, format=ext, ai=ai_used,
                    plan="pro" if acct.is_pro else "free")
    stem = os.path.splitext(file.filename or "document")[0] or "document"
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem)[:80] or "document"
    filename = f"{stem}.{ext}"
    media = {
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "csv": "text/csv",
        "tsv": "text/tab-separated-values",
        "json": "application/json",
    }[ext]

    if ext == "json":
        return JSONResponse(content={
            "filename": filename,
            "pages": pages,
            "tables_extracted": tables,
            "data": file_bytes.decode("utf-8"),
        })

    return Response(
        content=file_bytes,
        media_type=media,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Pages": str(pages),
            "X-Tables": str(tables),
            "X-AI-Extracted": "true" if ai_used else "false",
        },
    )


@app.post("/billing/checkout")
async def billing_checkout(request: Request):
    """Start a Stripe Checkout Session for the Pro subscription. Website only."""
    if not stripe_billing.is_configured():
        raise HTTPException(
            status_code=503,
            detail="Billing is not configured yet (STRIPE_SECRET_KEY / STRIPE_PRICE_ID).",
        )
    body = await request.json()
    email = (body.get("email") or "").strip()
    if "@" not in email:
        raise HTTPException(status_code=400, detail="A valid email is required.")
    try:
        url = stripe_billing.create_checkout_session(email)
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Could not start checkout: {exc}")
    analytics.track("checkout_started", email)
    return {"url": url}


@app.post("/waitlist")
async def join_waitlist(request: Request):
    """Capture Pro demand while billing is not configured yet.

    Stores the email only; no message is sent. Launch notification is a
    deliberate operator action, never an automatic signup side effect.
    """
    body = await request.json()
    email = (body.get("email") or "").strip()
    source = (body.get("source") or "landing").strip()
    pages_per_month = (body.get("pages_per_month") or "unknown").strip()
    try:
        result = waitlist.join(email, source=source,
                               pages_per_month=pages_per_month)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    if not result["already"]:
        analytics.track("waitlist_joined", email, source=source[:40],
                        pages_per_month=pages_per_month)
    return result


@app.post("/billing/webhook")
async def billing_webhook(request: Request):
    """Stripe webhook: provisions Pro on successful checkout, revokes on cancel."""
    payload = await request.body()
    sig = request.headers.get("stripe-signature", "")
    try:
        event = stripe_billing.verify_webhook_event(payload, sig)
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid webhook signature.")

    etype = event.get("type", "")
    data = event.get("data", {}).get("object", {}) or {}

    if etype == "checkout.session.completed":
        email = data.get("customer_email") or data.get("customer_details", {}).get("email")
        customer = data.get("customer")
        if email:
            accounts.set_pro(email, stripe_customer_id=customer)
            analytics.track("subscription_activated", email)
    elif etype == "customer.subscription.deleted":
        customer = data.get("customer")
        if customer:
            # Find the account by stripe customer id and downgrade.
            from .accounts import _load_store, _norm  # local import: internal helper

            for key, raw in _load_store().items():
                if raw.get("stripe_customer_id") == customer:
                    accounts.cancel_pro(_norm(key))
                    break

    return {"received": True}


@app.get("/billing/status")
def billing_status(request: Request, email: str = Query(...)):
    _require_auth(request, email)
    try:
        acct = accounts.get_account(email)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    remaining, cap = accounts.remaining_today(email)
    _, page_cap = accounts.tier_limits(acct)
    status = {
        "email": acct.email,
        "plan": "pro" if acct.is_pro else "free",
        "conversions_remaining_today": remaining,
        "conversions_per_day": cap,
        "max_pages_per_file": page_cap,
        "ai_configured": ai_extractor.ai_enabled(),
    }
    status.update(accounts.page_status(email))
    status.update(accounts.ai_status(email))
    return status
