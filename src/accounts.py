"""Email-based accounts with free/pro tiers.

STUB AUTH WARNING: identity here is just the email the caller claims
(header ``X-Account-Email`` or the ``email`` field). That is fine for v1
local testing, but before real launch replace it with real auth
(e.g. Clerk, Auth0, or signed session cookies), otherwise anyone can
claim to be a paying user by typing their email.
"""
from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass, field
from datetime import date

# Free tier limits: enforced uniformly by the API and the MCP tool.
FREE_CONVERSIONS_PER_DAY = 5
FREE_MAX_PAGES_PER_FILE = 10

# Pro tier limits.
PRO_CONVERSIONS_PER_DAY = 500
PRO_MAX_PAGES_PER_FILE = 200

# Page-based monthly allowances are the pricing meter. The daily file
# caps above stay as abuse guards, but they no longer define value:
# file-only metering let a Pro account convert 500 files of 200 pages
# a day (100,000 pages a day) for the same $9 as a 20-page account.
# Free gets enough pages to judge real documents, Pro gets 20x that,
# and the AI allowance below is a subset of the Pro page allowance.
# All values are env-overridable so repricing is a config change.
FREE_MONTHLY_PAGES = int(os.environ.get("FREE_MONTHLY_PAGES", "50"))
PRO_MONTHLY_PAGES = int(os.environ.get("PRO_MONTHLY_PAGES", "1000"))

# AI extraction (scanned PDFs): metered per calendar month, Pro-only by default.
# Defaults implement the proposed "Pro stays $9, 200 AI pages/mo included" option;
# all values are env-overridable so a different pricing choice is a config change.
AI_FREE_MONTHLY_PAGES = int(os.environ.get("AI_FREE_MONTHLY_PAGES", "0"))
AI_PRO_MONTHLY_PAGES = int(os.environ.get("AI_PRO_MONTHLY_PAGES", "200"))
AI_OVERAGE_USD_PER_PAGE = float(os.environ.get("AI_OVERAGE_USD_PER_PAGE", "0.02"))
# "block" (default): pages beyond the included allowance are refused.
# "meter":  overages are allowed and counted for later billing (Stripe
#           usage-based billing is still TODO: see README).
AI_OVERAGE_MODE = os.environ.get("AI_OVERAGE_MODE", "block").strip().lower()

DATA_DIR = os.environ.get("DATA_DIR", os.path.join(os.path.dirname(__file__), "..", "data"))
STORE_PATH = os.path.join(DATA_DIR, "accounts.json")


class QuotaExceededError(ValueError):
    """Raised when an account is over its daily conversion quota."""


class AIQuotaError(ValueError):
    """Raised when AI extraction isn't available to the account (not Pro,
    or monthly AI page allowance used up)."""


@dataclass
class Account:
    email: str
    is_pro: bool = False
    stripe_customer_id: str | None = None
    usage: dict = field(default_factory=dict)  # {"2026-10-02": 3}
    page_usage: dict = field(default_factory=dict)  # {"2026-10": 42}
    ai_usage: dict = field(default_factory=dict)  # {"2026-10": included_pages_used}
    ai_overage: dict = field(default_factory=dict)  # {"2026-10": overage_pages_used}


def _load_store() -> dict:
    try:
        with open(STORE_PATH, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _save_store(store: dict) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    tmp = STORE_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(store, fh, indent=2)
    os.replace(tmp, STORE_PATH)


def _norm(email: str) -> str:
    return (email or "").strip().lower()


def get_account(email: str) -> Account:
    key = _norm(email)
    if not key or "@" not in key:
        raise ValueError("A valid email address is required.")
    store = _load_store()
    raw = store.get(key)
    if raw is None:
        acct = Account(email=key)
        store[key] = asdict(acct)
        _save_store(store)
        return acct
    return Account(
        email=raw["email"],
        is_pro=bool(raw.get("is_pro")),
        stripe_customer_id=raw.get("stripe_customer_id"),
        usage=raw.get("usage") or {},
        page_usage=raw.get("page_usage") or {},
        ai_usage=raw.get("ai_usage") or {},
        ai_overage=raw.get("ai_overage") or {},
    )


def _persist(acct: Account) -> None:
    store = _load_store()
    store[_norm(acct.email)] = asdict(acct)
    _save_store(store)


def tier_limits(acct: Account) -> tuple[int, int]:
    """Returns (conversions_per_day, max_pages_per_file) for the account's tier."""
    if acct.is_pro:
        return PRO_CONVERSIONS_PER_DAY, PRO_MAX_PAGES_PER_FILE
    return FREE_CONVERSIONS_PER_DAY, FREE_MAX_PAGES_PER_FILE


def check_quota(email: str, n_pages: int) -> Account:
    """Enforce quota + page limit WITHOUT recording. Raises on violation.

    Callers record with record_conversion() only after a successful
    conversion, so failed/scanned/invalid uploads never burn quota.
    """
    acct = get_account(email)
    daily_cap, page_cap = tier_limits(acct)

    if n_pages > page_cap:
        plan = "Pro" if acct.is_pro else "Free"
        raise QuotaExceededError(
            f"This PDF has {n_pages} pages, over the {plan} plan's "
            f"{page_cap}-page limit per file."
        )

    today = date.today().isoformat()
    used = int(acct.usage.get(today, 0))
    if used >= daily_cap:
        plan = "Pro" if acct.is_pro else "Free"
        raise QuotaExceededError(
            f"Daily limit reached ({used}/{daily_cap} conversions on the {plan} plan). "
            f"Try again tomorrow."
        )

    monthly_cap = monthly_page_cap(acct)
    pages_used = int((acct.page_usage or {}).get(_month_key(), 0))
    if pages_used + n_pages > monthly_cap:
        plan = "Pro" if acct.is_pro else "Free"
        remaining = max(monthly_cap - pages_used, 0)
        raise QuotaExceededError(
            f"Monthly page allowance reached ({pages_used}/{monthly_cap} pages "
            f"on the {plan} plan, {remaining} left). This file has {n_pages} "
            f"pages. The allowance resets on the 1st."
        )

    return acct


def record_conversion(email: str, n_pages: int = 1) -> Account:
    """Record one successful conversion and the pages it consumed."""
    acct = get_account(email)
    today = date.today().isoformat()
    acct.usage[today] = int(acct.usage.get(today, 0)) + 1
    month = _month_key()
    acct.page_usage[month] = (
        int((acct.page_usage or {}).get(month, 0)) + max(int(n_pages), 0)
    )
    _persist(acct)
    return acct


def monthly_page_cap(acct: Account) -> int:
    """Monthly page allowance for the account's tier."""
    return PRO_MONTHLY_PAGES if acct.is_pro else FREE_MONTHLY_PAGES


def page_status(email: str) -> dict:
    """Monthly page metering snapshot for display (e.g. /billing/status)."""
    acct = get_account(email)
    cap = monthly_page_cap(acct)
    used = int((acct.page_usage or {}).get(_month_key(), 0))
    return {
        "pages_per_month": cap,
        "pages_used_this_month": used,
        "pages_remaining_this_month": max(cap - used, 0),
    }


def check_and_record(email: str, n_pages: int) -> Account:
    """Legacy combined check+record (kept for compatibility)."""
    check_quota(email, n_pages)
    return record_conversion(email, n_pages)


def remaining_today(email: str) -> tuple[int, int]:
    """Returns (remaining_conversions, daily_cap) for display purposes."""
    acct = get_account(email)
    daily_cap, _ = tier_limits(acct)
    used = int(acct.usage.get(date.today().isoformat(), 0))
    return max(daily_cap - used, 0), daily_cap


def set_pro(email: str, stripe_customer_id: str | None = None) -> Account:
    acct = get_account(email)
    acct.is_pro = True
    if stripe_customer_id:
        acct.stripe_customer_id = stripe_customer_id
    _persist(acct)
    return acct


def cancel_pro(email: str) -> Account:
    acct = get_account(email)
    acct.is_pro = False
    _persist(acct)
    return acct


def _month_key() -> str:
    return date.today().strftime("%Y-%m")


def ai_included_cap(acct: Account) -> int:
    """Monthly included AI pages for the account's tier."""
    return AI_PRO_MONTHLY_PAGES if acct.is_pro else AI_FREE_MONTHLY_PAGES


def ai_status(email: str) -> dict:
    """AI-page metering snapshot for display (e.g. /billing/status)."""
    acct = get_account(email)
    month = _month_key()
    included_cap = ai_included_cap(acct)
    included_used = int((acct.ai_usage or {}).get(month, 0))
    overage_used = int((acct.ai_overage or {}).get(month, 0))
    return {
        "ai_enabled_for_account": acct.is_pro or included_cap > 0,
        "ai_included_monthly": included_cap,
        "ai_included_used_this_month": included_used,
        "ai_included_remaining": max(included_cap - included_used, 0),
        "ai_overage_pages_this_month": overage_used,
        "ai_overage_usd_per_page": AI_OVERAGE_USD_PER_PAGE,
        "ai_overage_usd_accrued": round(overage_used * AI_OVERAGE_USD_PER_PAGE, 4),
        "ai_overage_mode": AI_OVERAGE_MODE,
    }


def check_and_record_ai(email: str, n_pages: int) -> tuple[Account, int]:
    """Enforce the monthly AI-page allowance and record usage.

    Returns (account, overage_pages). Overage pages are allowed and metered
    only when AI_OVERAGE_MODE=meter; otherwise exceeding the included
    allowance raises AIQuotaError.
    """
    included_fit, overage = check_ai_quota(email, n_pages)
    acct = record_ai_usage(email, included_fit, overage)
    return acct, overage


def check_ai_quota(email: str, n_pages: int) -> tuple[int, int]:
    """Check the monthly AI-page allowance WITHOUT recording usage.

    Returns (included_pages, overage_pages) the request would consume.
    Raises AIQuotaError when the account has no AI allowance or it is used
    up (in block mode). Callers must call record_ai_usage() only after the
    AI extraction succeeds, so failed model calls never burn quota.
    """
    acct = get_account(email)
    included_cap = ai_included_cap(acct)
    if included_cap <= 0:
        raise AIQuotaError(
            "AI extraction for scanned PDFs is available on the Pro plan."
        )

    month = _month_key()
    used = int((acct.ai_usage or {}).get(month, 0))

    if used >= included_cap:
        included_fit, overage = 0, n_pages
    elif used + n_pages > included_cap:
        included_fit = included_cap - used
        overage = n_pages - included_fit
    else:
        included_fit, overage = n_pages, 0

    if overage > 0 and AI_OVERAGE_MODE != "meter":
        raise AIQuotaError(
            f"Monthly AI page allowance used up ({used}/{included_cap} pages). "
            f"It resets on the 1st."
        )
    return included_fit, overage


def record_ai_usage(email: str, included_pages: int, overage_pages: int) -> Account:
    """Persist AI-page usage after a successful extraction."""
    acct = get_account(email)
    month = _month_key()
    acct.ai_usage[month] = int((acct.ai_usage or {}).get(month, 0)) + included_pages
    if overage_pages > 0:
        acct.ai_overage[month] = (
            int((acct.ai_overage or {}).get(month, 0)) + overage_pages
        )
    _persist(acct)
    return acct
