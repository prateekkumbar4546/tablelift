"""Pro launch waitlist: capture demand while billing is not configured.

A visitor who clicks Upgrade before Stripe is live should not hit a dead
end. Joining stores only the email, join time, a short source tag, and an
optional expected-volume bucket (which page allowance would fit) in
``DATA_DIR/waitlist.json`` (single-instance JSON, same constraint as
accounts). No email is sent from here; notifying the list is a deliberate
operator action at launch, not an automatic side effect of signup.
"""
from __future__ import annotations

import json
import os
import re
import time

_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_MAX_SOURCE_LEN = 40
# Expected monthly volume, in the same page units the plans meter.
# Buckets, not free text, so demand can be counted without storing
# anything more precise than the visitor chose to share.
PAGES_PER_MONTH_BUCKETS = ("unknown", "under-50", "50-200", "200-1000",
                           "over-1000")


def _store_path() -> str:
    data_dir = os.environ.get(
        "DATA_DIR", os.path.join(os.path.dirname(__file__), "..", "data")
    )
    return os.path.join(data_dir, "waitlist.json")


def _load() -> list:
    try:
        with open(_store_path(), "r", encoding="utf-8") as fh:
            rows = json.load(fh)
        return rows if isinstance(rows, list) else []
    except (FileNotFoundError, json.JSONDecodeError):
        return []


def _save(rows: list) -> None:
    path = _store_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(rows, fh, indent=2)
    os.replace(tmp, path)


def join(email: str, source: str = "landing",
         pages_per_month: str = "unknown") -> dict:
    """Add an email to the waitlist. Returns position and duplicate flag.

    Raises ValueError for an invalid email or volume bucket. Re-joining
    with the same address (case-insensitive) is a no-op that returns the
    original position, so retries and double clicks never inflate the
    count or overwrite the first answer.
    """
    key = (email or "").strip().lower()
    if not _EMAIL_RE.match(key):
        raise ValueError("A valid email is required.")
    bucket = (pages_per_month or "unknown").strip().lower()
    if bucket not in PAGES_PER_MONTH_BUCKETS:
        raise ValueError("Unknown pages-per-month bucket.")
    rows = _load()
    for idx, row in enumerate(rows):
        if row.get("email") == key:
            return {"joined": True, "already": True, "position": idx + 1}
    rows.append(
        {
            "email": key,
            "joined_at": int(time.time()),
            "source": (source or "landing").strip()[:_MAX_SOURCE_LEN] or "landing",
            "pages_per_month": bucket,
        }
    )
    _save(rows)
    return {"joined": True, "already": False, "position": len(rows)}


def count() -> int:
    return len(_load())


def count_by_pages_bucket() -> dict:
    """Waitlist demand by expected monthly volume. Counts only, no emails."""
    counts = {bucket: 0 for bucket in PAGES_PER_MONTH_BUCKETS}
    for row in _load():
        bucket = row.get("pages_per_month", "unknown")
        counts[bucket if bucket in counts else "unknown"] += 1
    return counts
