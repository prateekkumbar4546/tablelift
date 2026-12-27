"""AI extraction for scanned / image-only PDFs.

When a PDF has no extractable text, its pages are rendered to images and sent
to a vision-capable model through any OpenAI-compatible chat-completions
endpoint (OpenRouter, Together, etc.). The model returns tables as strict
JSON, which is converted into the same ``PageResult`` structures the text
pipeline produces, so xlsx/csv/tsv/json output is identical downstream.

The feature is DISABLED unless both ``AI_API_KEY`` and ``AI_MODEL`` are set.
No network call is ever made without a key. The HTTP layer is isolated in
``_chat_complete()`` so tests can mock it.

Cost note: roughly $0.01 per page at typical hosted vision-model pricing
(~3k tokens in, ~1.5k out); cheaper endpoints can be well under that.
Pin reasoning effort low where the endpoint supports it (reasoning
tokens bill as output) and keep each request to one page. Set
AI_TRACE_FILE to append a JSONL prompt/token/cost record per page,
AI_RESPONSE_FORMAT=json_schema for constrained JSON
output, and AI_REASONING_EFFORT=low. Usage is metered per account in
accounts.py; see AI_PRO_MONTHLY_PAGES / AI_OVERAGE_MODE.

Config is read from the environment on every call (not at import time) so
tests and long-lived servers pick up changes without a restart.
"""
from __future__ import annotations

import base64
import io
import json
import os
import urllib.request

from .converter import PageResult, to_csv, to_json, to_tsv, to_xlsx


class AIDisabledError(RuntimeError):
    """AI extraction is not configured (missing AI_API_KEY / AI_MODEL)."""


class AIExtractionError(RuntimeError):
    """The AI backend failed or returned unusable output."""


def _cfg(key: str, default: str = "") -> str:
    return os.environ.get(key, default)


# Last backend call, for the optional prompt/token trace.
# _chat_complete fills this in; extract_ai_pages writes it to
# AI_TRACE_FILE when set. Tests replace _chat_complete entirely, so this
# stays empty there and no trace is ever written by tests.
_LAST_CALL: dict = {}


def _trace_record(page_number: int) -> None:
    """Append one JSONL trace record for the last backend call, if tracing
    is enabled via AI_TRACE_FILE. Never raises: tracing must not break
    extraction."""
    path = _cfg("AI_TRACE_FILE")
    if not path:
        return
    try:
        import time

        usage = _LAST_CALL.get("usage") or {}
        prompt_tok = usage.get("prompt_tokens")
        completion_tok = usage.get("completion_tokens")

        def _price(key: str, default: float) -> float:
            try:
                return float(_cfg(key, str(default)))
            except ValueError:
                return default

        cost = None
        if prompt_tok is not None and completion_tok is not None:
            cost = (
                prompt_tok * _price("AI_PRICE_IN_PER_M", 0.10) / 1_000_000
                + completion_tok * _price("AI_PRICE_OUT_PER_M", 0.50) / 1_000_000
            )
        record = {
            "ts": _LAST_CALL.get("ts") or time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
            "model": _LAST_CALL.get("model"),
            "page": page_number,
            "prompt_tokens": prompt_tok,
            "completion_tokens": completion_tok,
            "total_tokens": usage.get("total_tokens"),
            "cost_usd": round(cost, 6) if cost is not None else None,
            "latency_ms": _LAST_CALL.get("latency_ms"),
            "error": _LAST_CALL.get("error"),
        }
        parent = os.path.dirname(os.path.abspath(path))
        os.makedirs(parent, exist_ok=True)
        with open(path, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(record) + "\n")
    except Exception:
        pass


TABLE_SCHEMA = {
    "type": "json_schema",
    "json_schema": {
        "name": "tablelift_page",
        "strict": True,
        "schema": {
            "type": "object",
            "properties": {
                "tables": {
                    "type": "array",
                    "items": {
                        "type": "array",
                        "items": {"type": "array", "items": {"type": "string"}},
                    },
                },
                "text_lines": {"type": "array", "items": {"type": "string"}},
            },
            "required": ["tables", "text_lines"],
            "additionalProperties": False,
        },
    },
}


def ai_enabled() -> bool:
    """True only when a key and a model are both configured."""
    return bool(_cfg("AI_API_KEY") and _cfg("AI_MODEL"))


def ai_max_pages_per_file() -> int:
    try:
        return max(1, int(_cfg("AI_MAX_PAGES_PER_FILE", "25")))
    except ValueError:
        return 25


EXTRACTION_PROMPT = """\
You are a table-extraction engine. Look at this scanned document page and
extract its content. Return ONLY valid JSON, no markdown fences, no commentary:

{"tables": [...], "text_lines": [...]}

Rules:
- "tables": array of tables. Each table is an array of rows; each row is an
  array of cell strings. The first row of each table is its header row.
- Preserve every cell exactly as printed: numbers as strings, keep currency
  symbols, % signs, and date formats untouched. Empty cells become "".
- "text_lines": any non-tabular text on the page, in reading order.
- If the page has no tables, use "tables": []. If it has no loose text,
  use "text_lines": [].
"""


def render_page_images(pdf_bytes: bytes, dpi: int = 150) -> list[bytes]:
    """Render every PDF page to PNG bytes. Raises AIExtractionError on failure."""
    try:
        import pymupdf  # lazy: only needed for the AI path
    except ImportError as exc:
        raise AIExtractionError(
            "PDF rendering backend (pymupdf) is not installed."
        ) from exc
    try:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    except Exception as exc:
        raise AIExtractionError("Could not read this file as a PDF.") from exc
    images: list[bytes] = []
    with doc:
        for page in doc:
            pix = page.get_pixmap(dpi=dpi)
            images.append(pix.tobytes("png"))
    if not images:
        raise AIExtractionError("This PDF has no pages.")
    return images


def _chat_complete(image_png: bytes) -> str:
    """POST one page image to the chat-completions endpoint; return raw text."""
    api_base = _cfg("AI_API_BASE", "https://openrouter.ai/api/v1").rstrip("/")
    model = _cfg("AI_MODEL")
    key = _cfg("AI_API_KEY")
    try:
        timeout = int(_cfg("AI_TIMEOUT_S", "120"))
    except ValueError:
        timeout = 120

    payload = {
        "model": model,
        "temperature": 0,
        "max_tokens": 4000,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": EXTRACTION_PROMPT},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": "data:image/png;base64,"
                            + base64.b64encode(image_png).decode("ascii")
                        },
                    },
                ],
            }
        ],
    }
    # Optional structured output: AI_RESPONSE_FORMAT=json_schema sends the
    # table schema so decoding itself is constrained to valid JSON
    # (supported by some OpenAI-compatible endpoints). Default is unset,
    # keeping the plain-prompt + fence-strip path.
    _rf = _cfg("AI_RESPONSE_FORMAT").strip().lower()
    if _rf == "json_schema":
        payload["response_format"] = TABLE_SCHEMA
    elif _rf == "json_object":
        payload["response_format"] = {"type": "json_object"}
    # Reasoning effort: on endpoints that support it, reasoning tokens
    # bill as output, so extraction should pin this low
    # (e.g. AI_REASONING_EFFORT=low).
    _effort = _cfg("AI_REASONING_EFFORT").strip()
    if _effort:
        payload["reasoning_effort"] = _effort
    req = urllib.request.Request(
        api_base + "/chat/completions",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "Authorization": "Bearer " + key,
        },
        method="POST",
    )
    import time

    _t0 = time.monotonic()
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = json.loads(resp.read().decode("utf-8"))
    except Exception as exc:
        _LAST_CALL.clear()
        _LAST_CALL.update(
            {
                "model": model,
                "error": str(exc),
                "latency_ms": round((time.monotonic() - _t0) * 1000),
            }
        )
        raise AIExtractionError(f"AI backend request failed: {exc}") from exc

    _LAST_CALL.clear()
    _LAST_CALL.update(
        {
            "model": model,
            "usage": body.get("usage") if isinstance(body, dict) else None,
            "latency_ms": round((time.monotonic() - _t0) * 1000),
        }
    )
    try:
        return body["choices"][0]["message"]["content"] or ""
    except (KeyError, IndexError, TypeError) as exc:
        raise AIExtractionError("AI backend returned an unexpected response.") from exc


def _strip_fences(raw: str) -> str:
    text = (raw or "").strip()
    if text.startswith("```"):
        # Drop a leading ```json / ``` fence and the trailing fence.
        first_nl = text.find("\n")
        text = text[first_nl + 1 :] if first_nl != -1 else ""
        if text.rstrip().endswith("```"):
            text = text.rstrip()[: -3]
    return text.strip()


def _parse_page(raw: str, page_number: int) -> PageResult:
    """Parse one page of model output into a PageResult. Raises AIExtractionError."""
    try:
        data = json.loads(_strip_fences(raw))
    except json.JSONDecodeError as exc:
        raise AIExtractionError(
            f"AI backend returned invalid JSON for page {page_number}."
        ) from exc
    if not isinstance(data, dict):
        raise AIExtractionError(f"AI backend returned bad data for page {page_number}.")

    tables: list = []
    for table in data.get("tables") or []:
        rows = []
        for row in table or []:
            rows.append([(c if isinstance(c, str) else "" if c is None else str(c)).strip()
                         for c in (row or [])])
        rows = [r for r in rows if any(c for c in r)]
        if rows:
            tables.append(rows)

    text_lines = [
        ln.strip() for ln in (data.get("text_lines") or []) if isinstance(ln, str) and ln.strip()
    ]
    return PageResult(page_number=page_number, tables=tables, text_lines=text_lines)


def extract_ai_pages(pdf_bytes: bytes, max_pages: int) -> list[PageResult]:
    """Full AI pipeline: render -> vision model -> PageResults.

    Raises AIDisabledError when unconfigured, AIExtractionError on failure.
    """
    if not ai_enabled():
        raise AIDisabledError(
            "AI extraction is not configured (set AI_API_KEY and AI_MODEL)."
        )
    cap = min(max_pages, ai_max_pages_per_file())
    images = render_page_images(pdf_bytes)
    if len(images) > cap:
        raise AIExtractionError(
            f"AI extraction supports up to {cap} pages per file; "
            f"this PDF has {len(images)}."
        )
    pages: list[PageResult] = []
    for i, img in enumerate(images, start=1):
        raw = _chat_complete(img)
        _trace_record(i)
        pages.append(_parse_page(raw, i))
    return pages


def convert_pdf_ai(
    pdf_bytes: bytes, max_pages: int, output_format: str = "xlsx"
) -> tuple[bytes, str, int, int]:
    """AI pipeline end to end. Returns (file_bytes, extension, n_pages, n_tables)."""
    fmt = (output_format or "xlsx").lower()
    if fmt not in ("xlsx", "csv", "tsv", "json"):
        raise ValueError("format must be one of: xlsx, csv, tsv, json")

    pages = extract_ai_pages(pdf_bytes, max_pages=max_pages)
    n_tables = sum(len(p.tables) for p in pages)

    if fmt == "xlsx":
        return to_xlsx(pages), "xlsx", len(pages), n_tables
    if fmt == "csv":
        return to_csv(pages), "csv", len(pages), n_tables
    if fmt == "tsv":
        return to_tsv(pages), "tsv", len(pages), n_tables
    return to_json(pages), "json", len(pages), n_tables
