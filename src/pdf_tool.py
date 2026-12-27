"""MCP tool definition shared by the stdio dev server and the FastAPI app.

The FastAPI app mounts this via ``mcp.streamable_http_app()`` at /mcp so the
ChatGPT plugin can call the tool over HTTPS. ``mcp_server.py`` runs the same
tool over stdio for local testing.

OPENAI RULE (hard): the tool must NEVER mention pricing, plans,
subscriptions, upgrades, or checkout links. It may not link to any payment
page. Free-tier limits are enforced silently via the account system.
"""
from __future__ import annotations

import base64

from mcp.server.fastmcp import FastMCP

from . import accounts, ai_extractor
from .accounts import AIQuotaError, QuotaExceededError
from .ai_extractor import AIDisabledError, AIExtractionError, convert_pdf_ai
from .converter import (
    InvalidPDFError,
    PageLimitError,
    ScannedPDFError,
    convert_pdf,
    count_pages,
)

mcp = FastMCP("tablelift")


@mcp.tool()
def pdf_to_excel(pdf_base64: str, email: str, output_format: str = "xlsx") -> dict:
    """Convert a text-based PDF into an Excel workbook.

    Extracts every table from the PDF and returns a .xlsx file with one
    sheet per page. Numbers, currency amounts, percentages, and dates
    are typed Excel values, so totals can be summed right away. Use
    when the user uploads a PDF and asks to turn it into Excel / a
    spreadsheet.

    Args:
        pdf_base64: The PDF file content, base64-encoded.
        email: The user's email address (used for the free-tier quota).
        output_format: "xlsx" (default), "csv", "tsv", or "json".

    Returns a dict with filename, base64 file content, page/table counts,
    or an "error" key with a human-readable message.
    """
    try:
        pdf_bytes = base64.b64decode(pdf_base64)
    except Exception:
        return {"error": "That didn't look like valid base64 PDF data. Please upload the PDF file again."}

    # Page count first so quota/page-limit checks run before heavy extraction.
    try:
        n_pages = count_pages(pdf_bytes)
    except InvalidPDFError as exc:
        return {"error": str(exc)}

    try:
        acct = accounts.check_quota(email, n_pages)
    except QuotaExceededError as exc:
        return {"error": str(exc)}
    except ValueError as exc:
        return {"error": str(exc)}

    _, page_cap = accounts.tier_limits(acct)
    ai_used = False
    try:
        file_bytes, ext, pages, tables = convert_pdf(pdf_bytes, max_pages=page_cap, output_format=output_format)
    except ScannedPDFError as exc:
        # Scanned / image-only PDF: AI fallback when configured and allowed.
        # OPENAI RULE: never mention pricing/plans/upgrades here: stay neutral.
        if not ai_extractor.ai_enabled():
            return {"error": str(exc)}
        try:
            included_fit, overage_fit = accounts.check_ai_quota(email, n_pages)
        except AIQuotaError:
            return {"error": "I couldn't extract tables from this scanned PDF. Please try a text-based PDF."}
        try:
            file_bytes, ext, pages, tables = convert_pdf_ai(
                pdf_bytes, max_pages=page_cap, output_format=output_format
            )
        except (AIDisabledError, AIExtractionError):
            return {"error": "I couldn't extract tables from this scanned PDF. Please try a text-based PDF."}
        # Record only after success: failed model calls never burn quota.
        accounts.record_ai_usage(email, included_fit, overage_fit)
        ai_used = True
    except (InvalidPDFError, PageLimitError) as exc:
        return {"error": str(exc)}
    except Exception:  # never leak a traceback into the chat
        return {"error": "Something went wrong converting that PDF. Please try a different file."}

    accounts.record_conversion(email, pages)
    result = {
        "filename": f"tablelift.{ext}",
        "content_base64": base64.b64encode(file_bytes).decode("ascii"),
        "pages": pages,
        "tables_extracted": tables,
        "message": f"Done, extracted {tables} table(s) from {pages} page(s).",
    }
    if ai_used:
        result["ai_extracted"] = True
    return result
