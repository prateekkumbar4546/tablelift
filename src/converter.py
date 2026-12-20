"""TableLift conversion core: PDF -> extracted tables -> XLSX / CSV / JSON.

v1 covers TEXT-BASED PDFs only. Scanned / image-only PDFs are detected and
rejected with a clear message instead of producing garbage output.
"""
from __future__ import annotations

import csv
import io
import json
from dataclasses import dataclass, field

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# Safety caps (also enforced per-tier in accounts.py).
ABSOLUTE_MAX_PAGES = 500
ABSOLUTE_MAX_BYTES = 25 * 1024 * 1024  # 25 MB


class InvalidPDFError(ValueError):
    """The uploaded bytes are not a readable PDF."""


class PasswordProtectedPDFError(InvalidPDFError):
    """The PDF needs a password before it can be read."""


class ScannedPDFError(ValueError):
    """The PDF has no extractable text, almost certainly scanned images."""


class PageLimitError(ValueError):
    """The PDF has more pages than the caller's tier allows."""


@dataclass
class PageResult:
    page_number: int
    tables: list = field(default_factory=list)      # list of tables; table = list of rows; row = list of str
    text_lines: list = field(default_factory=list)  # fallback when a page has no tables


def _clean_table(raw_table) -> list:
    cleaned = [[(cell or "").strip() for cell in row] for row in raw_table]
    # Drop fully-empty rows.
    return [row for row in cleaned if any(cell for cell in row)]


# Borderless tables have no ruling lines, so the default line-based
# strategy finds nothing on the page. The text strategy infers columns
# from word positions instead. It also happily slices ordinary prose
# into fake columns, so its output only counts as a table when it
# passes the shape checks in _looks_like_table; otherwise the page
# keeps the plain text-line fallback it had before.
_TEXT_TABLE_SETTINGS = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
}


def _looks_like_table(rows: list) -> bool:
    """Shape gate for text-strategy output.

    Real tables have short cells in a regular grid. Prose sliced by
    word position has long multi-word fragments in most cells and
    almost no numeric cells, so cell length separates the two. A
    borderless table with a long description column can still pass
    when a good share of its cells are numeric.
    """
    if len(rows) < 2:
        return False
    n_cols = max(len(row) for row in rows)
    if n_cols < 2:
        return False
    filled = [cell for row in rows for cell in row if cell]
    if len(filled) < 0.5 * len(rows) * n_cols:
        return False
    rows_with_two = sum(
        1 for row in rows if sum(1 for cell in row if cell) >= 2)
    if rows_with_two < 0.6 * len(rows):
        return False
    avg_words = sum(len(cell.split()) for cell in filled) / len(filled)
    if avg_words <= 2.0:
        return True
    numeric_share = (
        sum(1 for cell in filled if any(ch.isdigit() for ch in cell))
        / len(filled))
    return numeric_share >= 0.25 and avg_words <= 3.0


def _text_strategy_tables(page) -> list:
    """Borderless-table fallback for a page with no ruled tables."""
    tables = []
    for raw in page.extract_tables(table_settings=_TEXT_TABLE_SETTINGS) or []:
        cleaned = _clean_table(raw)
        if cleaned and _looks_like_table(cleaned):
            tables.append(cleaned)
    return tables


def _is_password_error(exc: BaseException) -> bool:
    """True if pdfminer rejected the PDF for a missing or wrong password.

    pdfplumber wraps the pdfminer error, so walk the exception chain and
    args instead of importing pdfminer directly.
    """
    seen = set()
    stack = [exc]
    while stack:
        current = stack.pop()
        if id(current) in seen:
            continue
        seen.add(id(current))
        if type(current).__name__ == "PDFPasswordIncorrect":
            return True
        stack.extend(a for a in getattr(current, "args", ()) if isinstance(a, BaseException))
        for linked in (getattr(current, "__cause__", None),
                       getattr(current, "__context__", None)):
            if isinstance(linked, BaseException):
                stack.append(linked)
    return False


def open_pdf(pdf_bytes: bytes):
    """Open a PDF, naming the password-protected case plainly.

    Raises PasswordProtectedPDFError for encrypted PDFs that need a
    password, and InvalidPDFError for anything else unreadable. PDFs
    encrypted with an empty user password open normally.
    """
    try:
        return pdfplumber.open(io.BytesIO(pdf_bytes))
    except Exception as exc:
        if _is_password_error(exc):
            raise PasswordProtectedPDFError(
                "This PDF is password-protected. Please remove the password "
                "and upload it again."
            ) from exc
        raise InvalidPDFError("Could not read this file as a PDF.") from exc


def count_pages(pdf_bytes: bytes) -> int:
    """Page count for quota checks, with the same errors as open_pdf."""
    with open_pdf(pdf_bytes) as pdf:
        return len(pdf.pages)


def extract_pages(pdf_bytes: bytes, max_pages: int) -> list[PageResult]:
    """Extract tables + text from a PDF.

    Raises PasswordProtectedPDFError, InvalidPDFError, ScannedPDFError,
    or PageLimitError.
    """
    if len(pdf_bytes) > ABSOLUTE_MAX_BYTES:
        raise InvalidPDFError(f"File is larger than {ABSOLUTE_MAX_BYTES // (1024*1024)} MB.")

    pdf = open_pdf(pdf_bytes)

    with pdf:
        n_pages = len(pdf.pages)
        if n_pages == 0:
            raise InvalidPDFError("This PDF has no pages.")
        if n_pages > max_pages:
            raise PageLimitError(
                f"This PDF has {n_pages} pages, which is over your plan's "
                f"{max_pages}-page limit per file."
            )

        results: list[PageResult] = []
        total_text_chars = 0
        for i, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            total_text_chars += len(text.strip())

            tables = []
            for raw in page.extract_tables() or []:
                cleaned = _clean_table(raw)
                if cleaned:
                    tables.append(cleaned)
            if not tables and text.strip():
                # No ruling lines on this page: try the text-position
                # strategy so borderless tables still extract. The
                # shape gate inside keeps prose pages as text lines.
                tables = _text_strategy_tables(page)

            text_lines = [ln for ln in (text.splitlines()) if ln.strip()]
            results.append(PageResult(page_number=i, tables=tables, text_lines=text_lines))

        has_any_table = any(p.tables for p in results)
        if total_text_chars == 0 and not has_any_table:
            raise ScannedPDFError(
                "This looks like a scanned or image-only PDF (no extractable text). "
                "OCR support is coming soon, please upload a text-based PDF for now."
            )
        return results


def _autosize_columns(ws, max_width: int = 50) -> None:
    for col in ws.columns:
        widest = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                widest = max(widest, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(widest + 2, max_width)


def to_xlsx(pages: list[PageResult]) -> bytes:
    """One sheet per page; tables on a page are stacked with a blank row between."""
    wb = Workbook()
    # openpyxl starts with one default sheet: reuse it for page 1.
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")

    for idx, page in enumerate(pages):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = f"Page {page.page_number}"
        row = 1

        if page.tables:
            for t_idx, table in enumerate(page.tables):
                if t_idx > 0:
                    row += 1  # blank separator row between tables
                for r_idx, cells in enumerate(table):
                    for c_idx, value in enumerate(cells, start=1):
                        cell = ws.cell(row=row, column=c_idx, value=value)
                        if r_idx == 0:  # treat first row as header
                            cell.font = header_font
                            cell.fill = header_fill
                    row += 1
        else:
            # No tables on this page: fall back to the page's text, one line per row.
            for line in page.text_lines:
                ws.cell(row=row, column=1, value=line)
                row += 1
            if not page.text_lines:
                ws.cell(row=row, column=1, value="(no extractable content on this page)")

        _autosize_columns(ws)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def to_csv(pages: list[PageResult]) -> bytes:
    """All tables flattened into one CSV, with page/table marker rows."""
    buf = io.StringIO()
    writer = csv.writer(buf)
    for page in pages:
        if page.tables:
            for t_idx, table in enumerate(page.tables, start=1):
                writer.writerow([f"# Page {page.page_number}, Table {t_idx}"])
                writer.writerows(table)
                writer.writerow([])
        else:
            writer.writerow([f"# Page {page.page_number} (text)"])
            for line in page.text_lines:
                writer.writerow([line])
            writer.writerow([])
    return buf.getvalue().encode("utf-8")


def to_json(pages: list[PageResult]) -> bytes:
    payload = {
        "pages": [
            {"page": p.page_number, "tables": p.tables, "text_lines": p.text_lines}
            for p in pages
        ]
    }
    return json.dumps(payload, indent=2).encode("utf-8")


def convert_pdf(pdf_bytes: bytes, max_pages: int, output_format: str = "xlsx") -> tuple[bytes, str, int, int]:
    """Full pipeline. Returns (file_bytes, extension, n_pages, n_tables)."""
    fmt = (output_format or "xlsx").lower()
    if fmt not in ("xlsx", "csv", "json"):
        raise ValueError("format must be one of: xlsx, csv, json")

    pages = extract_pages(pdf_bytes, max_pages=max_pages)
    n_tables = sum(len(p.tables) for p in pages)

    if fmt == "xlsx":
        return to_xlsx(pages), "xlsx", len(pages), n_tables
    if fmt == "csv":
        return to_csv(pages), "csv", len(pages), n_tables
    return to_json(pages), "json", len(pages), n_tables
