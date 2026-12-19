"""TableLift conversion core: PDF -> extracted tables -> XLSX / CSV / TSV / JSON.

v1 covers TEXT-BASED PDFs only. Scanned / image-only PDFs are detected and
rejected with a clear message instead of producing garbage output.
"""
from __future__ import annotations

import csv
import io
import json
from collections.abc import Callable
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


class ScannedPDFError(ValueError):
    """The PDF has no extractable text — almost certainly scanned images."""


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


def extract_pages(pdf_bytes: bytes, max_pages: int) -> list[PageResult]:
    """Extract tables + text from a PDF. Raises InvalidPDFError / ScannedPDFError / PageLimitError."""
    if len(pdf_bytes) > ABSOLUTE_MAX_BYTES:
        raise InvalidPDFError(f"File is larger than {ABSOLUTE_MAX_BYTES // (1024*1024)} MB.")

    try:
        pdf = pdfplumber.open(io.BytesIO(pdf_bytes))
    except Exception as exc:  # corrupt / not a PDF at all
        raise InvalidPDFError("Could not read this file as a PDF.") from exc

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

            text_lines = [ln for ln in (text.splitlines()) if ln.strip()]
            results.append(PageResult(page_number=i, tables=tables, text_lines=text_lines))

        has_any_table = any(p.tables for p in results)
        if total_text_chars == 0 and not has_any_table:
            raise ScannedPDFError(
                "This looks like a scanned or image-only PDF (no extractable text). "
                "OCR support is coming soon — please upload a text-based PDF for now."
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
    # openpyxl starts with one default sheet — reuse it for page 1.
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


def to_csv(pages: list[PageResult], *, delimiter: str = ",") -> bytes:
    """Flatten tables into a delimited file with page/table marker rows."""
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=delimiter)
    for page in pages:
        if page.tables:
            for t_idx, table in enumerate(page.tables, start=1):
                writer.writerow([f"# Page {page.page_number} — Table {t_idx}"])
                writer.writerows(table)
                writer.writerow([])
        else:
            writer.writerow([f"# Page {page.page_number} (text)"])
            for line in page.text_lines:
                writer.writerow([line])
            writer.writerow([])
    return buf.getvalue().encode("utf-8")


def to_tsv(pages: list[PageResult]) -> bytes:
    return to_csv(pages, delimiter="\t")


def to_json(pages: list[PageResult]) -> bytes:
    payload = {
        "pages": [
            {"page": p.page_number, "tables": p.tables, "text_lines": p.text_lines}
            for p in pages
        ]
    }
    return json.dumps(payload, indent=2).encode("utf-8")


def output_writer(output_format: str) -> tuple[str, Callable[[list[PageResult]], bytes]]:
    """Select the writer before starting either extraction path."""
    fmt = (output_format or "xlsx").lower()
    writers = {"xlsx": to_xlsx, "csv": to_csv, "tsv": to_tsv, "json": to_json}
    if fmt not in writers:
        raise ValueError(f"format must be one of: {', '.join(writers)}")
    return fmt, writers[fmt]


def convert_pdf(pdf_bytes: bytes, max_pages: int, output_format: str = "xlsx") -> tuple[bytes, str, int, int]:
    """Full pipeline. Returns (file_bytes, extension, n_pages, n_tables)."""
    fmt, writer = output_writer(output_format)
    pages = extract_pages(pdf_bytes, max_pages=max_pages)
    n_tables = sum(len(p.tables) for p in pages)
    return writer(pages), fmt, len(pages), n_tables
