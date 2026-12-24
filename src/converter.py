"""TableLift conversion core: PDF -> extracted tables -> XLSX / CSV / JSON.

v1 covers TEXT-BASED PDFs only. Scanned / image-only PDFs are detected and
rejected with a clear message instead of producing garbage output.
"""
from __future__ import annotations

import csv
import io
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime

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


# ---------------------------------------------------------------------------
# Typed spreadsheet cells.
#
# Extraction yields strings, but a workbook of strings cannot be summed,
# sorted by amount, or charted: Excel treats "$45.00" and "10" as text.
# The XLSX writer therefore converts a cell to a real number, currency
# amount, percentage, or date when the text is unambiguously one of
# those, and gives it a display format that matches the source text
# (decimal places, thousands separators, currency symbol). Anything
# ambiguous stays text on purpose: codes with leading zeros ("00123"),
# long digit strings that are really identifiers, slash dates that could
# be month-first or day-first ("09/01/2026"), fractions, and ranges.
# CSV and JSON keep the extracted strings verbatim, apart from the
# formula guard in to_csv.
# ---------------------------------------------------------------------------

# Integer part with optional thousands separators, optional fraction.
# Also accepts a bare fraction such as ".5".
_NUMBER_TOKEN = r"(?:\d[\d,]*(?:\.\d+)?|\.\d+)"
_CURRENCY = r"[$€£¥]"


def _valid_grouping(int_part: str) -> bool:
    """True for western (1,234,567) or Indian (12,34,567) grouping."""
    groups = int_part.split(",")
    if any(not group.isdigit() for group in groups):
        return False
    if len(groups[-1]) != 3 or not 1 <= len(groups[0]) <= 3:
        return False
    middle = groups[1:-1]
    return (all(len(group) == 3 for group in middle)
            or (len(groups[0]) <= 2
                and all(len(group) == 2 for group in middle)))


def _parse_number_token(token: str):
    """Parse a bare number token.

    Returns (value, decimal_places, grouped) or None when the token
    should stay text: bad comma grouping, a leading zero that marks a
    code rather than a quantity, or more digits than a spreadsheet
    cell can hold exactly (15 significant digits).
    """
    if "." in token:
        int_part, frac_part = token.split(".", 1)
    else:
        int_part, frac_part = token, ""
    grouped = "," in int_part
    if grouped and not _valid_grouping(int_part):
        return None
    digits = int_part.replace(",", "")
    if len(digits) > 1 and digits.startswith("0"):
        return None
    if len(digits) + len(frac_part) > 15:
        return None
    if frac_part:
        return float(f"{digits or '0'}.{frac_part}"), len(frac_part), grouped
    return int(digits), 0, grouped


def _number_format(decimals: int, grouped: bool, prefix: str = "",
                   suffix: str = "") -> str:
    base = "#,##0" if grouped else "0"
    if decimals:
        base += "." + "0" * decimals
    return f"{prefix}{base}{suffix}"


_DATE_FORMATS = (
    (r"\d{4}-\d{2}-\d{2}", "%Y-%m-%d"),
    (r"\d{4}/\d{2}/\d{2}", "%Y/%m/%d"),
    (r"\d{1,2} [A-Za-z]{3,9} \d{4}", "%d %b %Y"),
    (r"\d{1,2} [A-Za-z]{3,9} \d{4}", "%d %B %Y"),
    (r"[A-Za-z]{3,9} \d{1,2},? \d{4}", "%b %d, %Y"),
    (r"[A-Za-z]{3,9} \d{1,2},? \d{4}", "%B %d, %Y"),
    (r"[A-Za-z]{3,9} \d{1,2},? \d{4}", "%b %d %Y"),
    (r"[A-Za-z]{3,9} \d{1,2},? \d{4}", "%B %d %Y"),
    (r"\d{1,2}-[A-Za-z]{3,9}-\d{4}", "%d-%b-%Y"),
    (r"\d{1,2}-[A-Za-z]{3,9}-\d{4}", "%d-%B-%Y"),
)


def _parse_date(text: str) -> date | None:
    """Unambiguous dates only: ISO order or a spelled-out month.

    Slash dates such as 09/01/2026 stay text because month-first and
    day-first readings disagree and guessing would silently move the
    date. Returns a date or None.
    """
    for pattern, fmt in _DATE_FORMATS:
        if not re.fullmatch(pattern, text):
            continue
        try:
            parsed = datetime.strptime(text, fmt).date()
        except ValueError:
            continue
        if 1900 <= parsed.year <= 2100:
            return parsed
    return None


def _typed_cell(text: str):
    """Convert extracted text to a typed spreadsheet value.

    Returns (value, number_format). Text that is not unambiguously a
    number, currency amount, percentage, or date comes back unchanged
    with a None format.
    """
    stripped = text.strip()
    if not stripped:
        return text, None

    parsed_date = _parse_date(stripped)
    if parsed_date is not None:
        return parsed_date, "yyyy-mm-dd"

    # Percentages: "12.5%", "-3 %".
    match = re.fullmatch(rf"([+-]?)\s*({_NUMBER_TOKEN})\s*%", stripped)
    if match:
        parsed = _parse_number_token(match.group(2))
        if parsed is not None:
            value, decimals, grouped = parsed
            if match.group(1) == "-":
                value = -value
            return value / 100, _number_format(decimals, grouped, suffix="%")
        return text, None

    # Accounting negatives: "(1,234.56)", "($1,234.56)".
    match = re.fullmatch(
        rf"\(\s*({_CURRENCY})?\s*({_NUMBER_TOKEN})\s*\)", stripped)
    if match:
        parsed = _parse_number_token(match.group(2))
        if parsed is not None:
            value, decimals, grouped = parsed
            symbol = match.group(1)
            prefix = f'"{symbol}"' if symbol else ""
            return -value, _number_format(decimals, grouped, prefix=prefix)
        return text, None

    # Currency: "$1,234.56", "-$45.00", "$-45.00", "$ 45", "45.00 $",
    # and the trailing-minus style some statements use, "$45.00-".
    match = re.fullmatch(
        rf"([+-]?)\s*({_CURRENCY})\s*([+-]?)\s*({_NUMBER_TOKEN})(-?)",
        stripped)
    if not match:
        match = re.fullmatch(
            rf"([+-]?)\s*({_NUMBER_TOKEN})\s*({_CURRENCY})(-?)", stripped)
        if match:
            sign, token, symbol, trailing = match.groups()
            inner_sign = ""
        else:
            sign = token = symbol = trailing = inner_sign = None
    else:
        sign, symbol, inner_sign, token, trailing = match.groups()
    if match:
        if sign and inner_sign:
            return text, None
        parsed = _parse_number_token(token)
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        if sign == "-" or inner_sign == "-" or trailing:
            value = -value
        return value, _number_format(decimals, grouped,
                                     prefix=f'"{symbol}"')

    # Plain numbers, including a trailing minus: "10", "1,234.5", "45-".
    match = re.fullmatch(rf"([+-]?)\s*({_NUMBER_TOKEN})(-?)", stripped)
    if match:
        sign, token, trailing = match.groups()
        if sign and trailing:
            return text, None
        parsed = _parse_number_token(token)
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        if sign == "-" or trailing:
            value = -value
        return value, _number_format(decimals, grouped)

    return text, None


def _formula_like(text: str) -> bool:
    """True when a spreadsheet could read this text as a formula.

    Extracted cells are untrusted input: a PDF cell containing
    "=SUM(...)" or "+cmd|..." must land in the workbook or CSV as
    inert text, never as a live formula. Plain signed numbers are
    typed as numbers before this check matters, and a lone "-"
    placeholder is not a formula.
    """
    stripped = text.strip()
    return len(stripped) > 1 and stripped[0] in "=+-@"


# Borderless tables have no ruling lines, so the default line-based
# strategy finds nothing on the page. The text strategy infers columns
# from word positions instead. It also happily slices ordinary prose
# into fake columns, so its output only counts as a table when it
# passes the shape checks in _looks_like_table and the geometry check
# in _boundaries_cut_through_text; otherwise the page keeps the plain
# text-line fallback it had before.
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


def _boundaries_cut_through_text(words: list, table) -> bool:
    """True when inferred column boundaries slice through running text.

    In a real table every column boundary sits in the gutter between
    columns, so no word straddles it. A spanning title or a stray
    footer line can cross a boundary, but only on its own line. When
    the text strategy slices prose into fake columns, the boundaries
    land wherever word alignment suggests, which is inside words on
    most lines: cells come out as fragments such as "pe" and "rcent".
    Cell shape alone cannot catch number-heavy prose, whose sliced
    cells are short and full of digits, so this checks the geometry
    the shape gate cannot see. A candidate whose boundaries cut words
    on a majority of its text lines is running text, not a table, and
    the page keeps its plain text lines, which preserve every word.
    """
    edges = sorted({round(cell[0], 2)
                    for row in table.rows for cell in row.cells if cell}
                   | {round(cell[2], 2)
                      for row in table.rows for cell in row.cells if cell})
    interior = edges[1:-1]
    if not interior:
        return False
    x0, top, x1, bottom = table.bbox
    lines: list = []  # one entry per text line: True if a word is cut
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        centre_x = (word["x0"] + word["x1"]) / 2
        centre_y = (word["top"] + word["bottom"]) / 2
        if not (x0 <= centre_x <= x1 and top <= centre_y <= bottom):
            continue
        cut = any(word["x0"] < edge - 0.5 and word["x1"] > edge + 0.5
                  for edge in interior)
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1] = lines[-1][1] or cut
        else:
            lines.append([word["top"], cut])
    if len(lines) < 2:
        return False
    cut_lines = sum(1 for _, cut in lines if cut)
    return cut_lines * 2 > len(lines)


def _text_strategy_tables(page) -> list:
    """Borderless tables on a page (or cropped band) via word position."""
    return [table for _, table in _text_strategy_candidates(page)]


def _text_strategy_candidates(page) -> list:
    """(bbox, cleaned rows) for each borderless candidate that passes
    the shape and geometry gates."""
    candidates = page.find_tables(table_settings=_TEXT_TABLE_SETTINGS) or []
    if not candidates:
        return []
    words = page.extract_words()
    tables = []
    for candidate in candidates:
        cleaned = _clean_table(candidate.extract())
        if (cleaned and _looks_like_table(cleaned)
                and not _boundaries_cut_through_text(words, candidate)):
            tables.append((candidate.bbox, cleaned))
    return tables


def _borderless_beside_ruled(page, ruled_bboxes: list) -> list:
    """Borderless tables sharing a page with ruled tables.

    Running the text strategy on the whole page would sweep the ruled
    table into the same inferred grid, so the page is split into the
    horizontal bands above, between, and below the ruled tables and
    each band is checked on its own. A borderless table beside a ruled
    one at the same height is still missed; stacked tables, the common
    report layout, are recovered. Returns (top, rows) pairs so the
    caller can merge everything back into reading order. The same
    gates as the no-ruled-table fallback apply per band, so prose
    next to a ruled table stays prose.
    """
    bands = []
    cursor = 0.0
    for _, top, _, bottom in sorted(ruled_bboxes, key=lambda b: b[1]):
        if top - cursor >= 24:  # room for at least two text rows
            bands.append((cursor, top))
        cursor = max(cursor, bottom)
    if page.height - cursor >= 24:
        bands.append((cursor, page.height))

    found = []
    for band_top, band_bottom in bands:
        # Keep the crop clear of the ruling lines at the band edges.
        crop = page.crop((0, band_top + 2, page.width, band_bottom - 2))
        if not crop.extract_words():
            continue
        for bbox, rows in _text_strategy_candidates(crop):
            found.append((bbox[1], rows))
    return found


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

            ruled = []
            for candidate in page.find_tables() or []:
                cleaned = _clean_table(candidate.extract())
                if cleaned:
                    ruled.append((candidate.bbox, cleaned))
            if ruled and text.strip():
                # A borderless table can share the page with a ruled
                # one. Checking only when no ruled table exists used
                # to drop it silently, so look in the bands outside
                # the ruled tables too and merge in reading order.
                merged = [(bbox[1], rows) for bbox, rows in ruled]
                merged += _borderless_beside_ruled(
                    page, [bbox for bbox, _ in ruled])
                tables = [rows for _, rows in sorted(merged)]
            elif ruled:
                tables = [rows for _, rows in ruled]
            elif text.strip():
                # No ruling lines on this page: try the text-position
                # strategy so borderless tables still extract. The
                # shape gate inside keeps prose pages as text lines.
                tables = _text_strategy_tables(page)
            else:
                tables = []

            text_lines = [ln for ln in (text.splitlines()) if ln.strip()]
            results.append(PageResult(page_number=i, tables=tables, text_lines=text_lines))

        has_any_table = any(p.tables for p in results)
        if total_text_chars == 0 and not has_any_table:
            raise ScannedPDFError(
                "This looks like a scanned or image-only PDF (no extractable text). "
                "OCR support is coming soon, please upload a text-based PDF for now."
            )
        return results


def _write_xlsx_cell(ws, row: int, column: int, value, typed: bool = True):
    """Write one cell, typing unambiguous values and defusing formulas.

    Header rows and loose text lines pass typed=False: a year header
    such as "2026" is a label, not a quantity, and prose lines should
    never be reinterpreted. The formula guard applies either way.
    """
    if typed and isinstance(value, str):
        cell_value, number_format = _typed_cell(value)
    else:
        cell_value, number_format = value, None
    cell = ws.cell(row=row, column=column, value=cell_value)
    if number_format:
        cell.number_format = number_format
    if isinstance(cell_value, str) and _formula_like(cell_value):
        # openpyxl would otherwise store "=..." as a live formula.
        cell.data_type = "s"
        cell.quotePrefix = True
    return cell


def to_xlsx(pages: list[PageResult]) -> bytes:
    """One sheet per page; tables on a page are stacked with a blank row between.

    Data cells that are unambiguously numbers, currency amounts,
    percentages, or dates are written as typed values with matching
    display formats, so totals can be summed and amounts sorted in
    Excel. Headers stay text. See _typed_cell for what stays text.
    """
    wb = Workbook()
    # openpyxl starts with one default sheet: reuse it for page 1.
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")

    for idx, page in enumerate(pages):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = f"Page {page.page_number}"
        row = 1
        # Column widths follow the source text, which is wider than
        # the typed value once a currency symbol or separators are
        # rendered by the number format.
        widths: dict[int, int] = {}

        def note_width(column: int, value) -> None:
            widths[column] = max(widths.get(column, 0), len(str(value)))

        if page.tables:
            for t_idx, table in enumerate(page.tables):
                if t_idx > 0:
                    row += 1  # blank separator row between tables
                for r_idx, cells in enumerate(table):
                    for c_idx, value in enumerate(cells, start=1):
                        cell = _write_xlsx_cell(
                            ws, row, c_idx, value, typed=r_idx > 0)
                        note_width(c_idx, value)
                        if r_idx == 0:  # treat first row as header
                            cell.font = header_font
                            cell.fill = header_fill
                    row += 1
        else:
            # No tables on this page: fall back to the page's text, one line per row.
            for line in page.text_lines:
                _write_xlsx_cell(ws, row, 1, line, typed=False)
                note_width(1, line)
                row += 1
            if not page.text_lines:
                _write_xlsx_cell(
                    ws, row, 1, "(no extractable content on this page)",
                    typed=False)

        for column, width in widths.items():
            ws.column_dimensions[get_column_letter(column)].width = min(
                width + 2, 50)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _csv_cell(value):
    """Defuse spreadsheet formula injection in CSV output.

    A cell such as "=cmd|..." or "+cmd|..." is prefixed with a single
    quote so spreadsheet apps import it as text. Signed numbers stay
    untouched so they still import as numbers.
    """
    if isinstance(value, str) and _formula_like(value):
        typed_value, _ = _typed_cell(value)
        if isinstance(typed_value, str):
            return "'" + value.strip()
    return value


def to_csv(pages: list[PageResult]) -> bytes:
    """All tables flattened into one CSV, with page/table marker rows.

    Cell text is verbatim except for the formula guard in _csv_cell.
    """
    buf = io.StringIO()
    writer = csv.writer(buf)
    for page in pages:
        if page.tables:
            for t_idx, table in enumerate(page.tables, start=1):
                writer.writerow([f"# Page {page.page_number}, Table {t_idx}"])
                writer.writerows(
                    [[_csv_cell(cell) for cell in row] for row in table])
                writer.writerow([])
        else:
            writer.writerow([f"# Page {page.page_number} (text)"])
            for line in page.text_lines:
                writer.writerow([_csv_cell(line)])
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
