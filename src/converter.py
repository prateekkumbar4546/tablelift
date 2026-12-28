"""TableLift conversion core: PDF -> extracted tables -> XLSX / CSV / JSON.

v1 covers TEXT-BASED PDFs only. Scanned / image-only PDFs are detected and
rejected with a clear message instead of producing garbage output.
"""
from __future__ import annotations

import bisect
import csv
import io
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from datetime import time as clock_time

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
    # Set when this page held only the continuation of a table that
    # started on an earlier page and was stitched into it, so the
    # writers can point there instead of repeating the page as text.
    continued_from: int | None = None


# A superscript footnote marker is set smaller than its host
# text and raised above the baseline, which puts it on its own
# visual line: read by word position, a borderless table gains
# a fake row holding only the marker above its host row, a
# ruled table keeps the marker as a stray first line inside
# the cell, and a two-digit marker can be clipped to one digit
# by the inferred table edge. The marker is put back on its
# host before extraction by rewriting the character itself:
# its text becomes the superscript character a reader sees,
# and its box moves onto the host baseline, so word grouping
# and cell reading both keep it with the host word. A
# character only counts as a marker when it is smaller than
# the character it follows, raised at both top and bottom,
# and hard against that character, so a smaller-font column
# set on the same baseline, small print below the table, and
# a product code at full size are untouched. A true exponent
# is rewritten the same way, which preserves its meaning
# instead of gluing it into the base number.
# No superscript q exists in Unicode, so q is not a marker
# character here and a raised q keeps the old behaviour.
_MARKER_CHARS = "0123456789+-=()abcdefghijklmnoprstuvwxyz*†‡§¶"
_SUPERSCRIPT_TEXT = str.maketrans(
    _MARKER_CHARS,
    "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻ*†‡§¶")


def _normalize_superscript_markers(page) -> None:
    """Rewrite raised marker characters onto their host line,
    in place on the page character list."""
    chars = [char for char in page.chars
             if char.get("upright", True) and char["text"].strip()]
    if len(chars) < 2:
        return
    by_right_edge = sorted(chars, key=lambda char: char["x1"])
    right_edges = [char["x1"] for char in by_right_edge]
    # id(char) -> (host char, original top, original size) for
    # markers already rewritten, so a multi-character marker
    # continues its run instead of looking for a new host.
    rewritten = {}
    for char in sorted(chars, key=lambda char: char["x0"]):
        if len(char["text"]) != 1 \
                or char["text"] not in _MARKER_CHARS:
            continue
        start = bisect.bisect_left(right_edges, char["x0"] - 4.5)
        stop = bisect.bisect_right(right_edges, char["x0"] + 1)
        neighbours = [other for other in by_right_edge[start:stop]
                      if other is not char
                      and other["x0"] < char["x0"]]
        if not neighbours:
            continue
        previous = max(neighbours, key=lambda other: other["x1"])
        host = None
        if id(previous) in rewritten:
            run_host, run_top, run_size = rewritten[id(previous)]
            if (char["x0"] - previous["x1"] <= 2
                    and abs(char["top"] - run_top) <= 1
                    and abs(char["size"] - run_size) <= 0.5):
                host = run_host
        if host is None:
            for other in sorted(neighbours,
                                key=lambda other: -other["x1"]):
                if id(other) in rewritten:
                    continue
                if char["size"] > 0.88 * other["size"]:
                    continue
                if other["top"] < char["top"] + max(
                        1.0, 0.1 * other["size"]):
                    continue
                if other["bottom"] < char["bottom"] + max(
                        1.5, 0.18 * other["size"]):
                    continue
                if char["bottom"] <= other["top"]:
                    continue
                host = other
                break
        if host is None:
            continue
        rewritten[id(char)] = (host, char["top"], char["size"])
        width = char["x1"] - char["x0"]
        if char["x0"] - host["x1"] > 2:
            # A marker set after a space: pull it against the
            # host so word grouping keeps the two together.
            char["x0"] = host["x1"] + 0.1
            char["x1"] = char["x0"] + width
        char["text"] = char["text"].translate(_SUPERSCRIPT_TEXT)
        char["top"] = host["top"]
        char["bottom"] = host["bottom"]
        if "doctop" in char and "doctop" in host:
            char["doctop"] = host["doctop"]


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
# amount, percentage, date, time, or measurement when the text
# is unambiguously
# one of those, and gives it a display format that matches the
# source text (decimal places, thousands separators, currency
# symbol). Anything ambiguous stays text on purpose: codes with
# leading zeros ("00123"), long digit strings that are really
# identifiers, slash dates that could be month-first or day-first
# ("09/01/2026"), a bare time whose half of the day is unstated
# ("9:30"), fractions, and ranges.
# CSV and JSON keep the extracted strings verbatim, apart from the
# formula guard in to_csv.
# ---------------------------------------------------------------------------

# Integer part with optional thousands separators, optional fraction.
# Also accepts a bare fraction such as ".5".
_NUMBER_TOKEN = r"(?:\d[\d,]*(?:\.\d+)?|\.\d+)"
_CURRENCY = r"[$€£¥₹]"
# ISO 4217 codes for the currencies statements commonly print in
# full, plus the rupee abbreviation. A code amount needs a space
# between code and number, so a product code such as "USD123"
# stays text, and an unknown three-letter token ("ABC 45") is
# never read as money.
_CURRENCY_CODES = (
    "USD", "EUR", "GBP", "JPY", "CHF", "CAD", "AUD", "NZD", "CNY",
    "HKD", "SGD", "INR", "KRW", "BRL", "MXN", "ZAR", "SEK", "NOK",
    "DKK", "PLN", "CZK", "HUF", "ILS", "AED", "SAR", "QAR", "KWD",
    "THB", "MYR", "IDR", "PHP", "VND", "TWD", "TRY", "RUB", "UAH",
    "ARS", "CLP", "COP", "PEN", "NGN", "KES", "EGP", "PKR", "BDT",
    "LKR", "NPR",
)
_CURRENCY_CODE = r"(?:%s|Rs\.)" % "|".join(_CURRENCY_CODES)
# Measurement units a spec sheet, shipping table, or lab
# report commonly prints after a number: "12.5 kg",
# "500 ml", "72 °F", "1,200 kWh". Only a known unit types
# as a number, with the unit kept in the display format,
# so a mixed column is visibly mixed and an unknown word
# ("12 blargs") is never read as a measurement. Bare single
# letters that could be a grade, a size, or a million stay
# out ("10 m", "72 F", "92 A"): temperature needs its
# degree sign, and a metre needs a prefix. Matching is
# case-sensitive, because "5 L" is a volume and "5 l" is
# as often a list label, and "10 MB" is data while
# "10 mb" is not a unit anyone prints.
_UNITS = (
    # mass
    "kg", "g", "mg", "lb", "lbs", "oz", "ton", "tons",
    "tonne", "tonnes",
    # length
    "mm", "cm", "km", "nm", "in", "ft", "yd", "mi",
    # volume
    "ml", "cl", "dl", "L", "gal", "qt", "pt", "fl oz",
    # area and cubic volume
    "ha", "acre", "acres", "sq ft", "sq m", "sq in",
    "cm²", "m²", "ft²", "in²", "km²",
    "cm³", "m³", "ft³", "cu ft", "cu in",
    # speed
    "mph", "km/h", "m/s", "ft/s", "knot", "knots",
    # temperature
    "°C", "°F",
    # power, energy, and electrical
    "W", "kW", "MW", "GW", "Wh", "kWh", "MWh", "VA", "kVA",
    "V", "mV", "kV", "mA", "Ω", "Hz", "kHz", "MHz", "GHz",
    # pressure and torque
    "Pa", "kPa", "MPa", "psi", "bar", "mbar", "atm", "mmHg",
    "Nm",
    # data
    "KB", "MB", "GB", "TB", "PB", "KiB", "MiB", "GiB",
    "Kbps", "Mbps", "Gbps", "MB/s",
    # duration
    "ms", "sec", "secs", "min", "mins", "hr", "hrs",
    "day", "days", "week", "weeks",
    # counts and miscellany
    "pcs", "rpm", "dpi", "ppi", "px", "cal", "kcal", "BTU",
    "lm", "lux", "ppm", "ppb", "mpg",
)
_UNIT = r"(?:%s)" % "|".join(
    re.escape(unit) for unit in sorted(_UNITS, key=len, reverse=True))
_UNIT_VALUE = re.compile(rf"[+-]?\s*{_NUMBER_TOKEN}\s*{_UNIT}")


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


# A clock time is written "9:30 AM", "9:30 a.m.", "14:45", or
# with seconds, "9:30:15 AM". Minutes and seconds are always
# two digits, which keeps a ratio such as "3:1" or "16:9" and a
# verse or section number such as "3:16" with one-digit minutes
# out, and an impossible time ("25:00", "9:60", "13:00 PM")
# stays text. A bare time with an hour from 1 to 12 also stays
# text in the workbook: the half of the day is unstated, and
# typing "9:30" as a morning time would invent it, the same
# reason slash dates stay text. A meridiem, or an hour only
# the 24-hour clock uses (0, or 13 to 23), is unambiguous.
# "24:00" stays text too: it is the end of a day, and a
# spreadsheet time of day cannot hold it without wrapping to
# midnight. Range endpoints accept the clock shape more
# loosely, because joining the two halves of a window back
# into one cell invents no value; see _range_endpoint.
_TIME_TOKEN = re.compile(
    r"(\d{1,2}):(\d{2})(?::(\d{2}))?\s*"
    r"([AaPp]\.?[Mm]\.?)?")


def _clock_parts(text: str):
    """(hour, minute, second, meridiem) for a clock-shaped
    token, or None. Meridiem is "AM", "PM", or None."""
    match = _TIME_TOKEN.fullmatch(text.strip())
    if not match:
        return None
    hour = int(match.group(1))
    minute = int(match.group(2))
    second = int(match.group(3)) if match.group(3) else 0
    meridiem = match.group(4)
    if minute > 59 or second > 59:
        return None
    if meridiem:
        if not 1 <= hour <= 12:
            return None
        meridiem = meridiem[0].upper() + "M"
    elif hour > 23:
        return None
    return hour, minute, second, meridiem, bool(match.group(3)), \
        len(match.group(1))


def _parse_time(text: str):
    """Unambiguous clock time as (time, display format), or None."""
    parts = _clock_parts(text)
    if parts is None:
        return None
    hour, minute, second, meridiem, has_seconds, hour_width = parts
    if meridiem is None and 1 <= hour <= 12:
        return None  # half of the day unstated: stays text
    if meridiem == "AM":
        hour = hour % 12
    elif meridiem == "PM":
        hour = hour % 12 + 12
    display = "hh" if hour_width == 2 else "h"
    display += ":mm:ss" if has_seconds else ":mm"
    if meridiem:
        display += " AM/PM"
    return clock_time(hour, minute, second), display


# A footnote marker kept on its host cell, as superscript
# characters: "$45.00" with a raised 1 arrives as "$45.00¹".
_MARKER_SUFFIX = re.compile(
    r"^(.*\S)([⁰¹²³⁴⁵⁶⁷⁸⁹ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻ*†‡]+)$")


def _typed_cell(text: str):
    """Convert extracted text to a typed spreadsheet value.

    Returns (value, number_format). Text that is not unambiguously a
    number, currency amount, percentage, date, time, or
    measurement comes back unchanged with a None format.
    """
    stripped = text.strip()
    if not stripped:
        return text, None

    # A footnote marker on an amount, percentage, date, time, or
    # measurement does
    # not change the value, so the cell still types and the
    # marker rides in the display format, where a reader can
    # still see which note applies. A plain integer with a
    # marker stays text: "10⁶" is an exponent as often as a
    # count with a note, and typing it as 10 would silently
    # change the value a sum produces.
    marker_match = _MARKER_SUFFIX.match(stripped)
    if marker_match:
        value, number_format = _typed_cell(marker_match.group(1))
        if number_format is None or number_format in ("0", "#,##0"):
            return text, None
        return value, f'{number_format}"{marker_match.group(2)}"'

    parsed_date = _parse_date(stripped)
    if parsed_date is not None:
        return parsed_date, "yyyy-mm-dd"

    parsed_time = _parse_time(stripped)
    if parsed_time is not None:
        return parsed_time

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

    # Currency-code amounts: "USD 1,234.56", "-USD 45.00",
    # "USD -45.00", "45.00 USD", "Rs. 45.00", and the accounting
    # forms "(USD 45.00)" and "(45.00 USD)". The code stays in
    # the display format, so the typed value still shows which
    # currency it is and a mixed column is visibly mixed.
    match = re.fullmatch(
        rf"\(\s*({_CURRENCY_CODE})\s+({_NUMBER_TOKEN})\s*\)", stripped)
    if match:
        parsed = _parse_number_token(match.group(2))
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        return -value, _number_format(
            decimals, grouped, prefix=f'"{match.group(1)}" ')
    match = re.fullmatch(
        rf"\(\s*({_NUMBER_TOKEN})\s+({_CURRENCY_CODE})\s*\)", stripped)
    if match:
        parsed = _parse_number_token(match.group(1))
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        return -value, _number_format(
            decimals, grouped, suffix=f' "{match.group(2)}"')
    match = re.fullmatch(
        rf"([+-]?)\s*({_CURRENCY_CODE})\s+([+-]?)({_NUMBER_TOKEN})(-?)",
        stripped)
    if match:
        sign, code, inner_sign, token, trailing = match.groups()
        if (sign and inner_sign) or (sign and trailing) \
                or (inner_sign and trailing):
            return text, None
        parsed = _parse_number_token(token)
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        if sign == "-" or inner_sign == "-" or trailing:
            value = -value
        return value, _number_format(decimals, grouped,
                                     prefix=f'"{code}" ')
    match = re.fullmatch(
        rf"([+-]?)\s*({_NUMBER_TOKEN})\s+({_CURRENCY_CODE})(-?)",
        stripped)
    if match:
        sign, token, code, trailing = match.groups()
        if sign and trailing:
            return text, None
        parsed = _parse_number_token(token)
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        if sign == "-" or trailing:
            value = -value
        return value, _number_format(decimals, grouped,
                                     suffix=f' "{code}"')

    # Measurements: "12.5 kg", "12.5kg", "1,200 kWh",
    # "-5 °C", "500 ml". The unit stays in the display
    # format, the way a currency code does, so the typed
    # value still shows what it measures and a column
    # mixing kilograms and pounds is visibly mixed rather
    # than silently summed as one quantity. Spacing is
    # preserved: a tight unit stays tight in the format.
    match = re.fullmatch(
        rf"([+-]?)\s*({_NUMBER_TOKEN})(\s*)({_UNIT})", stripped)
    if match:
        sign, token, space, unit = match.groups()
        parsed = _parse_number_token(token)
        if parsed is None:
            return text, None
        value, decimals, grouped = parsed
        if sign == "-":
            value = -value
        return value, _number_format(
            decimals, grouped, suffix=f'"{space}{unit}"')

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
# in _cut_line_count; otherwise the page keeps the plain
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


def _cut_line_count(words: list, table) -> tuple:
    """(lines with a word cut by a boundary, total text lines).

    In a real table every column boundary sits in the gutter between
    columns, so no word straddles it. A spanning title or a stray
    footer line can cross a boundary, but only on its own line. When
    the text strategy slices prose into fake columns, the boundaries
    land wherever word alignment suggests, which is inside words on
    most lines: cells come out as fragments such as "pe" and "rcent".
    The candidate's outer edges count too: prose in a narrow strip
    beside a ruled table can align well enough that few interior
    boundaries cut words, while the candidate box itself ends in the
    middle of words on most lines. Cell shape alone cannot catch
    number-heavy prose, whose sliced cells are short and full of
    digits, so this checks the geometry the shape gate cannot see.
    """
    edges = sorted({round(cell[0], 2)
                    for row in table.rows for cell in row.cells if cell}
                   | {round(cell[2], 2)
                      for row in table.rows for cell in row.cells if cell})
    if len(edges) < 3:
        return 0, 0
    x0, top, x1, bottom = table.bbox
    lines: list = []  # one entry per text line: True if a word is cut
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        centre_y = (word["top"] + word["bottom"]) / 2
        if not (top <= centre_y <= bottom
                and word["x0"] < x1 and word["x1"] > x0):
            continue
        cut = any(word["x0"] < edge - 0.5 and word["x1"] > edge + 0.5
                  for edge in edges)
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1] = lines[-1][1] or cut
        else:
            lines.append([word["top"], cut])
    return sum(1 for _, cut in lines if cut), len(lines)



# Two borderless tables side by side merge into one wide table under
# the text strategy: every cell text survives, but the table boundary
# is lost and the columns of two unrelated tables share a grid. The
# signal that separates them from one wide table is a vertical gutter
# with no word in it anywhere on the page, far wider than a column
# gap. Only a gutter at least this wide splits, and only when both
# sides pass the usual gates on their own, so a single table with an
# ordinary column gap, and prose in two columns, stay unsplit. A
# single table whose columns are separated by a wider empty gap than
# this, with at least two columns on each side, would still split;
# its cells are preserved, as two tables instead of one.
_SIDE_GUTTER_MIN = 48


def _gutter_split(page, words):
    """(left_crop, right_crop) split at a wide empty vertical gutter,
    or None when the words form one block or stacked blocks."""
    intervals = sorted((w["x0"], w["x1"]) for w in words
                       if w.get("upright", True))
    if len(intervals) < 8:
        return None
    merged = [list(intervals[0])]
    for x0, x1 in intervals[1:]:
        if x0 <= merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], x1)
        else:
            merged.append([x0, x1])
    gaps = [(merged[i + 1][0] - merged[i][1], merged[i][1],
             merged[i + 1][0]) for i in range(len(merged) - 1)]
    if not gaps:
        return None
    width, gap_x0, gap_x1 = max(gaps)
    if width < _SIDE_GUTTER_MIN:
        return None
    split = (gap_x0 + gap_x1) / 2
    left = [w for w in words if w["x1"] <= split]
    right = [w for w in words if w["x0"] >= split]
    if len(left) < 4 or len(right) < 4:
        return None
    # Side by side means the two blocks share vertical space. Blocks
    # at different heights are stacked tables, not neighbours, and a
    # split there would cut a table that only looks offset.
    overlap = (min(max(w["bottom"] for w in left),
                   max(w["bottom"] for w in right))
               - max(min(w["top"] for w in left),
                     min(w["top"] for w in right)))
    if overlap < 24:
        return None
    x0, top, x1, bottom = page.bbox
    return (page.crop((x0, top, split, bottom)),
            page.crop((split, top, x1, bottom)))


# Two borderless tables stacked on one page, one below the other,
# defeat the text strategy read as a whole: it has to infer one
# column grid for two unrelated tables, so it merges them into one
# table, splits multi-word cells at phantom boundaries, or rejects
# the page as prose and returns no table at all. The signal that
# separates them is a vertical gap between text lines far larger
# than the line spacing inside either table. Only a gap at least
# this much larger than the median line spacing splits, and only
# when both bands pass the usual gates on their own, so prose
# paragraphs, a caption above its table, and a table whose lower
# section is a lone totals row stay unsplit. A single table with a
# section gap that large, with at least two rows on each side, would
# still split; its cells are preserved, as two tables instead of one.
_BAND_GAP_RATIO = 1.45
_BAND_GAP_MIN = 24


def _band_split(page, words, ratio=_BAND_GAP_RATIO,
                min_gap=_BAND_GAP_MIN):
    """(top_crop, bottom_crop) split at a wide empty horizontal band,
    or None when the lines form one evenly spaced block."""
    lines = []  # [top, bottom] per text line, top to bottom
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1] = max(lines[-1][1], word["bottom"])
        else:
            lines.append([word["top"], word["bottom"]])
    if len(lines) < 4:
        return None
    gaps = [lines[i + 1][0] - lines[i][0] for i in range(len(lines) - 1)]
    ordered = sorted(gaps)
    median = ordered[len(ordered) // 2]
    widest = max(range(len(gaps)), key=lambda i: gaps[i])
    if gaps[widest] < max(min_gap, ratio * median):
        return None
    if widest < 1 or widest > len(lines) - 3:
        return None  # a band needs at least two lines to be a table
    split = (lines[widest][1] + lines[widest + 1][0]) / 2
    x0, top, x1, bottom = page.bbox
    return (page.crop((x0, top, x1, split)),
            page.crop((x0, split, x1, bottom)))


# A long cell that wraps onto a second line inside a borderless
# table arrives as two rows, because the text strategy reads each
# visual line as a row: with top-aligned cells the continuation
# line is a row holding only that column, with bottom-aligned
# cells the first line is, and with middle-aligned cells the
# quantity and total sit on a line of their own between the two
# halves. A ruled table never splits this way, because the grid
# says where the row ends. The halves are put back together only
# when the geometry of the rows and the case of the text agree:
# a lone-cell row whose text starts lowercase, under a data row
# whose cell in that column is already a multi-word phrase, is a
# continuation of that cell; lone-cell rows holding a multi-word
# phrase above a data row whose cell in that column starts
# lowercase are its first lines; and the same phrase above a row
# with that column empty and a lowercase lone-cell row below it
# is the middle-aligned sandwich. Section header rows, which are
# short and capitalised, captions above the header, and sparse
# rows with two or more filled cells are untouched. A wrapped
# cell whose continuation starts with a capital or a digit, and
# two cells wrapping in the same row, still arrive split, with
# every word preserved.
def _lone_column(row: list):
    """Index of the only filled cell in a row, or None."""
    filled = [index for index, cell in enumerate(row) if cell]
    return filled[0] if len(filled) == 1 else None


def _merge_wrapped_rows(rows: list) -> list:
    """Rejoin wrapped-cell lines split into lone-cell rows."""
    rows = [list(row) for row in rows]
    merged: list = []
    index = 0
    while index < len(rows):
        row = rows[index]
        column = _lone_column(row)
        if column is None:
            merged.append(row)
            index += 1
            continue
        text = row[column]
        # Continuation line under its data row (top alignment).
        # The header row never absorbs one: a lone row under the
        # header is data, however it is capitalised.
        if (text[:1].islower() and len(merged) >= 2
                and sum(1 for cell in merged[-1] if cell) >= 2
                and len(merged[-1][column].split()) >= 3):
            merged[-1][column] += " " + text
            index += 1
            continue
        # First lines above their data row (bottom alignment), or
        # above the empty column of a middle-aligned row whose
        # continuation line sits below it. A caption above the
        # header is at index 0 and never qualifies.
        end = index
        while end < len(rows) and _lone_column(rows[end]) == column:
            end += 1
        phrase = [rows[k][column] for k in range(index, end)]
        if index >= 1 and sum(len(part.split()) for part in phrase) >= 3:
            following = rows[end] if end < len(rows) else None
            if (following is not None
                    and sum(1 for cell in following if cell) >= 2
                    and following[column][:1].islower()):
                following[column] = " ".join(
                    phrase + [following[column]])
                index = end
                continue
            if (following is not None
                    and sum(1 for cell in following if cell) >= 2
                    and not following[column]
                    and end + 1 < len(rows)
                    and _lone_column(rows[end + 1]) == column
                    and rows[end + 1][column][:1].islower()):
                tail = end + 1
                while (tail < len(rows)
                       and _lone_column(rows[tail]) == column):
                    tail += 1
                following[column] = " ".join(
                    phrase + [rows[k][column]
                              for k in range(end + 1, tail)])
                merged.append(following)
                index = tail
                continue
        merged.append(row)
        index += 1
    return merged


def _prose_column(words: list) -> bool:
    """True when a block of lines reads as wrapped running text.

    A description column and a prose column look alike to the shape
    gate: multi-word cells in a regular grid. Wrapped prose gives
    itself away at the line starts, though: most lines continue a
    sentence, so they start with a lowercase word, while each
    description is its own phrase and starts afresh. Only used to
    tell a prose column beside a table from the description column
    of one wide table, never to reject a table on its own.
    """
    lines: list = []  # first word of each line, plus its word count
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][2] += 1
        else:
            lines.append([word["top"], word["text"], 1])
    if len(lines) < 3:
        return False
    if sum(line[2] for line in lines) < 3 * len(lines):
        return False
    lowercase = sum(1 for _, first, _ in lines
                    if first[:1].islower())
    return lowercase * 2 > len(lines)


# A borderless table whose header cells wrap onto a second line
# arrives with the header split in two: the text strategy reads
# each visual line as a row, so the continuation line is a fake
# data row under the first, and a header word running past the
# right edge the data columns suggest is clipped mid-word, with
# the rest of the word lost. A ruled table never splits this
# way, because the grid says where the header row ends. The
# header lines are put back together only when the evidence
# agrees: the leading lines sit at tight leading, closer than
# the data rows below them, the way wrapped lines inside one
# cell are set, where separate rows carry cell padding; the
# header text holds no digits; the rows below mostly do, so the
# second line is not a first data row of an all-text table; and
# the split shows itself, as a header cell left empty on the
# first line and filled on the next, a continuation cell
# starting lowercase, or a header word clipped by the table
# edge or cut by a column boundary. The rebuilt header comes
# from the page words themselves, each assigned to the column
# its centre falls in, so clipped words come back whole. A
# section header row above the header, a group header with
# year labels, and a header set at loose leading keep their
# rows, and a single-line header is only rebuilt when a word
# was clipped, never merged with the data under it.
def _repair_wrapped_header(words: list, candidate, rows: list) -> list:
    """Rejoin a wrapped borderless header split into two rows,
    and restore header words clipped by the inferred table edge."""
    if len(rows) < 3 or max(len(row) for row in rows) < 2:
        return rows
    x0, top, x1, bottom = candidate.bbox
    lines: list = []  # [top, [words]] per text line inside the table
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        centre_y = (word["top"] + word["bottom"]) / 2
        if not (top - 2 <= centre_y <= bottom + 2
                and x0 - 2 <= word["x0"] <= x1 + 2):
            continue
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1].append(word)
        else:
            lines.append([word["top"], [word]])
    if len(lines) < 3:
        return rows
    gaps = [lines[i + 1][0] - lines[i][0]
            for i in range(len(lines) - 1)]
    ordered = sorted(gaps)
    median_gap = ordered[len(ordered) // 2]
    if median_gap <= 0:
        return rows
    # Header lines chain at tight leading; the chain stops at
    # the first gap as wide as a data row's. At most three
    # lines, and at least two data rows must remain under it.
    header_lines = 1
    while (header_lines < 3 and header_lines < len(rows) - 2
           and gaps[header_lines - 1] < 0.85 * median_gap):
        header_lines += 1
    header = rows[:header_lines]
    data = rows[header_lines:]
    # A footnote marker on a header is not a digit in the
    # header text: "Total amount¹" still wraps like a header.
    if any(any(ch.isdigit() and ch.isascii() for ch in cell)
           for row in header for cell in row):
        return rows
    if sum(1 for row in data
           if any(any(ch.isdigit() for ch in cell) for cell in row)
           ) * 2 < len(data):
        return rows
    edges = sorted({round(cell[0], 2)
                    for row in candidate.rows for cell in row.cells
                    if cell})
    if len(edges) < 2:
        return rows
    clipped = any(
        word["x1"] > x1 + 2
        or any(word["x0"] < edge - 0.5 and word["x1"] > edge + 0.5
               for edge in edges[1:])
        for _, line_words in lines[:header_lines]
        for word in line_words)
    if header_lines == 1 and not clipped:
        return rows
    if header_lines > 1 and not clipped:
        empty_filled = any(
            not header[0][col] and any(row[col] for row in header[1:])
            for col in range(min(len(row) for row in header)))
        lowercase = any(cell[:1].islower()
                        for row in header[1:] for cell in row if cell)
        if not (empty_filled or lowercase):
            return rows
    n_cols = max(len(row) for row in rows)
    rebuilt = [[] for _ in range(n_cols)]
    for _, line_words in lines[:header_lines]:
        for word in line_words:
            centre_x = (word["x0"] + word["x1"]) / 2
            column = 0
            for index, edge in enumerate(edges):
                if centre_x >= edge:
                    column = index
            if column < n_cols:
                rebuilt[column].append(word["text"])
    rebuilt_row = [" ".join(parts) for parts in rebuilt]
    filled_before = {col for row in header
                     for col, cell in enumerate(row) if cell}
    if sum(1 for cell in rebuilt_row if cell) < 2:
        return rows
    if any(not rebuilt_row[col] for col in filled_before):
        return rows
    return [rebuilt_row] + [list(row) for row in data]


# An amount written as two tokens, "USD 45.00" or "45.00 USD",
# or with the symbol in a narrow column of its own, accounting
# style, is one cell to a reader but two to both extraction
# strategies: the aligned gap between code and amount reads as
# a column boundary, so the amount lands in a column with an
# empty header and the code in a column of its own. The pair is
# rejoined only when the header says one of the two columns is
# unlabelled and every data row in the pair is a currency
# amount, a lone plain number under the amount side, or empty,
# so a real currency column with its own header ("Currency"
# beside "Amount"), an unknown code, and a labelled pair of
# columns keep their shape. A headerless table keeps the split
# too, because its first row gives no empty header to go by.
def _currency_pair(left: str, right: str):
    """Joined amount when two adjacent cells are a split currency
    amount, else None. The joined text must type as a number, so
    bad grouping and identifier-like amounts stay split."""
    prefix = rf"[+-]?\(?(?:{_CURRENCY_CODE}|{_CURRENCY})"
    # The amount side may carry a footnote marker: "USD" beside
    # "45.00¹" is still one amount.
    amount = (rf"[+-]?{_NUMBER_TOKEN}\)?-?"
              r"[⁰¹²³⁴⁵⁶⁷⁸⁹ᵃᵇᶜᵈᵉᶠᵍʰⁱʲᵏˡᵐⁿᵒᵖʳˢᵗᵘᵛʷˣʸᶻ*†‡]*")
    if re.fullmatch(prefix, left) and re.fullmatch(amount, right):
        joined = left + ("" if left[-1] in "$€£¥₹" else " ") + right
    elif (re.fullmatch(rf"\(?{amount}", left)
          and re.fullmatch(rf"(?:{_CURRENCY_CODE}|{_CURRENCY})\)?",
                           right)):
        joined = left + " " + right
    else:
        return None
    return joined if _typed_cell(joined)[1] is not None else None


def _merge_currency_columns(rows: list) -> list:
    """Rejoin code/symbol and amount columns split by extraction."""
    rows = [list(row) for row in rows]
    while len(rows) >= 3 and len({len(row) for row in rows}) == 1:
        merged_pair = None
        for column in range(len(rows[0]) - 1):
            header = (rows[0][column], rows[0][column + 1])
            if bool(header[0]) == bool(header[1]):
                continue  # both labelled or both blank: real columns
            # A code or symbol column between a numeric column
            # and a labelled amount column belongs to the amount
            # on its right, not as a suffix to the number on its
            # left: "Qty | $ | Total" must not become "10 $".
            if (not header[1] and column + 2 < len(rows[0])
                    and rows[0][column + 2]
                    and sum(1 for row in rows[1:]
                            if _currency_pair(row[column + 1],
                                              row[column + 2]))
                    >= 2):
                continue
            complete = 0
            joined_rows = []
            for row in rows[1:]:
                left, right = row[column], row[column + 1]
                if not left and not right:
                    joined_rows.append("")
                    continue
                joined = (_currency_pair(left, right)
                          if left and right else None)
                if joined is not None:
                    complete += 1
                    joined_rows.append(joined)
                elif bool(left) != bool(right) and _typed_cell(
                        left or right)[1] is not None:
                    joined_rows.append(left or right)
                else:
                    break
            else:
                if complete >= 2:
                    merged_pair = (column, header[0] or header[1],
                                   joined_rows)
                    break
        if merged_pair is None:
            return rows
        column, header, joined_rows = merged_pair
        rows = [[cell for index, cell in enumerate(row)
                 if index != column + 1] for row in rows]
        rows[0][column] = header
        for row, joined in zip(rows[1:], joined_rows):
            row[column] = joined
    return rows


# A range is two typed values with a separator between them,
# "10 - 15 %", "$100 - $200", "Jan 12, 2026 - Jan 20, 2026",
# and a value with a tolerance is the same shape with a
# plus-minus separator, "100 ± 5", "10.5 ± 0.3", "10 ± 2 %",
# or in plain text "100 +/- 5". Neither is itself a typed
# value, and both stay text in the workbook, but extraction
# needs to recognise them: in the final column the second
# value runs past the inferred edge the way a spelled-out
# date does, and in any column the aligned gap around the
# separator can read as a column boundary, splitting the
# cell into two, three, or four columns under one header and
# empty ones beside it. An endpoint is a typed value, a full
# date, a clock time, or the partial date a range commonly
# carries on one side ("12 Jan - 20 Jan", "Jan 12 - 20, 2026").
# A time window often states the meridiem once, on the second
# endpoint ("9:30 - 11:00 AM"), or uses the 24-hour clock with
# a morning hour ("09:30 - 11:00"), so a clock-shaped endpoint
# counts here even when it would stay text on its own: joining
# the window back into one cell invents no value. Both
# endpoints must agree in kind, dates with dates, times with
# times, and values with values, so a description with a dash in it
# ("restocked - March") and a word range ("small - medium")
# are never read as ranges, and a tolerance in words
# ("about ± five") is never read as a value with a tolerance.
_MONTH_NAME = (
    r"(?:January|February|March|April|May|June|July|August|"
    r"September|October|November|December|Jan|Feb|Mar|Apr|"
    r"Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)")
_RANGE_SEPARATOR = re.compile(
    r"\s+(?:-|\u2013|\u2014|to)\s+", re.IGNORECASE)
# The separator needs a space on both sides, so a tolerance
# column written tight against its number ("±5" in a column
# of its own) is never joined to the value beside it.
_PLUS_MINUS_SEPARATOR = re.compile(r"\s+(?:\u00b1|\+/-|\+-)\s+")
_SEPARATOR_TOKENS = ("-", "\u2013", "\u2014", "to",
                     "\u00b1", "+/-", "+-", "x", "X", "\u00d7")


def _range_endpoint(text: str):
    """Kind of one range endpoint: "date", "time", "value", or None."""
    value, number_format = _typed_cell(text)
    if number_format is not None:
        if isinstance(value, date):
            return "date"
        return "time" if isinstance(value, clock_time) else "value"
    if _clock_parts(text) is not None:
        return "time"
    match = re.fullmatch(
        rf"(?:(\d{{1,2}}) {_MONTH_NAME}|{_MONTH_NAME} (\d{{1,2}}),?)",
        text, re.IGNORECASE)
    if match:
        day = int(match.group(1) or match.group(2))
        return "date" if 1 <= day <= 31 else None
    return None


def _typed_range(text: str) -> bool:
    """True when text is two typed endpoints and a separator."""
    parts = _RANGE_SEPARATOR.split(text.strip())
    if len(parts) != 2:
        return False
    left, right = parts
    left_kind = _range_endpoint(left)
    right_kind = _range_endpoint(right)
    if left_kind is not None and left_kind == right_kind:
        return True
    # The year, or the month and year, is often written once
    # at the end: "Jan 12 - 20, 2026" and "Jan 12 - 20" leave
    # a day, with or without the year, as the right endpoint.
    if left_kind == "date" and right_kind is None:
        match = re.fullmatch(r"(\d{1,2})(?:, \d{4})?", right)
        return bool(match) and 1 <= int(match.group(1)) <= 31
    return False


def _typed_plus_minus(text: str) -> bool:
    """True when text is a typed value with a typed tolerance,
    or a tolerance on its own ("± 5 %"). Dates and times never
    carry a tolerance here, so both sides must be values."""
    stripped = text.strip()
    parts = _PLUS_MINUS_SEPARATOR.split(stripped)
    if len(parts) == 2:
        return (_range_endpoint(parts[0]) == "value"
                and _range_endpoint(parts[1]) == "value")
    match = re.fullmatch(r"(?:\u00b1|\+/-|\+-)\s*(.+)", stripped)
    return bool(match) and _range_endpoint(match.group(1)) == "value"


def _unit_value(text: str) -> bool:
    """True when text is a number with a known unit, typed."""
    return bool(_UNIT_VALUE.fullmatch(text.strip())) \
        and _typed_cell(text)[1] is not None


# A dimension is two or three sides joined by "x" or the
# multiplication sign, "10 x 20 cm", "1920 x 1080",
# "10 x 20 x 30 cm", the size a spec sheet, shipping
# table, or screen listing prints. A side is a plain
# number or a length, with the unit written once at the
# end, on every side, or not at all; a side may also be a
# mixed fraction ("8 1/2 x 11 in", the paper size) or
# carry a foot or inch mark ("6' x 4'"), which the
# dimension around it makes unambiguous even though a
# fraction on its own stays text. Only length units (and
# pixels, for screens) count, so "10 x 20 blargs" and a
# word size ("small x large") are never read as sizes,
# and a dimension stays text in the workbook because it
# is two or three values, not one number.
_DIMENSION_UNITS = (
    "mm", "cm", "km", "nm", "in", "ft", "yd", "mi", "px",
)
_DIMENSION_UNIT = r"(?:%s)" % "|".join(_DIMENSION_UNITS)
# The separator must not sit inside a word, or the "x" of
# a pixel unit ("1080 px") would split the side it ends.
_DIMENSION_SEPARATOR = re.compile(
    r"\s*(?<![A-Za-z])(?:x|X|\u00d7)(?![A-Za-z])\s*")


def _dimension_side(text: str) -> bool:
    """True when text is one side of a dimension."""
    stripped = text.strip()
    match = re.fullmatch(
        rf"(?:(\d+) )?(\d+)/(\d+)"
        rf"(?:\s*(?:{_DIMENSION_UNIT}|'|\"))?", stripped)
    if match:
        numerator = int(match.group(2))
        denominator = int(match.group(3))
        return 0 < numerator < denominator
    match = re.fullmatch(
        rf"({_NUMBER_TOKEN})"
        rf"(?:\s*(?:{_DIMENSION_UNIT}|'|\"))?", stripped)
    return bool(match) \
        and _parse_number_token(match.group(1)) is not None


def _typed_dimensions(text: str) -> bool:
    """True when text is a dimension of two or three sides."""
    parts = _DIMENSION_SEPARATOR.split(text.strip())
    return 2 <= len(parts) <= 3 \
        and all(_dimension_side(part) for part in parts)


# A phone number is "(415) 555-0132", "415 555 0132",
# "+44 20 7946 0958", or "415-555-0132 ext. 123", the
# number a contact list, invoice, or directory prints.
# It is an identifier, not a quantity, so it stays text
# in the workbook: typing it as a number would drop the
# plus sign, the grouping, and any leading zero in a
# group. Only a full number counts. A North American
# number needs its area code, exchange, and line, with
# the area code and exchange starting 2 to 9 the way
# the numbering plan assigns them, so an incomplete
# number ("415 555") and a grouped reference with no
# phone grouping ("1234 5678 9012") are never read as
# phone numbers. An international number needs its
# plus sign and country code, with grouped digits after
# it and at most fifteen digits in all, the E.164
# limit, so a signed quantity with spaces in it is not
# a phone number either. A local seven-digit number
# counts only with an extension, because on its own it
# is one token and needs no repair. National trunk
# forms with a leading zero and no country code
# ("020 7946 0958") stay out: without the plus sign
# they read as grouped references.
_PHONE_EXTENSION = re.compile(
    r"\s+(?:ext\.?|extension|x)\s*\d{1,6}$", re.IGNORECASE)
_PHONE_NANP = re.compile(
    r"(?:\([2-9]\d\d\)\s?|[2-9]\d\d[ .-])"
    r"[2-9]\d\d[ .-]\d{4}")
_PHONE_LOCAL = re.compile(r"[2-9]\d\d[ .-]\d{4}")
_PHONE_INTERNATIONAL = re.compile(
    r"\+[1-9]\d{0,2}(?:[ .-]\d{1,6})+")


def _phone_number(text: str) -> bool:
    """True when text is a whole phone number."""
    stripped = text.strip()
    core, had_extension = _PHONE_EXTENSION.subn("", stripped)
    if _PHONE_NANP.fullmatch(core):
        return True
    if had_extension and _PHONE_LOCAL.fullmatch(core):
        return True
    if _PHONE_INTERNATIONAL.fullmatch(core):
        digits = sum(ch.isdigit() for ch in core)
        groups = re.split(r"[ .-]", core)
        # Only the first group after the country code may
        # be a single digit, the area code in
        # "+33 1 42 68 53 00". A single digit later is a
        # group cut in half by a column boundary
        # ("+44 16" beside "1 496"), and the tight join
        # is the number the document wrote.
        return 8 <= digits <= 15 and len(groups) >= 3 \
            and all(len(group) >= 2 for group in groups[2:])
    return False


# A coordinate pair is a latitude and a longitude, in
# that order: "40.7128, -74.0060", "40.7128 N, 74.0060 W",
# "40° 42.768' N, 74° 0.372' W", or the degrees, minutes,
# and seconds form "40° 42' 46\" N, 74° 0' 22\" W", the
# position a site list, survey report, or asset register
# prints. It is two values, not one number, so it stays
# text in the workbook: typing either half alone would
# drop the other. Only a whole pair counts, with the
# latitude within 90 degrees and the longitude within
# 180, so an out-of-range latitude ("140.7128, -74.0060")
# is never read as a position. Signed decimal degrees
# need at least two decimal places, so a plain pair of
# whole numbers ("40, 74") and a one-decimal pair stay
# out, and the space-separated form needs a sign on one
# half, because two unsigned decimals side by side are
# two measurements as often as a position. Hemisphere
# letters make the decimal places unambiguous, so that
# form allows fewer. Minutes and seconds stay under 60,
# and decimal minutes never carry seconds as well.
# The pair is read latitude first, the order these
# tables print; a longitude-first pair whose first value
# sits within 90 degrees cannot be told apart from a
# latitude-first one, and the cell text is kept verbatim
# either way, so nothing is moved. A signed degrees-
# minutes-seconds pair with no hemisphere letters stays
# out.
_COORD_DECIMAL = r"[+-]?\d{1,3}\.\d{2,}"
_COORD_SIGNED = re.compile(
    rf"({_COORD_DECIMAL})°?\s*(,|\s)\s*({_COORD_DECIMAL})°?")
_COORD_HEMISPHERE = re.compile(
    r"(\d{1,3}(?:\.\d+)?)°?\s*([NS]),?\s+"
    r"(\d{1,3}(?:\.\d+)?)°?\s*([EW])", re.IGNORECASE)
_COORD_DMS = re.compile(
    r"(\d{1,3})°\s*(\d{1,2}(?:\.\d+)?)['′]\s*"
    r"(?:(\d{1,2}(?:\.\d+)?)[\"″]\s*)?([NS]),?\s+"
    r"(\d{1,3})°\s*(\d{1,2}(?:\.\d+)?)['′]\s*"
    r"(?:(\d{1,2}(?:\.\d+)?)[\"″]\s*)?([EW])", re.IGNORECASE)


def _coordinate_pair(text: str) -> bool:
    """True when text is a whole latitude and longitude pair."""
    stripped = text.strip()
    match = _COORD_SIGNED.fullmatch(stripped)
    if match:
        latitude, separator, longitude = match.groups()
        if separator != "," and not (
                latitude[0] in "+-" or longitude[0] in "+-"):
            return False
        return abs(float(latitude)) <= 90 \
            and abs(float(longitude)) <= 180
    match = _COORD_HEMISPHERE.fullmatch(stripped)
    if match:
        return float(match.group(1)) <= 90 \
            and float(match.group(3)) <= 180
    match = _COORD_DMS.fullmatch(stripped)
    if match:
        for degrees, minutes, seconds, limit in (
                (match.group(1), match.group(2),
                 match.group(3), 90),
                (match.group(5), match.group(6),
                 match.group(7), 180)):
            if int(degrees) > limit or float(minutes) >= 60:
                return False
            if seconds is not None and (
                    float(seconds) >= 60 or "." in minutes):
                return False
            if int(degrees) == limit and (
                    float(minutes) or float(seconds or 0)):
                return False
        return True
    return False


def _joined_compound(cells: list):
    """Cells joined into one compound value, or None.

    The plain space join is tried first. When it does not
    type, each adjacent pair is also tried joined tight,
    because an inferred boundary can cut a word in half:
    a range whose first endpoint is shorter than the others
    ("8 kg - 12 kg" beside "10 kg - 15 kg") lands as
    "8 k" beside "g -" beside "12 kg", and only the tight
    join "8 kg - 12 kg" is a value the document wrote. A
    tight join is accepted only when the result types as
    a range, a value with a tolerance, a dimension, a
    phone number, a coordinate pair, a measurement, or a
    clock time, so it
    cannot glue two real columns into a word neither of
    them held. A phone number aligned group by group can
    also land with a boundary through a group
    ("+44 16" beside "1 496" beside "0123"), and only
    the tight join is the number the document wrote.
    """
    variants = [" ".join(cells)]
    for index in range(len(cells) - 1):
        variants.append(" ".join(
            cells[:index]
            + [cells[index] + cells[index + 1]]
            + cells[index + 2:]))
    for joined in variants:
        if _typed_range(joined) or _typed_plus_minus(joined) \
                or _typed_dimensions(joined) \
                or _phone_number(joined) \
                or _coordinate_pair(joined) \
                or _unit_value(joined) \
                or isinstance(_typed_cell(joined)[0], clock_time):
            return joined
    return None


def _merge_compound_columns(rows: list) -> list:
    """Rejoin compound-value columns split by extraction.

    The split lands under one header with empty headers beside
    it, as a pair ("$100" beside "- $200", "2020 -" beside
    "2024", "10.5 ±" beside "0.3", "9:30" beside "AM" when a
    schedule aligns the meridiem in a column of its own,
    "12.5" beside "kg" when a spec sheet aligns the unit the
    same way), a triple with the separator in a column of its
    own ("2026-01-12" beside "-" beside "2026-01-20", "100"
    beside "±" beside "5", "9:30 AM" beside "-" beside
    "11:00 AM") or a two-word unit split across columns
    ("12.5" beside "fl" beside "oz"), or a quadruple when
    the second value is itself two tokens ("USD 100" beside
    "±" beside "USD" beside "5", "10.5" beside "±" beside
    "0.3" beside "kg"), or wider still when a dimension is
    aligned token by token ("10" beside "x" beside "20"
    beside "cm", seven columns for a three-sided size) or
    a phone number is aligned group by group ("415"
    beside "555" beside "0132", "+33 1 42" beside "68"
    beside "53" beside "00"), or a coordinate pair is
    aligned token by token ("40.7128" beside "N," beside
    "74.0060" beside "W").
    The columns are rejoined only when the first header is
    the only labelled one and at least two data rows join
    into a range, a value with a tolerance, a dimension, a
    phone number, a coordinate pair, a clock time, or a
    measurement, with every other row empty or a single
    typed value, so a labelled pair of bound columns, a
    labelled mean and error pair, a meridiem or unit
    column with its own header, a labelled area code
    column, labelled latitude and longitude columns, and
    an unlabelled column of negatives or tight tolerances
    keep their shape.
    """
    rows = [list(row) for row in rows]
    while len(rows) >= 3 and len({len(row) for row in rows}) == 1:
        merged = None
        for column in range(len(rows[0]) - 1):
            for width in (7, 6, 5, 4, 3, 2):
                if column + width > len(rows[0]):
                    continue
                headers = rows[0][column:column + width]
                if not headers[0] or any(headers[1:]):
                    continue
                if width == 3 and any(
                        row[column + 1] not in ("",) + _SEPARATOR_TOKENS
                        for row in rows[1:]) and not all(
                        _joined_compound([
                            cell for cell in
                            row[column:column + width] if cell])
                        or sum(1 for cell in
                               row[column:column + width] if cell) <= 1
                        for row in rows[1:]):
                    continue
                # A phone number aligned group by group and
                # a coordinate pair aligned token by token
                # have no separator column, so a wide split
                # also counts when every data row joins into
                # a whole phone number or coordinate pair,
                # or is empty or a single cell, the same
                # evidence the merge below then requires of
                # two rows.
                wide_split = width >= 4 and all(
                    (_phone_number(_joined_compound([
                        cell for cell in
                        row[column:column + width] if cell]) or "")
                     or _coordinate_pair(_joined_compound([
                        cell for cell in
                        row[column:column + width] if cell]) or ""))
                    or sum(1 for cell in
                           row[column:column + width] if cell) <= 1
                    for row in rows[1:])
                if width == 4 and not wide_split and not any(
                        all(row[column + offset] in
                            ("",) + _SEPARATOR_TOKENS
                            for row in rows[1:])
                        and sum(1 for row in rows[1:]
                                if row[column + offset]
                                in _SEPARATOR_TOKENS) >= 2
                        for offset in (1, 2)):
                    continue
                # A split wider than four columns is a
                # dimension aligned token by token, so one
                # interior column must hold the separator
                # itself in at least two rows and nothing
                # else in any row, unless it is a phone
                # number or coordinate pair aligned token
                # by token.
                if width >= 5 and not wide_split and not any(
                        all(row[column + offset] in
                            ("", "x", "X", "\u00d7")
                            for row in rows[1:])
                        and sum(1 for row in rows[1:]
                                if row[column + offset]
                                in ("x", "X", "\u00d7")) >= 2
                        for offset in range(1, width - 1)):
                    continue
                complete = 0
                joined_rows = []
                for row in rows[1:]:
                    cells = [cell for cell in
                             row[column:column + width] if cell]
                    if not cells:
                        joined_rows.append("")
                        continue
                    joined = _joined_compound(cells) \
                        if len(cells) >= 2 else None
                    if joined is not None:
                        complete += 1
                        joined_rows.append(joined)
                    elif len(cells) == 1 and (
                            _typed_cell(cells[0])[1] is not None
                            or _range_endpoint(cells[0]) is not None
                            or _typed_dimensions(cells[0])
                            or _phone_number(cells[0])
                            or _coordinate_pair(cells[0])
                            or _typed_plus_minus(cells[0])):
                        joined_rows.append(cells[0])
                    else:
                        break
                else:
                    if complete >= 2:
                        merged = (column, width, joined_rows)
                        break
            if merged is not None:
                break
        if merged is None:
            return rows
        column, width, joined_rows = merged
        rows = [[cell for index, cell in enumerate(row)
                 if not column < index < column + width]
                for row in rows]
        for row, joined in zip(rows[1:], joined_rows):
            row[column] = joined
    return rows


# The same two-token amount in the final column fails worse
# when the header is narrower than the amount: the text
# strategy infers the table's right edge from the header, the
# amount word straddles or sits past that edge, and the
# geometry gate reads the cut lines as prose and rejects the
# whole table, or keeps a cell clipped mid-number ("Rs. 4" for
# "Rs. 45.00"). A spelled-out date in the final column
# ("12 Jan 2026" under a short "Date" header), a percentage
# written with a space ("12.5 %"), a spaced negative
# ("- 1,234.56"), a range ("10 - 15 %"), a value with a
# tolerance ("100 ± 5"), a clock time ("9:30 AM" under a
# short "At" header, where the meridiem is dropped and the
# half of the day is lost with it), a measurement
# ("12.5 kg" under a short "Wt" header, clipped to "12.5 k"
# or dropped to a bare "12.5"), and a phone number
# ("(415) 555-0132" under a short "Phone" header, clipped
# mid-number or losing the whole table), and a coordinate
# pair ("40.7128 N, 74.0060 W" under a short "Coords"
# header, losing the hemisphere letter past the edge)
# fail the same way,
# because the value is more than one word and the last
# word sits past the edge. The final column is rebuilt
# from the page words only when the
# evidence agrees it is a clipped typed column: at least one
# data line carries a word past the edge, at least two data
# cells carry a mark of their type (a currency code or
# symbol, a month name, a percent sign, a meridiem, a unit,
# a footnote marker, or a sign set apart from its number),
# every rebuilt data cell types as a number, amount,
# percentage, date, time, or measurement, and the
# words of each value sit close together, the way one value
# is set, not across a gutter from a neighbouring column of
# prose. A clipped description column, a month and year with
# no day, and an unknown code keep the old behaviour, table
# rejected or cell clipped, with the words in the page text.
def _repair_clipped_typed_column(words: list, candidate, rows: list):
    """Rows with a clipped final typed column rebuilt from
    the page words, or None when the evidence does not agree."""
    if len(rows) < 3 or max(len(row) for row in rows) < 2:
        return None
    if len({len(row) for row in rows}) != 1:
        return None
    x0, top, x1, bottom = candidate.bbox
    edges = sorted({round(cell[0], 2)
                    for row in candidate.rows for cell in row.cells
                    if cell})
    if len(edges) < 2:
        return None
    lines: list = []  # [top, [words]] per text line in the table
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if not word.get("upright", True):
            continue
        centre_y = (word["top"] + word["bottom"]) / 2
        if not (top - 2 <= centre_y <= bottom + 2
                and word["x1"] > x0 - 2):
            continue
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1].append(word)
        else:
            lines.append([word["top"], [word]])
    if len(lines) != len(rows):
        return None

    def attempt(span):
        # Rebuild the final cell from the words of the last
        # span columns. One column is the usual case. When
        # the value also split into columns under empty
        # headers and its last column alone is only the
        # second half of it ("1,200" beside "x 80" clipped
        # from "1,200 x 800 mm"), the wider span rebuilds
        # the whole value, and only a compound value counts
        # there, so a labelled neighbour is never swallowed.
        if span > 1 and any(rows[0][-span + 1:]):
            return None
        rebuilt = []
        clipped_lines = 0
        amounts = 0
        for index, (_, line_words) in enumerate(lines):
            tail = [word for word in line_words
                    if word["x0"] >= edges[-span] - 2]
            if not tail:
                if any(rows[index][-span:]):
                    return None
                rebuilt.append(rows[index][:-span] + [""])
                continue
            if any(tail[k + 1]["x0"] - tail[k]["x1"] > 14
                   for k in range(len(tail) - 1)):
                return None  # a gutter inside the amount
            joined = " ".join(word["text"] for word in tail)
            if index == 0:
                header = joined if any(
                    word["x1"] > x1 + 0.5 for word in tail) \
                    else rows[0][-span]
                rebuilt.append(rows[0][:-span] + [header])
                continue
            if any(word["x1"] > x1 + 0.5 for word in tail):
                clipped_lines += 1
            value, number_format = _typed_cell(joined)
            if number_format is None or not isinstance(
                    value, (int, float, date, clock_time)):
                # A range, a value with a tolerance, a
                # dimension, a phone number, and a
                # coordinate pair are not typed values, but
                # typed values and a separator, or the
                # fixed grouping of a phone number or a
                # coordinate pair, are the same evidence the
                # typed check is looking for: the rebuilt
                # cell is one value the document wrote,
                # not prose.
                if not (_typed_range(joined)
                        or _typed_dimensions(joined)
                        or _phone_number(joined)
                        or _coordinate_pair(joined)
                        or _typed_plus_minus(joined)):
                    return None
                amounts += 1
            elif span > 1:
                return None
            elif isinstance(value, (date, clock_time)) \
                    or len(tail) >= 2 \
                    or any(ch.isalpha() or ch in "$€£¥₹%"
                           for ch in joined) \
                    or _MARKER_SUFFIX.match(joined):
                amounts += 1
            rebuilt.append(rows[index][:-span] + [joined])
        if clipped_lines < 1 or amounts < 2:
            return None
        return rebuilt

    for span in (1, 2, 3):
        if span >= len(rows[0]) or span > len(edges):
            break
        rebuilt = attempt(span)
        if rebuilt is not None:
            return rebuilt
    return None


def _text_strategy_candidates(page, strict: bool = False) -> list:
    """(bbox, cleaned rows) for each borderless candidate that passes
    the shape and geometry gates. Strict mode, used for the bands of
    a stacked-table split, also rejects any candidate whose column
    boundaries cut through a word."""
    words = page.extract_words()
    embedded = []
    bands = _band_split(page, words)
    if bands is not None:
        sides = [_text_strategy_candidates(crop, strict=True)
                 for crop in bands]
        if all(sides):
            return [candidate for side in sides for candidate in side]
        # A borderless table embedded in prose, the usual report
        # page, splits into a table band and a prose band. Requiring
        # both sides to be tables drops the table entirely, or keeps
        # it with the prose sliced into fake rows when the prose is
        # the minority of lines. So the table side is kept as a
        # fallback, used only when reading the page whole fails the
        # gates or slices through words on more than one line (a
        # spanning title accounts for one). The strict gates and a
        # three-row minimum keep a prose band from qualifying.
        embedded = [candidate for side in sides for candidate in side
                    if len(candidate[1]) >= 3]
    if not embedded:
        # The gap between a paragraph and a table is often smaller
        # than the gap between two tables, so the embedded fallback
        # also tries a looser split. It only ever supplies the
        # fallback above; a clean whole-page reading still wins, and
        # the strict gates still guard each band.
        bands = _band_split(page, words, ratio=1.3, min_gap=20)
        if bands is not None:
            sides = [_text_strategy_candidates(crop, strict=True)
                     for crop in bands]
            embedded = [candidate for side in sides
                        for candidate in side
                        if len(candidate[1]) >= 3]
    beside = []
    beside_prose = False
    split_x = None
    split = _gutter_split(page, words)
    if split is not None:
        sides = [_text_strategy_candidates(crop, strict=strict)
                 for crop in split]
        if all(sides):
            return [candidate for side in sides for candidate in side]
        # A borderless table beside a column of prose, the usual
        # two-column report page, splits into a table side and a
        # prose side. Requiring both sides to be tables loses the
        # table or merges the prose in as a column of sentence
        # fragments, so the table side is kept as a fallback under
        # the same rules as the embedded band above: strict gates,
        # at least three rows, and used only when reading the page
        # whole fails the gates or slices through words. It also
        # wins over a clean whole-page reading when that reading
        # spans the gutter and the other side is wrapped prose,
        # which is the merge no boundary cut reveals. A single wide
        # table whose description column sits across a wide gap
        # from its numeric columns keeps the whole reading, because
        # descriptions do not read as wrapped prose.
        split_x = split[0].bbox[2]
        for index in (0, 1):
            if not sides[index] or sides[1 - index]:
                continue
            strict_side = sides[index] if strict else \
                _text_strategy_candidates(split[index], strict=True)
            beside = [candidate for candidate in strict_side
                      if len(candidate[1]) >= 3]
            if beside:
                beside_prose = _prose_column(
                    split[1 - index].extract_words())
    candidates = page.find_tables(table_settings=_TEXT_TABLE_SETTINGS) or []
    tables = []
    contaminated = False
    for candidate in candidates:
        cleaned = _merge_currency_columns(_repair_wrapped_header(
            words, candidate,
            _merge_wrapped_rows(_clean_table(candidate.extract()))))
        cut_lines, total_lines = _cut_line_count(words, candidate)
        # A final typed column clipped by the inferred edge
        # cuts words on its data lines exactly the way sliced
        # prose does, and even one clipped line leaves a cell
        # cut mid-value. The last word can also sit wholly
        # past the edge, cut through nothing, and be dropped
        # with no trace in the reading: a short number whose
        # unit starts past the edge ("12.5" kept, "kg" lost)
        # leaves a clean-looking table of bare numbers. The
        # repair is therefore attempted on every candidate
        # and stands or falls on its own evidence, words
        # past the edge on a data line and every rebuilt
        # cell typing as one value. When that evidence
        # agrees, the rebuilt rows are the table and the cut
        # lines are explained, so neither the shape gate nor
        # the cut gate below sees the clipped reading.
        repaired = _repair_clipped_typed_column(
            words, candidate, cleaned)
        if repaired is not None and _looks_like_table(repaired):
            cleaned = repaired
            cut_lines = 0
        # A range, a value with a tolerance, or a time split
        # into two to four columns by the gaps in it is
        # rejoined after the clipped repair, which reads the
        # final split column as the typed value it is;
        # merging first would leave the repair rebuilding
        # the cell from that value alone.
        cleaned = _merge_compound_columns(cleaned)
        if not (cleaned and _looks_like_table(cleaned)):
            continue
        # A candidate whose boundaries cut words on a majority of its
        # lines is running text, not a table. Strict mode, for split
        # bands, rejects any cut at all: sliced prose can keep cut
        # lines under half once a paragraph is read on its own,
        # because there are fewer lines to vote.
        if total_lines >= 2 and (cut_lines > 0 if strict
                                 else cut_lines * 2 > total_lines):
            continue
        tables.append((candidate.bbox, cleaned))
        if cut_lines >= 2:
            contaminated = True
    if tables and not contaminated:
        if beside and beside_prose and any(
                bbox[0] < split_x < bbox[2] for bbox, _ in tables):
            return beside
        return tables
    if embedded:
        return embedded
    if beside:
        return beside
    return tables


def _borderless_beside_ruled(page, ruled_bboxes: list) -> list:
    """Borderless tables sharing a page with ruled tables.

    Running the text strategy on the whole page would sweep the ruled
    table into the same inferred grid, so the page outside the ruled
    tables is checked region by region: the horizontal bands above,
    between, and below them (stacked tables), and the vertical strips
    to the left and right of each ruled table (side-by-side tables).
    The strips run the full page height, because a borderless table
    beside a ruled one is often taller than it. Regions overlap, so
    one table can be found whole in one region and as a fragment in
    another; overlapping candidates are resolved in favour of the
    one with more cells. Returns (bbox, rows) pairs so the caller
    can merge everything back into reading order. The same
    gates as the no-ruled-table fallback apply per region, so prose
    next to a ruled table stays prose.
    """
    regions = []  # (x0, top, x1, bottom) crops outside the ruled tables
    cursor = 0.0
    for _, top, _, bottom in sorted(ruled_bboxes, key=lambda b: b[1]):
        if top - cursor >= 24:  # room for at least two text rows
            regions.append((0, cursor, page.width, top))
        cursor = max(cursor, bottom)
    if page.height - cursor >= 24:
        regions.append((0, cursor, page.width, page.height))

    for index, (x0, top, x1, bottom) in enumerate(ruled_bboxes):
        if bottom - top < 24:
            continue
        for strip in [(0, 0, x0, page.height),
                      (x1, 0, page.width, page.height)]:
            strip = list(strip)
            # A second ruled table can sit inside this strip (two
            # ruled tables side by side). Clip the strip clear of it
            # instead of re-extracting it as a borderless duplicate.
            for other_index, other in enumerate(ruled_bboxes):
                if other_index == index:
                    continue
                ox0, otop, ox1, obottom = other
                if obottom <= top or otop >= bottom:
                    continue  # not beside this ruled table
                if ox0 >= strip[2] or ox1 <= strip[0]:
                    continue  # no horizontal overlap either
                if (ox0 + ox1) / 2 > (strip[0] + strip[2]) / 2:
                    strip[2] = min(strip[2], ox0)
                else:
                    strip[0] = max(strip[0], ox1)
            if strip[2] - strip[0] >= 48:  # room for two narrow columns
                regions.append(tuple(strip))

    pool = []
    seen = set()
    for x0, top, x1, bottom in regions:
        # Keep the crop clear of the ruling lines at the region edges.
        crop = page.crop((x0 + 2, top + 2, x1 - 2, bottom - 2))
        if not crop.extract_words():
            continue
        for bbox, rows in _text_strategy_candidates(crop):
            key = tuple(tuple(row) for row in rows)
            if key in seen:
                continue  # same table seen from two regions
            seen.add(key)
            pool.append((bbox, rows))

    def overlaps(a, b):
        width = min(a[2], b[2]) - max(a[0], b[0])
        height = min(a[3], b[3]) - max(a[1], b[1])
        if width <= 0 or height <= 0:
            return False
        smaller = min((a[2] - a[0]) * (a[3] - a[1]),
                      (b[2] - b[0]) * (b[3] - b[1]))
        return width * height > 0.1 * smaller

    # Fullest candidate first: a whole table beats the fragment of it
    # another region produced, and anything overlapping a ruled table
    # is that table read back as borderless, not a new one.
    accepted = list(ruled_bboxes)
    found = []
    for bbox, rows in sorted(
            pool, key=lambda item: -sum(len(row) for row in item[1])):
        if any(overlaps(bbox, other) for other in accepted):
            continue
        accepted.append(bbox)
        found.append((bbox, rows))
    return found


# Alternating row shading is drawn as one filled rectangle per
# row, and the line-based strategy reads the rectangle edges as
# ruling lines: horizontal edges form the rows, but no vertical
# edge separates the columns, so a shaded table arrives as one
# column of whole lines ("Widget A 10 $45.00") and an unshaded
# header above the rectangle stack is lost. A genuine one-column
# ruled list looks the same to the line strategy, so a
# single-column ruled table is only replaced when the text
# strategy reads the same region as a multi-column table under
# the usual shape and geometry gates, covering at least as many
# rows, without sweeping in a neighbouring ruled table. The
# text reading also recovers the unshaded header, because it
# reads the page rather than the rectangle stack. A shaded
# table whose text reading fails the gates, for example one
# with mostly long sentence cells, keeps the single-column
# reading with every word preserved.
def _reread_shaded_rows(page, ruled: list) -> list:
    """Replace single-column ruled tables that are really shaded
    multi-column tables with their text-strategy reading."""
    degenerate = [index for index, (_, rows) in enumerate(ruled)
                  if len(rows) >= 2
                  and max(len(row) for row in rows) == 1]
    if not degenerate:
        return ruled
    candidates = [candidate
                  for candidate in _text_strategy_candidates(page)
                  if max(len(row) for row in candidate[1]) >= 2]
    if not candidates:
        return ruled

    def overlap_area(a, b):
        width = min(a[2], b[2]) - max(a[0], b[0])
        height = min(a[3], b[3]) - max(a[1], b[1])
        return width * height if width > 0 and height > 0 else 0.0

    solid = [bbox for index, (bbox, _) in enumerate(ruled)
             if index not in degenerate]
    replaced = {}
    used = set()
    for index in degenerate:
        bbox, rows = ruled[index]
        area = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
        best = None
        for cand_index, (cand_bbox, cand_rows) in enumerate(candidates):
            if cand_index in used or len(cand_rows) < len(rows):
                continue
            # The reading must cover most of the rectangle stack,
            # and must not reach into a real ruled table beside
            # or below it, which would merge two tables into one.
            if overlap_area(bbox, cand_bbox) < 0.5 * area:
                continue
            if any(overlap_area(cand_bbox, other)
                   > 0.1 * min((cand_bbox[2] - cand_bbox[0])
                               * (cand_bbox[3] - cand_bbox[1]),
                               (other[2] - other[0])
                               * (other[3] - other[1]))
                   for other in solid):
                continue
            score = overlap_area(bbox, cand_bbox)
            if best is None or score > best[0]:
                best = (score, cand_index)
        if best is not None:
            used.add(best[1])
            cand_bbox, cand_rows = candidates[best[1]]
            # The rectangle stack anchors the reading: its first
            # whole line is either the header or the first data
            # row, so at most one row above the matching line
            # belongs to the table. Anything higher is a caption
            # the text strategy swept in, and it stays in the
            # page text instead. No match, for example when a
            # wrapped cell rejoined differently, keeps the
            # reading whole.
            def joined(row):
                return " ".join(" ".join(row).split()).lower()

            first_line = joined(rows[0])
            for pos, cand_row in enumerate(cand_rows):
                if joined(cand_row) == first_line:
                    cand_rows = cand_rows[max(0, pos - 1):]
                    break
            replaced[index] = (cand_bbox, cand_rows)
    return [replaced.get(index, item)
            for index, item in enumerate(ruled)]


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


# A rotated page, a landscape table page inside a portrait report, a
# page turned by a rotation tool, or a table drawn sideways with no
# rotation flag, carries the same text as an upright page, but both
# extraction strategies read coordinates as if the text ran left to
# right. The page used to come back as a table of fragments and
# reversed strings with no marker that anything was wrong. The fix
# is to turn the page, not the text: for a page whose characters
# mostly do not run left to right, try the other page-rotation
# values and keep the one that makes them readable, then extract
# from that copy. Pages that already read correctly are never
# touched, including a page whose rotation flag compensates for
# sideways-drawn content, and a page with a rotated sidebar or
# watermark next to upright text keeps the upright reading.
def _char_direction(char) -> tuple:
    """Unit text direction (a, b, c, d) from a character matrix.

    Readable text runs left to right and top to bottom, direction
    near (1, 0, 0, 1). Sideways text swaps the axes, and upside-down
    text negates them, which the upright flag alone cannot see:
    upside-down characters still report upright while their strings
    come out reversed.
    """
    matrix = char.get("matrix") or ()
    if len(matrix) < 4:
        return (1.0, 0.0, 0.0, 1.0) if char.get("upright", True) \
            else (0.0, 1.0, -1.0, 0.0)
    a, b, c, d = matrix[:4]
    scale_x = (a * a + b * b) ** 0.5 or 1.0
    scale_y = (c * c + d * d) ** 0.5 or 1.0
    return (a / scale_x, b / scale_x, c / scale_y, d / scale_y)


def _readable_share(page):
    """Share of the page's characters running left to right, or
    None when the page has no characters to judge by."""
    chars = page.chars
    if not chars:
        return None
    readable = 0
    for char in chars:
        a, b, c, d = _char_direction(char)
        if a > 0.7 and d > 0.7 and abs(b) < 0.7 and abs(c) < 0.7:
            readable += 1
    return readable / len(chars)


def _derotated_bytes(pdf_bytes: bytes, pages: list):
    """Copy of the PDF with unreadable pages turned upright, or
    None when every page already reads correctly or no rotation
    makes a bad page readable. Only the rotation flag changes; the
    page content is untouched."""
    groups: dict = {}
    for index, page in enumerate(pages):
        share = _readable_share(page)
        if share is None or share >= 0.5:
            continue
        directions = [tuple(round(v) for v in _char_direction(char))
                      for char in page.chars]
        dominant = max(set(directions), key=directions.count)
        # Pages turned the same way need the same correction, so a
        # long rotated report is tested once, not once per page.
        groups.setdefault((page.rotation or 0, dominant),
                          []).append(index)
    if not groups:
        return None
    try:
        import pymupdf  # lazy: only needed for rotated pages
    except ImportError:
        return None

    def with_rotations(rotations: dict) -> bytes:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
        try:
            for index, rotation in rotations.items():
                doc[index].set_rotation(rotation)
            return doc.tobytes()
        finally:
            doc.close()

    chosen: dict = {}
    try:
        for (current, _), indices in groups.items():
            first = indices[0]
            for candidate in (0, 90, 180, 270):
                if candidate == current % 360:
                    continue
                trial = with_rotations({first: candidate})
                with open_pdf(trial) as trial_pdf:
                    share = _readable_share(trial_pdf.pages[first])
                if share is not None and share >= 0.5:
                    chosen.update({index: candidate
                                   for index in indices})
                    break
        if not chosen:
            return None
        return with_rotations(chosen)
    except Exception:
        # A rewrite failure must not lose a document that extracted
        # before, however scrambled the rotated pages were.
        return None


# A long table flows onto the next page and the generator repeats
# the header row there so the page reads on its own. Read page by
# page, that one table used to come back as two or three tables,
# each with its own header, and the repeated headers had to be
# deleted and the fragments pasted together by hand before the
# result could be sorted or summed. The fragments are stitched
# back into one table, under the first header, only when every
# signal agrees it is one table continuing: the header row repeats
# exactly, the earlier fragment runs to the foot of its page, the
# later fragment starts at the head of the next page in the same
# columns, and no new caption sits above it (a running header,
# repeated word for word, and page numbers do not count). Two
# separate tables that merely share a header, a captioned table
# after a full page, and a continuation whose header is not
# repeated all stay separate, as they did before.
_CONTINUATION_BOTTOM_SHARE = 0.80  # fragment ends in the last fifth
_CONTINUATION_TOP_SHARE = 0.18     # fragment starts in the first fifth
_PAGE_NUMBER_LINE = re.compile(r"(page )?\d+( of \d+)?", re.IGNORECASE)


def _reading_order(placed: list) -> list:
    """(bbox, rows) pairs in reading order: top to bottom, then
    left to right. Tables at the same height have tops within a
    row of each other (a ruled grid starts above its first text
    line), so near-equal tops group together and the left table
    of a side-by-side pair comes first."""
    ordered = []
    group = []
    for item in sorted(placed, key=lambda item: item[0][1]):
        if group and item[0][1] - group[0][0][1] > 12:
            ordered += sorted(group, key=lambda i: i[0][0])
            group = []
        group.append(item)
    ordered += sorted(group, key=lambda i: i[0][0])
    return ordered


def _lines_above(words: list, top: float) -> set:
    """Normalised text lines above a table, page numbers aside."""
    lines: list = []  # [top, [words]] per text line, top to bottom
    for word in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if word["bottom"] > top - 2:
            continue
        if lines and abs(word["top"] - lines[-1][0]) <= 2:
            lines[-1][1].append(word["text"])
        else:
            lines.append([word["top"], [word["text"]]])
    return {line for _, parts in lines
            if not _PAGE_NUMBER_LINE.fullmatch(
                line := " ".join(parts).strip().lower())}


def _header_key(row: list):
    """Normalised header row, or None when it cannot be one: a
    header has at least two filled cells and is not all numbers,
    so a repeated data row never counts as a repeated header."""
    key = tuple(re.sub(r"\s+", " ", cell).strip().lower()
                for cell in row)
    filled = [cell for cell in key if cell]
    if len(filled) < 2:
        return None
    if all(_typed_cell(cell)[1] is not None for cell in filled):
        return None
    return key


def _stitch_continuations(pages: list, placed_pages: list) -> None:
    """Merge each repeated-header continuation fragment into the
    table it continues, in place. placed_pages holds, per page,
    the (bbox, rows, lines_above, page_height) of each table in
    reading order; rows lists are shared with the PageResults."""
    open_table = None  # the table a fragment on this page may join
    for page, placed in zip(pages, placed_pages):
        if not placed:
            open_table = None  # a page with no table breaks the chain
            continue
        stitched = False
        if open_table is not None:
            bbox, rows, above, height = placed[0]
            header = _header_key(rows[0]) if len(rows) >= 2 else None
            if (header is not None
                    and header == open_table["header"]
                    and len(rows[0]) == open_table["n_cols"]
                    and open_table["bbox"][3]
                    >= _CONTINUATION_BOTTOM_SHARE
                    * open_table["height"]
                    and bbox[1] <= _CONTINUATION_TOP_SHARE * height
                    and abs(bbox[0] - open_table["bbox"][0]) <= 16
                    and not (above - open_table["above"])):
                # One table continuing: keep its data rows under
                # the first header, drop the repeated header, and
                # follow the fragment so a third page can join too.
                open_table["rows"].extend(rows[1:])
                open_table["bbox"] = bbox
                open_table["above"] = above
                open_table["height"] = height
                page.tables.remove(rows)
                if not page.tables:
                    page.continued_from = open_table["page_number"]
                stitched = True
        if page.tables:
            bbox, rows, above, height = placed[-1]
            if not (stitched and len(placed) == 1):
                open_table = {
                    "rows": rows,
                    "header": _header_key(rows[0])
                    if len(rows) >= 2 else None,
                    "n_cols": len(rows[0]) if rows else 0,
                    "bbox": bbox,
                    "above": above,
                    "height": height,
                    "page_number": page.page_number,
                }
                if open_table["header"] is None:
                    open_table = None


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

        # Turn sideways or upside-down pages upright before reading
        # them; see _derotated_bytes. None means no page needed it.
        derotated = _derotated_bytes(pdf_bytes, pdf.pages)
        if derotated is not None:
            with open_pdf(derotated) as turned:
                return _extract_open_pdf(turned)
        return _extract_open_pdf(pdf)


def _extract_open_pdf(pdf) -> list[PageResult]:
    """Tables + text for every page of an opened PDF."""
    results: list[PageResult] = []
    placed_pages: list = []
    total_text_chars = 0
    for i, page in enumerate(pdf.pages, start=1):
        # Footnote markers back onto their host line before
        # any reading of the page; see the function.
        _normalize_superscript_markers(page)
        text = page.extract_text() or ""
        total_text_chars += len(text.strip())

        ruled = []
        for candidate in page.find_tables() or []:
            cleaned = _merge_currency_columns(
                _clean_table(candidate.extract()))
            if cleaned:
                ruled.append((candidate.bbox, cleaned))
        if ruled and text.strip():
            # Row shading reads as a single-column ruled table;
            # recover the columns before looking beside it.
            ruled = _reread_shaded_rows(page, ruled)
            # A borderless table can share the page with a ruled
            # one. Checking only when no ruled table exists used
            # to drop it silently, so look in the regions outside
            # the ruled tables too and merge in reading order.
            placed = _reading_order(
                ruled + _borderless_beside_ruled(
                    page, [bbox for bbox, _ in ruled]))
        elif ruled:
            placed = _reading_order(ruled)
        elif text.strip():
            # No ruling lines on this page: try the text-position
            # strategy so borderless tables still extract. The
            # shape gate inside keeps prose pages as text lines.
            placed = _reading_order(_text_strategy_candidates(page))
        else:
            placed = []

        words = page.extract_words() if placed else []
        placed_pages.append([
            (bbox, rows, _lines_above(words, bbox[1]), page.height)
            for bbox, rows in placed])
        text_lines = [ln for ln in (text.splitlines()) if ln.strip()]
        results.append(PageResult(
            page_number=i,
            tables=[rows for _, rows in placed],
            text_lines=text_lines))

    # A table split across pages with its header repeated comes
    # back as one table; see _stitch_continuations.
    _stitch_continuations(results, placed_pages)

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
    percentages, dates, times, or measurements are written as
    typed values with matching display formats, so totals can be
    summed and amounts, start times, and weights sorted in Excel.
    Headers stay text. See
    _typed_cell for what stays text.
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
        elif page.continued_from is not None:
            # The page held only the continuation of an earlier
            # table, stitched into that page's sheet. Point there
            # instead of repeating the fragment as loose text.
            note = (f"(table continued from page "
                    f"{page.continued_from}; see that sheet)")
            _write_xlsx_cell(ws, row, 1, note, typed=False)
            note_width(1, note)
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


def _to_delimited(pages: list[PageResult], delimiter: str) -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=delimiter)
    for page in pages:
        if page.tables:
            for t_idx, table in enumerate(page.tables, start=1):
                writer.writerow([f"# Page {page.page_number}, Table {t_idx}"])
                writer.writerows(
                    [[_csv_cell(cell) for cell in row] for row in table])
                writer.writerow([])
        elif page.continued_from is not None:
            writer.writerow([
                f"# Page {page.page_number} (table continued from "
                f"page {page.continued_from})"])
            writer.writerow([])
        else:
            writer.writerow([f"# Page {page.page_number} (text)"])
            for line in page.text_lines:
                writer.writerow([_csv_cell(line)])
            writer.writerow([])
    return buf.getvalue().encode("utf-8")


def to_csv(pages: list[PageResult]) -> bytes:
    """All tables flattened into one CSV, with page/table marker rows.

    Cell text is verbatim except for the formula guard in _csv_cell.
    """
    return _to_delimited(pages, ",")


def to_tsv(pages: list[PageResult]) -> bytes:
    """All tables flattened into one TSV, with page/table marker rows.

    Same layout and formula guard as CSV, tab-delimited, so amounts
    containing commas need no quoting. Cells containing a tab, quote,
    or newline are quoted by the csv module, as in CSV output.
    """
    return _to_delimited(pages, "\t")


def to_json(pages: list[PageResult]) -> bytes:
    payload = {"pages": []}
    for p in pages:
        entry = {"page": p.page_number, "tables": p.tables,
                 "text_lines": p.text_lines}
        if p.continued_from is not None:
            entry["continued_from"] = p.continued_from
        payload["pages"].append(entry)
    return json.dumps(payload, indent=2).encode("utf-8")


def convert_pdf(pdf_bytes: bytes, max_pages: int, output_format: str = "xlsx") -> tuple[bytes, str, int, int]:
    """Full pipeline. Returns (file_bytes, extension, n_pages, n_tables)."""
    fmt = (output_format or "xlsx").lower()
    if fmt not in ("xlsx", "csv", "tsv", "json"):
        raise ValueError("format must be one of: xlsx, csv, tsv, json")

    pages = extract_pages(pdf_bytes, max_pages=max_pages)
    n_tables = sum(len(p.tables) for p in pages)

    if fmt == "xlsx":
        return to_xlsx(pages), "xlsx", len(pages), n_tables
    if fmt == "csv":
        return to_csv(pages), "csv", len(pages), n_tables
    if fmt == "tsv":
        return to_tsv(pages), "tsv", len(pages), n_tables
    return to_json(pages), "json", len(pages), n_tables
