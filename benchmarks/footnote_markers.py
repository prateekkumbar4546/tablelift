"""Superscript footnote markers benchmark: markers on headers,
labels, and amounts, plus guards.

Financial statements and reports hang a small raised marker on
a header, a row label, or an amount, with the note itself
below the table. Read by word position, the marker sits on its
own visual line above its host row, so a borderless table
gains a fake row holding only the marker, and a ruled table
keeps the marker as a stray first line inside the cell. A
two-digit marker can also be clipped to one digit by the
inferred table edge. Either way the amount a reader wants to
sum is separated from its note reference, or the header no
longer matches the same header on the next page.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score is
cell-level F1 (a predicted cell counts when its text matches a
ground-truth cell, counted with multiplicity), plus an
exact-table count: a predicted table counts when its rows
match a ground-truth table exactly. The ground truth keeps
the marker on its host cell as a superscript character, the
way a reader sees it. Guards check that a plain table, a
smaller-font column set on the same baseline, product codes
at full size, and prose with a citation marker are unchanged.

Run from the project root:
    .venv/bin/python benchmarks/footnote_markers.py
"""
from __future__ import annotations

import io
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from reportlab.lib import colors  # noqa: E402
from reportlab.lib.pagesizes import LETTER  # noqa: E402
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from src.converter import extract_pages  # noqa: E402

_SHEET = getSampleStyleSheet()
_BODY = _SHEET["BodyText"]
_SMALL = ParagraphStyle("small", parent=_BODY, fontSize=8, leading=10)
GRID = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)])
BOOKTABS = TableStyle([
    ("LINEABOVE", (0, 0), (-1, 0), 1, colors.black),
    ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
    ("LINEBELOW", (0, -1), (-1, -1), 1, colors.black)])


def _cells(rows):
    """Rows of Paragraphs; a trailing ^x in a cell is set as a
    superscript marker, the way a statement prints it."""
    out = []
    for row in rows:
        cells = []
        for cell in row:
            if "^" in cell:
                host, marker = cell.split("^", 1)
                cell = f"{host}<super>{marker}</super>"
            cells.append(Paragraph(cell, _BODY))
        out.append(cells)
    return out


_SUPER = str.maketrans("0123456789ab", "⁰¹²³⁴⁵⁶⁷⁸⁹ᵃᵇ")


def _truth(rows):
    out = []
    for row in rows:
        cells = []
        for cell in row:
            if "^" in cell:
                host, marker = cell.split("^", 1)
                cell = host + marker.translate(_SUPER)
            cells.append(cell)
        out.append(cells)
    return out


BASIC = [["Item", "Qty", "Total^1"],
         ["Widget A^2", "10", "$45.00^1"],
         ["Widget B", "3", "$38.97^*"],
         ["Gadget", "7^3", "12.5%^2"],
         ["Gizmo", "2", "$9.99^12"]]
SYMBOLS = [["Item", "Qty", "Total^*"],
           ["Widget A", "10", "$45.00^†"],
           ["Widget B^‡", "3", "$38.97^†"],
           ["Gadget", "7", "$70.00^*"]]
LETTER_MARKERS = [["Region", "Orders^a", "Revenue"],
          ["North", "1,204", "$52,110^a"],
          ["South", "986", "$41,870"],
          ["East", "1,512^b", "$66,305^a"]]
CODE = [["Item", "Qty", "Total^1"],
        ["Widget A", "10", "USD 45.00^1"],
        ["Widget B", "3", "USD 38.97"],
        ["Gadget", "7", "EUR 70.00^2"],
        ["Gizmo", "2", "USD 9.99"]]
FINANCIAL = [["Region", "Revenue^1", "Costs^2", "Margin^3"],
             ["North", "$52,110^1", "$31,400", "39.7%^3"],
             ["South", "$41,870", "$25,900^2", "38.1%"],
             ["East", "$66,305^1", "$39,750", "40.0%^3"]]
EXPONENT = [["Unit", "Factor", "Period"],
            ["Thousand", "10^3", "batch"],
            ["Million", "10^6", "yearly"],
            ["Billion", "10^9", "yearly"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
CODES = [["Item", "Sku", "Total"],
         ["Widget A2", "00123", "$45.00"],
         ["Widget B10", "00456", "$38.97"],
         ["Gadget X9", "00789", "$70.00"]]
PROSE = ("The quarter closed with strong demand across all "
         "regions<super>1</super> and channels, and the team "
         "expects similar growth in the next period as new "
         "stores open and existing ones expand their "
         "assortment for customers in every market served.")


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _small_column_pdf():
    rows = [[Paragraph("Item", _BODY), Paragraph("Qty", _BODY),
             Paragraph("Note", _BODY)],
            [Paragraph("Widget A", _BODY), Paragraph("10", _BODY),
             Paragraph("restocked", _SMALL)],
            [Paragraph("Widget B", _BODY), Paragraph("3", _BODY),
             Paragraph("clearance", _SMALL)],
            [Paragraph("Gadget", _BODY), Paragraph("7", _BODY),
             Paragraph("seasonal", _SMALL)]]
    return _make_pdf([Table(rows, colWidths=[120, 60, 110])])


SMALL_COLUMN = [["Item", "Qty", "Note"],
                ["Widget A", "10", "restocked"],
                ["Widget B", "3", "clearance"],
                ["Gadget", "7", "seasonal"]]

# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("markers on header, label, and amounts, borderless",
     _make_pdf([Table(_cells(BASIC), colWidths=[140, 70, 110])]),
     [_truth(BASIC)], False),
    ("markers on header, label, and amounts, ruled",
     _make_pdf([Table(_cells(BASIC), colWidths=[140, 70, 110],
                      style=GRID)]),
     [_truth(BASIC)], False),
    ("markers under booktabs rules",
     _make_pdf([Table(_cells(BASIC), colWidths=[140, 70, 110],
                      style=BOOKTABS)]),
     [_truth(BASIC)], False),
    ("asterisk and dagger markers, borderless",
     _make_pdf([Table(_cells(SYMBOLS), colWidths=[140, 70, 110])]),
     [_truth(SYMBOLS)], False),
    ("letter markers, borderless",
     _make_pdf([Table(_cells(LETTER_MARKERS), colWidths=[110, 90, 110])]),
     [_truth(LETTER_MARKERS)], False),
    ("markers on currency-code amounts, borderless",
     _make_pdf([Table(_cells(CODE), colWidths=[120, 60, 120])]),
     [_truth(CODE)], False),
    ("markers across a four-column statement, borderless",
     _make_pdf([Table(_cells(FINANCIAL),
                      colWidths=[90, 100, 100, 90])]),
     [_truth(FINANCIAL)], False),
    ("markers with the notes below the table, borderless",
     _make_pdf([Table(_cells(BASIC), colWidths=[140, 70, 110]),
                Spacer(1, 6),
                Paragraph("1. Includes tax. 2. Restocked in "
                          "March. 3. Provisional count.",
                          _SMALL)]),
     [_truth(BASIC)], False),
    ("exponent keeps its meaning, borderless",
     _make_pdf([Table(_cells(EXPONENT), colWidths=[110, 80, 110])]),
     [_truth(EXPONENT)], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: smaller-font column on the baseline unchanged",
     _small_column_pdf(), [SMALL_COLUMN], True),
    ("guard: product codes at full size unchanged",
     _make_pdf([Table(CODES, colWidths=[120, 80, 80])]),
     [CODES], True),
    ("guard: prose with a citation marker stays prose",
     _make_pdf([Paragraph(PROSE, _BODY)]), [], True),
]


def _norm(cell):
    return re.sub(r"\s+", " ", str(cell or "")).strip().lower()


def _score(ground_truth, predicted):
    gt = Counter(_norm(c) for t in ground_truth for r in t for c in r
                 if _norm(c))
    pred = Counter(_norm(c) for t in predicted for r in t
                   for c in r if _norm(c))
    tp = sum((gt & pred).values())
    precision = tp / sum(pred.values()) if pred else 0.0
    recall = tp / sum(gt.values()) if gt else 0.0
    if not gt and not pred:
        f1 = 1.0
    else:
        f1 = (2 * precision * recall / (precision + recall)
              if precision + recall else 0.0)
    gt_tables = Counter(tuple(tuple(_norm(c) for c in r) for r in t)
                        for t in ground_truth)
    pred_tables = Counter(tuple(tuple(_norm(c) for c in r) for r in t)
                          for t in predicted)
    exact = sum((gt_tables & pred_tables).values())
    return f1, exact


def main():
    f1s = []
    exact_total = 0
    table_total = 0
    for name, pdf_bytes, ground_truth, is_guard in CASES:
        pages = extract_pages(pdf_bytes, max_pages=10)
        predicted = [t for page in pages for t in page.tables]
        f1, exact = _score(ground_truth, predicted)
        print(f"{name}: cell F1 {f1:.4f}, tables {len(predicted)} "
              f"predicted / {len(ground_truth)} true, "
              f"{exact} exact")
        if not is_guard:
            f1s.append(f1)
            exact_total += exact
            table_total += len(ground_truth)
    print(f"footnote markers slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
