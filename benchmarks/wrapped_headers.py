"""Wrapped headers benchmark: a borderless table whose header
cells wrap onto a second line, plus guards.

A ruled table says where the header row ends, so a wrapped
header stays one cell. A borderless table is read by word
position, one visual line per row, so the second header line
arrives as a fake data row under the first, and a header word
that runs past the right edge the data columns suggest is
clipped mid-word, with the rest of the word lost. The header
is the row a reader sorts and filters by, so a split or
clipped header quietly mislabels every column under it.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score is
cell-level F1 (a predicted cell counts when its text matches a
ground-truth cell, counted with multiplicity), plus an
exact-table count: a predicted table counts when its rows
match a ground-truth table exactly. Guards check that a plain
single-line header, a section header row above the header, a
two-row group header with year labels, an all-text table, a
ruled wrapped header, a wrapped description cell, and a prose
page are unchanged.

Run from the project root:
    .venv/bin/python benchmarks/wrapped_headers.py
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
_HEAD = ParagraphStyle("head", parent=_SHEET["BodyText"],
                       fontName="Helvetica-Bold", fontSize=10,
                       leading=12)
DATA = [["A-101", "10", "$45.00"],
        ["A-102", "3", "$38.97"],
        ["A-103", "7", "$25.00"],
        ["A-104", "12", "$60.00"]]
ONE_WRAP = [["Customer account number", "Qty", "Total"]] + DATA
ALL_WRAP = [["Customer account number", "Quantity ordered",
             "Total amount due"]] + DATA
FOUR_WRAP = [["Region name", "Orders placed", "Returns received",
              "Revenue booked"],
             ["North", "1,204", "31", "$52,110"],
             ["South", "986", "24", "$41,870"],
             ["East", "1,512", "40", "$66,305"]]
CLIPPED = [["Customer account", "Total amount"],
           ["North region", "$1,204.50"],
           ["South region", "$986.00"],
           ["East region", "$1,512.25"],
           ["West region", "$873.00"]]
SECTION = [["Fruit", "", ""],
           ["Item", "Qty", "Total"],
           ["Apple", "10", "$5.00"],
           ["Pear", "4", "$2.00"],
           ["Kale", "2", "$3.50"]]
GROUP = [["", "2025", "2026"],
         ["Region", "Orders", "Orders"],
         ["North", "10", "12"],
         ["South", "8", "9"],
         ["East", "7", "11"]]
ALL_TEXT = [["Customer", "City", "Status"],
            ["Acme", "Dallas", "Active"],
            ["Globex", "Austin", "Paused"],
            ["Initech", "Plano", "Active"]]
PROSE = ("The quarter closed with strong demand across all regions "
         "and channels, and the team expects similar growth in the "
         "next period as new stores open and existing ones expand "
         "their assortment for customers in every market served.")


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _header_table(rows, widths, style=None):
    cells = [[Paragraph(cell, _HEAD) if index == 0 else cell
              for cell in row] for index, row in enumerate(rows)]
    return Table(cells, colWidths=widths, style=style)


_BOOKTABS = TableStyle([
    ("LINEABOVE", (0, 0), (-1, 0), 1, colors.black),
    ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
    ("LINEBELOW", (0, -1), (-1, -1), 1, colors.black)])
_SHADED_HEAD = TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)])
_GRID = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)])

# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("one wrapped header, borderless",
     _make_pdf([_header_table(ONE_WRAP, [90, 60, 80])]),
     [ONE_WRAP], False),
    ("every header wrapped, borderless",
     _make_pdf([_header_table(ALL_WRAP, [90, 70, 80])]),
     [ALL_WRAP], False),
    ("every header wrapped, booktabs rules",
     _make_pdf([_header_table(ALL_WRAP, [90, 70, 80], _BOOKTABS)]),
     [ALL_WRAP], False),
    ("every header wrapped, shaded header",
     _make_pdf([_header_table(ALL_WRAP, [90, 70, 80], _SHADED_HEAD)]),
     [ALL_WRAP], False),
    ("two-line headers with explicit breaks",
     _make_pdf([Table(
         [[Paragraph("Customer<br/>account", _HEAD),
           Paragraph("Total<br/>amount", _HEAD)],
          ["North", "$100"], ["South", "$80"], ["East", "$95"]],
         colWidths=[110, 110])]),
     [[["Customer account", "Total amount"],
       ["North", "$100"], ["South", "$80"], ["East", "$95"]]], False),
    ("wrapped headers, four columns",
     _make_pdf([_header_table(FOUR_WRAP, [80, 80, 90, 90])]),
     [FOUR_WRAP], False),
    ("single-line header clipped by narrow data",
     _make_pdf([_header_table(CLIPPED, [110, 110])]),
     [CLIPPED], False),
    ("wrapped headers under a caption",
     _make_pdf([Paragraph("Quarterly account summary by region",
                          _SHEET["BodyText"]),
                Spacer(1, 12),
                _header_table(ALL_WRAP, [90, 70, 80])]),
     [ALL_WRAP], False),
    ("guard: plain single-line header unchanged",
     _make_pdf([Table([["Customer", "Qty", "Total"]] + DATA,
                      colWidths=[90, 60, 80])]),
     [[["Customer", "Qty", "Total"]] + DATA], True),
    ("guard: section header row stays its own row",
     _make_pdf([Table(SECTION, colWidths=[120, 60, 80])]),
     [SECTION], True),
    ("guard: group header with years stays two rows",
     _make_pdf([Table(GROUP, colWidths=[120, 80, 80])]),
     [GROUP], True),
    ("guard: all-text table unchanged",
     _make_pdf([Table(ALL_TEXT, colWidths=[120, 100, 100])]),
     [ALL_TEXT], True),
    ("guard: ruled wrapped header unchanged",
     _make_pdf([_header_table(ALL_WRAP, [90, 70, 80], _GRID)]),
     [ALL_WRAP], True),
    ("guard: wrapped description cell unchanged",
     _make_pdf([Table(
         [["Item", "Qty", "Total"],
          [Paragraph("Professional services for system integration",
                     _SHEET["BodyText"]), "10", "$45.00"],
          ["Widget B", "3", "$38.97"],
          ["Gadget", "7", "$70.00"]],
         colWidths=[150, 60, 80])]),
     [[["Item", "Qty", "Total"],
       ["Professional services for system integration",
        "10", "$45.00"],
       ["Widget B", "3", "$38.97"],
       ["Gadget", "7", "$70.00"]]], True),
    ("guard: prose page stays prose",
     _make_pdf([Paragraph(PROSE, _SHEET["BodyText"])]), [], True),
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
    print(f"wrapped headers slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
