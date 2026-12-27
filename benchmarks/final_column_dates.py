"""Final-column dates benchmark: spelled-out dates and spaced
percentages in the last column, plus guards.

Schedules and statements often end a row with a date written
out, "12 Jan 2026" or "Jan 12, 2026", or a share written
"12.5 %", under a short header such as "Date" or "Share".
Read by word position, the inferred table edge follows the
narrow header, the last word of the date sits past that edge,
and the geometry gate reads the cut lines as prose and
rejects the whole table. The same date in a middle column,
or set as one token such as "2026-01-12", reads fine, so the
loss depends only on where the column sits.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score is
cell-level F1 (a predicted cell counts when its text matches a
ground-truth cell, counted with multiplicity), plus an
exact-table count: a predicted table counts when its rows
match a ground-truth table exactly. Guards check that a plain
table, a ruled date table, dates in a middle column, and
slash dates are unchanged, and that a month and year with no
day, a clipped description column, and a prose page keep
the old behaviour.

Run from the project root:
    .venv/bin/python benchmarks/final_column_dates.py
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
from reportlab.lib.styles import getSampleStyleSheet  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    Paragraph,
    SimpleDocTemplate,
    Table,
    TableStyle,
)

from src.converter import extract_pages  # noqa: E402

_SHEET = getSampleStyleSheet()
GRID = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)])
BOOKTABS = TableStyle([
    ("LINEABOVE", (0, 0), (-1, 0), 1, colors.black),
    ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
    ("LINEBELOW", (0, -1), (-1, -1), 1, colors.black)])

DAY_FIRST = [["Event", "Qty", "Date"],
             ["Launch", "10", "12 Jan 2026"],
             ["Review", "3", "20 Feb 2026"],
             ["Audit", "7", "5 Mar 2026"],
             ["Close", "2", "28 Mar 2026"]]
MONTH_FIRST = [["Event", "Qty", "Date"],
               ["Launch", "10", "Jan 12, 2026"],
               ["Review", "3", "Feb 20, 2026"],
               ["Audit", "7", "Mar 5, 2026"]]
FULL_MONTH = [["Event", "Qty", "Date"],
              ["Launch", "10", "12 January 2026"],
              ["Review", "3", "20 February 2026"],
              ["Audit", "7", "5 March 2026"]]
MIXED_FORMATS = [["Event", "Qty", "Date"],
                 ["Launch", "10", "2026-01-12"],
                 ["Review", "3", "20 Feb 2026"],
                 ["Audit", "7", "Mar 5, 2026"],
                 ["Close", "2", "2026-03-28"]]
FOUR_COL = [["Region", "Orders", "Revenue", "Date"],
            ["North", "1,204", "$52,110", "12 Jan 2026"],
            ["South", "986", "$41,870", "20 Feb 2026"],
            ["East", "1,512", "$66,305", "5 Mar 2026"]]
PERCENT_SPACE = [["Region", "Qty", "Share"],
                 ["North", "10", "12.5 %"],
                 ["South", "3", "38.1 %"],
                 ["East", "7", "40.0 %"]]
SPACED_NEGATIVE = [["Item", "Qty", "Net"],
                   ["Alpha", "10", "- 1,234.56"],
                   ["Beta", "3", "- 38.97"],
                   ["Gamma", "7", "- 70.00"]]
EMPTY_CELL = [["Event", "Qty", "Date"],
              ["Launch", "10", "12 Jan 2026"],
              ["Review", "3", ""],
              ["Audit", "7", "5 Mar 2026"],
              ["Close", "2", "28 Mar 2026"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
MIDDLE_DATES = [["Event", "Date", "Qty"],
                ["Launch", "12 Jan 2026", "10"],
                ["Review", "20 Feb 2026", "3"],
                ["Audit", "5 Mar 2026", "7"]]
SLASH_DATES = [["Event", "Qty", "Date"],
               ["Launch", "10", "01/12/2026"],
               ["Review", "3", "02/20/2026"],
               ["Audit", "7", "03/05/2026"]]
# A month and year with no day is not a full date, and a
# description column is not a typed value: both keep the old
# behaviour, no table, with the words in the page text.
MONTH_YEAR = [["Item", "Qty", "Period"],
              ["Alpha", "10", "Jan 2026"],
              ["Beta", "3", "Feb 2026"],
              ["Gamma", "7", "Mar 2026"]]
DESCRIPTION = [["Item", "Qty", "Note"],
               ["Alpha", "10", "restocked in March"],
               ["Beta", "3", "clearance sale soon"],
               ["Gamma", "7", "seasonal display only"]]
PROSE = ("The quarter closed with strong demand across all regions "
         "and channels, and the team expects similar growth in the "
         "next period as new stores open and existing ones expand "
         "their assortment for customers in every market served.")


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("day-first spelled dates in the final column, borderless",
     _make_pdf([Table(DAY_FIRST, colWidths=[110, 60, 110])]),
     [DAY_FIRST], False),
    ("month-first spelled dates in the final column, borderless",
     _make_pdf([Table(MONTH_FIRST, colWidths=[110, 60, 110])]),
     [MONTH_FIRST], False),
    ("full month names in the final column, borderless",
     _make_pdf([Table(FULL_MONTH, colWidths=[110, 60, 130])]),
     [FULL_MONTH], False),
    ("mixed date formats in the final column, borderless",
     _make_pdf([Table(MIXED_FORMATS, colWidths=[110, 60, 110])]),
     [MIXED_FORMATS], False),
    ("dates closing a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[90, 70, 100, 110])]),
     [FOUR_COL], False),
    ("dates in the final column under booktabs rules",
     _make_pdf([Table(DAY_FIRST, colWidths=[110, 60, 110],
                      style=BOOKTABS)]),
     [DAY_FIRST], False),
    ("percentages with a space in the final column, borderless",
     _make_pdf([Table(PERCENT_SPACE, colWidths=[110, 60, 90])]),
     [PERCENT_SPACE], False),
    ("spaced negative amounts in the final column, borderless",
     _make_pdf([Table(SPACED_NEGATIVE, colWidths=[110, 60, 110])]),
     [SPACED_NEGATIVE], False),
    ("final-column dates with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[110, 60, 110])]),
     [EMPTY_CELL], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled final-column dates unchanged",
     _make_pdf([Table(DAY_FIRST, colWidths=[110, 60, 110],
                      style=GRID)]),
     [DAY_FIRST], True),
    ("guard: dates in a middle column unchanged",
     _make_pdf([Table(MIDDLE_DATES, colWidths=[110, 110, 60])]),
     [MIDDLE_DATES], True),
    ("guard: slash dates stay as written",
     _make_pdf([Table(SLASH_DATES, colWidths=[110, 60, 90])]),
     [SLASH_DATES], True),
    ("guard: month and year with no day stays unrepaired",
     _make_pdf([Table(MONTH_YEAR, colWidths=[110, 60, 90])]),
     [], True),
    ("guard: clipped description column keeps old behaviour",
     _make_pdf([Table(DESCRIPTION, colWidths=[110, 60, 130])]),
     [[row[:2] + [row[2].split()[0]] for row in DESCRIPTION]],
     True),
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
    print(f"final-column dates slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
