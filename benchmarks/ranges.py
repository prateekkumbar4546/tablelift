"""Ranges benchmark: value ranges split or clipped by extraction.

Reports and schedules write a range as two typed values with a
separator between them: "10 - 15 %", "$100 - $200",
"Jan 12, 2026 - Jan 20, 2026", "2026-01-12 - 2026-01-20".
Read by word position, a range fails two ways the single
values it is built from do not. In the final column under a
short header, the second endpoint sits past the inferred
table edge, and the clipped-column repair rejects the range
because a range is not itself a typed value, so the whole
table is rejected as prose or kept with the range cut in
half. In any column, the aligned gap around the separator
can read as a column boundary, so the range lands in two or
three columns under one header and empty ones beside it.
The same range set as one token, "10-15%", or in a middle
column with room around it, reads fine.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score
is cell-level F1 (a predicted cell counts when its text
matches a ground-truth cell, counted with multiplicity),
plus an exact-table count: a predicted table counts when
its rows match a ground-truth table exactly. Guards check
that a plain table, a ruled range table, a middle-column
range, an unspaced range, a labelled pair of bound columns,
an unlabelled negative column, a clipped description
column, and a prose page keep the old behaviour. A range
stays text in the workbook: it is two values, and typing it
as one number would invent a value the document never
stated.

Run from the project root:
    .venv/bin/python benchmarks/ranges.py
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

EN_DASH = "\u2013"
PCT_FINAL = [["Item", "Qty", "Share"],
             ["Alpha", "10", "10 - 15 %"],
             ["Beta", "3", "20 - 25 %"],
             ["Gamma", "7", "5 - 8 %"]]
PCT_BOTH = [["Item", "Qty", "Share"],
            ["Alpha", "10", "10% - 15%"],
            ["Beta", "3", "20% - 25%"],
            ["Gamma", "7", "5% - 8%"]]
PCT_EN_DASH = [["Item", "Qty", "Share"],
               ["Alpha", "10", f"10 {EN_DASH} 15 %"],
               ["Beta", "3", f"20 {EN_DASH} 25 %"],
               ["Gamma", "7", f"5 {EN_DASH} 8 %"]]
NUM_FINAL = [["Item", "Qty", "Range"],
             ["Alpha", "10", "100 - 200"],
             ["Beta", "3", "300 - 450"],
             ["Gamma", "7", "50 - 80"]]
MONEY_FINAL = [["Item", "Qty", "Price"],
               ["Alpha", "10", "$100 - $200"],
               ["Beta", "3", "$300 - $450"],
               ["Gamma", "7", "$50 - $80"]]
MONEY_MIDDLE = [["Item", "Price", "Qty"],
                ["Alpha", "$100 - $200", "10"],
                ["Beta", "$300 - $450", "3"],
                ["Gamma", "$50 - $80", "7"]]
FULL_DATE_FINAL = [["Event", "Qty", "Period"],
                   ["Launch", "10", "Jan 12, 2026 - Jan 20, 2026"],
                   ["Review", "3", "Feb 3, 2026 - Feb 9, 2026"],
                   ["Audit", "7", "Mar 5, 2026 - Mar 11, 2026"]]
ISO_MIDDLE = [["Event", "Period", "Qty"],
              ["Launch", "2026-01-12 - 2026-01-20", "10"],
              ["Review", "2026-02-03 - 2026-02-09", "3"],
              ["Audit", "2026-03-05 - 2026-03-11", "7"]]
ISO_FINAL = [["Event", "Qty", "Period"],
             ["Launch", "10", "2026-01-12 - 2026-01-20"],
             ["Review", "3", "2026-02-03 - 2026-02-09"],
             ["Audit", "7", "2026-03-05 - 2026-03-11"]]
DAY_MONTH_FINAL = [["Event", "Qty", "Period"],
                   ["Launch", "10", "12 Jan - 20 Jan"],
                   ["Review", "3", "3 Feb - 9 Feb"],
                   ["Audit", "7", "5 Mar - 11 Mar"]]
YEAR_END_FINAL = [["Event", "Qty", "Period"],
                  ["Launch", "10", "Jan 12 - 20, 2026"],
                  ["Review", "3", "Feb 3 - 9, 2026"],
                  ["Audit", "7", "Mar 5 - 11, 2026"]]
TO_FINAL = [["Item", "Qty", "Share"],
            ["Alpha", "10", "10 to 15 %"],
            ["Beta", "3", "20 to 25 %"],
            ["Gamma", "7", "5 to 8 %"]]
YEAR_FINAL = [["Item", "Qty", "Years"],
              ["Alpha", "10", "2020 - 2024"],
              ["Beta", "3", "2018 - 2022"],
              ["Gamma", "7", "2021 - 2025"]]
NEG_FINAL = [["Item", "Qty", "Change"],
             ["Alpha", "10", "-15 - -5 %"],
             ["Beta", "3", "-8 - -2 %"],
             ["Gamma", "7", "-20 - -10 %"]]
EMPTY_CELL = [["Item", "Qty", "Share"],
              ["Alpha", "10", "10 - 15 %"],
              ["Beta", "3", ""],
              ["Gamma", "7", "5 - 8 %"],
              ["Delta", "2", "30 - 40 %"]]
FOUR_COL = [["Region", "Orders", "Revenue", "Share"],
            ["North", "1,204", "$52,110", "10 - 15 %"],
            ["South", "986", "$41,870", "20 - 25 %"],
            ["East", "1,512", "$66,305", "5 - 8 %"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
PCT_MIDDLE = [["Item", "Share", "Qty"],
              ["Alpha", "10 - 15 %", "10"],
              ["Beta", "20 - 25 %", "3"],
              ["Gamma", "5 - 8 %", "7"]]
PCT_UNSPACED = [["Item", "Qty", "Share"],
                ["Alpha", "10", "10-15%"],
                ["Beta", "3", "20-25%"],
                ["Gamma", "7", "5-8%"]]
LABELLED_BOUNDS = [["Item", "Low", "High"],
                   ["Alpha", "100", "200"],
                   ["Beta", "300", "450"],
                   ["Gamma", "50", "80"]]
# An unlabelled column of negatives beside a number column is
# two columns, not a range: the joined text has no separator.
NEGATIVE_COLUMN = [["Item", "Amount", ""],
                   ["Alpha", "100", "-200"],
                   ["Beta", "300", "-450"],
                   ["Gamma", "50", "-80"]]
DESCRIPTION = [["Item", "Qty", "Note"],
               ["Alpha", "10", "restocked - March"],
               ["Beta", "3", "clearance - soon"],
               ["Gamma", "7", "seasonal - only"]]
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
    ("percent ranges in the final column, borderless",
     _make_pdf([Table(PCT_FINAL, colWidths=[110, 60, 110])]),
     [PCT_FINAL], False),
    ("percent ranges with both signs, borderless",
     _make_pdf([Table(PCT_BOTH, colWidths=[110, 60, 110])]),
     [PCT_BOTH], False),
    ("percent ranges with an en dash, borderless",
     _make_pdf([Table(PCT_EN_DASH, colWidths=[110, 60, 110])]),
     [PCT_EN_DASH], False),
    ("number ranges in the final column, borderless",
     _make_pdf([Table(NUM_FINAL, colWidths=[110, 60, 110])]),
     [NUM_FINAL], False),
    ("money ranges in the final column, borderless",
     _make_pdf([Table(MONEY_FINAL, colWidths=[110, 60, 120])]),
     [MONEY_FINAL], False),
    ("money ranges in a middle column, borderless",
     _make_pdf([Table(MONEY_MIDDLE, colWidths=[110, 120, 60])]),
     [MONEY_MIDDLE], False),
    ("full date ranges in the final column, borderless",
     _make_pdf([Table(FULL_DATE_FINAL, colWidths=[90, 50, 200])]),
     [FULL_DATE_FINAL], False),
    ("ISO date ranges in a middle column, borderless",
     _make_pdf([Table(ISO_MIDDLE, colWidths=[100, 170, 50])]),
     [ISO_MIDDLE], False),
    ("ISO date ranges in the final column, borderless",
     _make_pdf([Table(ISO_FINAL, colWidths=[100, 50, 170])]),
     [ISO_FINAL], False),
    ("day and month ranges in the final column, borderless",
     _make_pdf([Table(DAY_MONTH_FINAL, colWidths=[110, 60, 120])]),
     [DAY_MONTH_FINAL], False),
    ("month ranges with the year at the end, borderless",
     _make_pdf([Table(YEAR_END_FINAL, colWidths=[110, 60, 130])]),
     [YEAR_END_FINAL], False),
    ("ranges written with to, borderless",
     _make_pdf([Table(TO_FINAL, colWidths=[110, 60, 110])]),
     [TO_FINAL], False),
    ("year ranges in the final column, borderless",
     _make_pdf([Table(YEAR_FINAL, colWidths=[110, 60, 110])]),
     [YEAR_FINAL], False),
    ("negative percent ranges in the final column, borderless",
     _make_pdf([Table(NEG_FINAL, colWidths=[110, 60, 120])]),
     [NEG_FINAL], False),
    ("percent ranges with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[110, 60, 110])]),
     [EMPTY_CELL], False),
    ("percent ranges closing a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[90, 70, 100, 110])]),
     [FOUR_COL], False),
    ("percent ranges in the final column under booktabs rules",
     _make_pdf([Table(PCT_FINAL, colWidths=[110, 60, 110],
                      style=BOOKTABS)]),
     [PCT_FINAL], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled percent ranges unchanged",
     _make_pdf([Table(PCT_FINAL, colWidths=[110, 60, 110],
                      style=GRID)]),
     [PCT_FINAL], True),
    ("guard: percent ranges in a middle column unchanged",
     _make_pdf([Table(PCT_MIDDLE, colWidths=[110, 110, 60])]),
     [PCT_MIDDLE], True),
    ("guard: unspaced percent ranges stay as written",
     _make_pdf([Table(PCT_UNSPACED, colWidths=[110, 60, 90])]),
     [PCT_UNSPACED], True),
    ("guard: labelled bound columns stay two columns",
     _make_pdf([Table(LABELLED_BOUNDS, colWidths=[110, 80, 80])]),
     [LABELLED_BOUNDS], True),
    ("guard: unlabelled negative column stays its own column",
     _make_pdf([Table(NEGATIVE_COLUMN, colWidths=[110, 80, 80])]),
     [NEGATIVE_COLUMN], True),
    ("guard: clipped description column keeps old behaviour",
     _make_pdf([Table(DESCRIPTION, colWidths=[110, 60, 140])]),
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
    print(f"ranges slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
