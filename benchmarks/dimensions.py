"""Dimensions benchmark: sizes split, clipped, or dropped.

Spec sheets, shipping tables, and screen listings write a
size as "10 x 20 cm", "1920 x 1080", or "8.5 x 11 in".
Read by word position, the separator and the second side
are extra tokens: in the final column under a short header
they run past the inferred table edge and are clipped
("10 x", "8 x 1") or split into columns of their own under
empty headers, and a size aligned token by token in a
middle column arrives as five columns instead of one cell.
A dimension is two or three plain numbers or measurements
joined by "x" or the multiplication sign, with the unit
written once, on every side, or not at all, and a side may
be a mixed fraction ("8 1/2 x 11 in") or carry a foot or
inch mark. It stays text in the workbook, because typing
two or three values as one number would invent a value
the document never stated.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score
is cell-level F1 (a predicted cell counts when its text
matches a ground-truth cell, counted with multiplicity),
plus an exact-table count: a predicted table counts when
its rows match a ground-truth table exactly. Guards check
that a plain table, a ruled dimension table, labelled
width and depth columns, word sizes, an unknown unit, a
clipped description column, and a prose page keep the old
behaviour.

Run from the project root:
    .venv/bin/python benchmarks/dimensions.py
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

CM_FINAL = [["Item", "Qty", "Size"],
            ["Alpha", "10", "10 x 20 cm"],
            ["Beta", "3", "8 x 12 cm"],
            ["Gamma", "7", "20 x 25 cm"]]
RES_FINAL = [["Item", "Qty", "Res"],
             ["Alpha", "10", "1920 x 1080"],
             ["Beta", "3", "1280 x 720"],
             ["Gamma", "7", "3840 x 2160"]]
MM_FINAL = [["Item", "Qty", "Size"],
            ["Alpha", "10", "210 x 297 mm"],
            ["Beta", "3", "148 x 210 mm"],
            ["Gamma", "7", "297 x 420 mm"]]
IN_FINAL = [["Item", "Qty", "Size"],
            ["Alpha", "10", "8.5 x 11 in"],
            ["Beta", "3", "5.5 x 8.5 in"],
            ["Gamma", "7", "11 x 17 in"]]
FT_FINAL = [["Item", "Qty", "Size"],
            ["Alpha", "10", "6 ft x 4 ft"],
            ["Beta", "3", "8 ft x 6 ft"],
            ["Gamma", "7", "10 ft x 8 ft"]]
TIMES_FINAL = [["Item", "Qty", "Size"],
               ["Alpha", "10", "10 × 20 cm"],
               ["Beta", "3", "8 × 12 cm"],
               ["Gamma", "7", "20 × 25 cm"]]
BOX_FINAL = [["Item", "Qty", "Size"],
             ["Alpha", "10", "10 x 20 x 30 cm"],
             ["Beta", "3", "8 x 12 x 15 cm"],
             ["Gamma", "7", "20 x 25 x 40 cm"]]
BOTH_UNITS_FINAL = [["Item", "Qty", "Size"],
                    ["Alpha", "10", "10 cm x 20 cm"],
                    ["Beta", "3", "8 cm x 12 cm"],
                    ["Gamma", "7", "20 cm x 25 cm"]]
GROUPED_FINAL = [["Item", "Qty", "Size"],
                 ["Alpha", "10", "1,200 x 800 mm"],
                 ["Beta", "3", "2,400 x 900 mm"],
                 ["Gamma", "7", "850 x 600 mm"]]
FRACTION_FINAL = [["Item", "Qty", "Size"],
                  ["Alpha", "10", "8 1/2 x 11 in"],
                  ["Beta", "3", "5 1/2 x 8 1/2 in"],
                  ["Gamma", "7", "11 x 17 in"]]
MARKS_FINAL = [["Item", "Qty", "Size"],
               ["Alpha", "10", "6' x 4'"],
               ["Beta", "3", "8' x 6'"],
               ["Gamma", "7", "10' x 8'"]]
PX_FINAL = [["Item", "Qty", "Res"],
            ["Alpha", "10", "1920 x 1080 px"],
            ["Beta", "3", "1280 x 720 px"],
            ["Gamma", "7", "3840 x 2160 px"]]
CM_MIDDLE = [["Item", "Size", "Qty"],
             ["Alpha", "10 x 20 cm", "10"],
             ["Beta", "8 x 12 cm", "3"],
             ["Gamma", "20 x 25 cm", "7"]]
# Each token aligned in a column of its own, the way a spec
# sheet aligns them, is one size, not five columns.
TOKEN_COLUMNS_ROWS = [["Item", "Size", "", "", "", "Qty"],
                      ["Alpha", "10", "x", "20", "cm", "10"],
                      ["Beta", "8", "x", "12", "cm", "3"],
                      ["Gamma", "20", "x", "25", "cm", "7"]]
EMPTY_CELL = [["Item", "Size", "Qty"],
              ["Alpha", "10 x 20 cm", "10"],
              ["Beta", "", "3"],
              ["Gamma", "20 x 25 cm", "7"],
              ["Delta", "9 x 14 cm", "2"]]
FOUR_COL = [["Region", "Orders", "Size", "Share"],
            ["North", "120", "10 x 20 cm", "30%"],
            ["South", "80", "8 x 12 cm", "20%"],
            ["West", "95", "20 x 25 cm", "25%"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# Labelled width and depth columns are real columns.
LABELLED = [["Item", "Width", "Depth"],
            ["Alpha", "10", "20"],
            ["Beta", "8", "12"],
            ["Gamma", "20", "25"]]
WORD_SIZES = [["Item", "Size", "Qty"],
              ["Alpha", "small x large", "10"],
              ["Beta", "medium x large", "3"],
              ["Gamma", "small x medium", "7"]]
UNKNOWN = [["Item", "Qty", "Size"],
           ["Alpha", "10", "10 x 20 blargs"],
           ["Beta", "3", "8 x 12 blargs"],
           ["Gamma", "7", "20 x 25 blargs"]]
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
    ("centimetres in the final column, borderless",
     _make_pdf([Table(CM_FINAL, colWidths=[110, 60, 70])]),
     [CM_FINAL], False),
    ("plain resolutions in the final column, borderless",
     _make_pdf([Table(RES_FINAL, colWidths=[110, 60, 80])]),
     [RES_FINAL], False),
    ("millimetres in the final column, borderless",
     _make_pdf([Table(MM_FINAL, colWidths=[110, 60, 80])]),
     [MM_FINAL], False),
    ("decimal inches in the final column, borderless",
     _make_pdf([Table(IN_FINAL, colWidths=[110, 60, 80])]),
     [IN_FINAL], False),
    ("feet on both sides in the final column, borderless",
     _make_pdf([Table(FT_FINAL, colWidths=[110, 60, 80])]),
     [FT_FINAL], False),
    ("multiplication sign in the final column, borderless",
     _make_pdf([Table(TIMES_FINAL, colWidths=[110, 60, 70])]),
     [TIMES_FINAL], False),
    ("three sides in the final column, borderless",
     _make_pdf([Table(BOX_FINAL, colWidths=[110, 60, 100])]),
     [BOX_FINAL], False),
    ("unit on both sides in the final column, borderless",
     _make_pdf([Table(BOTH_UNITS_FINAL, colWidths=[110, 60, 90])]),
     [BOTH_UNITS_FINAL], False),
    ("grouped sides in the final column, borderless",
     _make_pdf([Table(GROUPED_FINAL, colWidths=[110, 60, 90])]),
     [GROUPED_FINAL], False),
    ("mixed fractions in the final column, borderless",
     _make_pdf([Table(FRACTION_FINAL, colWidths=[110, 60, 90])]),
     [FRACTION_FINAL], False),
    ("foot marks in the final column, borderless",
     _make_pdf([Table(MARKS_FINAL, colWidths=[110, 60, 60])]),
     [MARKS_FINAL], False),
    ("pixels in the final column, borderless",
     _make_pdf([Table(PX_FINAL, colWidths=[110, 60, 90])]),
     [PX_FINAL], False),
    ("centimetres in a middle column, borderless",
     _make_pdf([Table(CM_MIDDLE, colWidths=[90, 130, 50])]),
     [CM_MIDDLE], False),
    ("each token in a column of its own, borderless",
     _make_pdf([Table(TOKEN_COLUMNS_ROWS,
                      colWidths=[80, 40, 25, 40, 40, 50])]),
     [CM_MIDDLE], False),
    ("dimensions with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[90, 130, 50])]),
     [EMPTY_CELL], False),
    ("dimensions in a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[80, 60, 110, 60])]),
     [FOUR_COL], False),
    ("dimensions under booktabs rules",
     _make_pdf([Table(CM_MIDDLE, colWidths=[110, 130, 60],
                      style=BOOKTABS)]),
     [CM_MIDDLE], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled dimensions unchanged",
     _make_pdf([Table(CM_MIDDLE, colWidths=[110, 130, 60],
                      style=GRID)]),
     [CM_MIDDLE], True),
    ("guard: labelled width and depth stay split",
     _make_pdf([Table(LABELLED, colWidths=[110, 70, 70])]),
     [LABELLED], True),
    ("guard: word sizes stay as written",
     _make_pdf([Table(WORD_SIZES, colWidths=[90, 130, 50])]),
     [WORD_SIZES], True),
    ("guard: unknown unit keeps old behaviour",
     _make_pdf([Table(UNKNOWN, colWidths=[110, 60, 90])]),
     [[["Item", "Qty", "Size"],
       ["Alpha", "10", "10 x"],
       ["Beta", "3", "8 x 1"],
       ["Gamma", "7", "20 x"]]],
     True),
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
    print(f"dimensions slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
