"""Phone numbers benchmark: numbers split, clipped, or dropped.

Contact lists, invoices, and directories write a phone
number as "(415) 555-0132", "415 555 0132",
"+44 20 7946 0958", or "415-555-0132 ext. 123". Read by
word position, the extra groups are extra tokens: in the
final column under a short header they run past the
inferred table edge and are clipped, split into columns
of their own under empty headers, or lose the whole
table, and a number aligned group by group in a middle
column arrives as three or four columns instead of one
cell. A phone number here is a North American number
with a parenthesised, hyphenated, dotted, or spaced area
code, an international number with a country code after
a plus sign, or either with an extension, and it stays
text in the workbook, because it is an identifier, not
a quantity: typing it as a number would drop the plus
sign, the grouping, and any leading zero.

All documents are synthetic with fictional data (the
555 exchange and reserved example ranges) and known
ground truth, generated deterministically below. The
score is cell-level F1 (a predicted cell counts when
its text matches a ground-truth cell, counted with
multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table
exactly. Guards check that a plain table, a ruled phone
table, labelled area and number columns, a grouped
reference number, an incomplete number, a clipped
description column, and a prose page keep the old
behaviour.

Run from the project root:
    .venv/bin/python benchmarks/phone_numbers.py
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

PAREN_FINAL = [["Name", "Qty", "Phone"],
               ["Alpha", "10", "(415) 555-0132"],
               ["Beta", "3", "(212) 555-0147"],
               ["Gamma", "7", "(312) 555-0198"]]
SPACED_FINAL = [["Name", "Qty", "Phone"],
                ["Alpha", "10", "415 555 0132"],
                ["Beta", "3", "212 555 0147"],
                ["Gamma", "7", "312 555 0198"]]
UK_FINAL = [["Name", "Qty", "Phone"],
            ["Alpha", "10", "+44 20 7946 0958"],
            ["Beta", "3", "+44 20 7946 0301"],
            ["Gamma", "7", "+44 161 496 0123"]]
INDIA_FINAL = [["Name", "Qty", "Phone"],
               ["Alpha", "10", "+91 98765 43210"],
               ["Beta", "3", "+91 98110 24680"],
               ["Gamma", "7", "+91 90040 13579"]]
FRANCE_FINAL = [["Name", "Qty", "Phone"],
                ["Alpha", "10", "+33 1 42 68 53 00"],
                ["Beta", "3", "+33 1 45 67 89 01"],
                ["Gamma", "7", "+33 2 40 12 34 56"]]
EXT_FINAL = [["Name", "Qty", "Phone"],
             ["Alpha", "10", "415-555-0132 ext. 123"],
             ["Beta", "3", "212-555-0147 ext. 45"],
             ["Gamma", "7", "312-555-0198 ext. 9"]]
EXT_X_FINAL = [["Name", "Qty", "Phone"],
               ["Alpha", "10", "415-555-0132 x123"],
               ["Beta", "3", "212-555-0147 x45"],
               ["Gamma", "7", "312-555-0198 x9"]]
LOCAL_EXT_FINAL = [["Name", "Qty", "Phone"],
                   ["Alpha", "10", "555-0132 ext. 123"],
                   ["Beta", "3", "555-0147 ext. 45"],
                   ["Gamma", "7", "555-0198 ext. 9"]]
HYPHEN_FINAL = [["Name", "Qty", "Phone"],
                ["Alpha", "10", "415-555-0132"],
                ["Beta", "3", "212-555-0147"],
                ["Gamma", "7", "312-555-0198"]]
DOTS_FINAL = [["Name", "Qty", "Phone"],
              ["Alpha", "10", "415.555.0132"],
              ["Beta", "3", "212.555.0147"],
              ["Gamma", "7", "312.555.0198"]]
MIXED_FINAL = [["Name", "Qty", "Phone"],
               ["Alpha", "10", "(415) 555-0132"],
               ["Beta", "3", "212 555 0147"],
               ["Gamma", "7", "312-555-0198"]]
SPACED_MIDDLE = [["Name", "Phone", "Qty"],
                 ["Alpha", "415 555 0132", "10"],
                 ["Beta", "212 555 0147", "3"],
                 ["Gamma", "312 555 0198", "7"]]
# Each group aligned in a column of its own, the way a
# directory aligns them, is one number, not three columns.
TOKEN_COLUMNS_ROWS = [["Name", "Phone", "", "", "Qty"],
                      ["Alpha", "415", "555", "0132", "10"],
                      ["Beta", "212", "555", "0147", "3"],
                      ["Gamma", "312", "555", "0198", "7"]]
PAREN_TOKEN_ROWS = [["Name", "Phone", "", "Qty"],
                    ["Alpha", "(415)", "555-0132", "10"],
                    ["Beta", "(212)", "555-0147", "3"],
                    ["Gamma", "(312)", "555-0198", "7"]]
UK_MIDDLE = [["Name", "Phone", "Qty"],
             ["Alpha", "+44 20 7946 0958", "10"],
             ["Beta", "+44 20 7946 0301", "3"],
             ["Gamma", "+44 161 496 0123", "7"]]
EMPTY_CELL = [["Name", "Phone", "Qty"],
              ["Alpha", "(415) 555-0132", "10"],
              ["Beta", "", "3"],
              ["Gamma", "(312) 555-0198", "7"],
              ["Delta", "(646) 555-0111", "2"]]
FOUR_COL = [["City", "Staff", "Phone", "Share"],
            ["North", "120", "(415) 555-0132", "30%"],
            ["South", "80", "(212) 555-0147", "20%"],
            ["West", "95", "(312) 555-0198", "25%"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# Labelled area and number columns are real columns.
LABELLED = [["Name", "Area", "Number"],
            ["Alpha", "415", "555-0132"],
            ["Beta", "212", "555-0147"],
            ["Gamma", "312", "555-0198"]]
# A grouped reference with no country code and no phone
# grouping is not read as a phone number.
REFERENCE = [["Name", "Qty", "Ref"],
             ["Alpha", "10", "1234 5678 9012"],
             ["Beta", "3", "2345 6789 0123"],
             ["Gamma", "7", "3456 7890 1234"]]
# An incomplete number, area code and exchange only,
# keeps the old behaviour.
SHORT = [["Name", "Code", "Qty"],
         ["Alpha", "415 555", "10"],
         ["Beta", "212 555", "3"],
         ["Gamma", "312 555", "7"]]
DESCRIPTION = [["Name", "Qty", "Note"],
               ["Alpha", "10", "call back - March"],
               ["Beta", "3", "left message - soon"],
               ["Gamma", "7", "wrong number - only"]]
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
    ("parenthesised area code in the final column, borderless",
     _make_pdf([Table(PAREN_FINAL, colWidths=[110, 60, 70])]),
     [PAREN_FINAL], False),
    ("spaced groups in the final column, borderless",
     _make_pdf([Table(SPACED_FINAL, colWidths=[110, 60, 70])]),
     [SPACED_FINAL], False),
    ("international number in the final column, borderless",
     _make_pdf([Table(UK_FINAL, colWidths=[110, 60, 80])]),
     [UK_FINAL], False),
    ("five-digit groups in the final column, borderless",
     _make_pdf([Table(INDIA_FINAL, colWidths=[110, 60, 90])]),
     [INDIA_FINAL], False),
    ("two-digit groups in the final column, borderless",
     _make_pdf([Table(FRANCE_FINAL, colWidths=[110, 60, 100])]),
     [FRANCE_FINAL], False),
    ("extension in the final column, borderless",
     _make_pdf([Table(EXT_FINAL, colWidths=[110, 60, 90])]),
     [EXT_FINAL], False),
    ("x extension in the final column, borderless",
     _make_pdf([Table(EXT_X_FINAL, colWidths=[110, 60, 100])]),
     [EXT_X_FINAL], False),
    ("local number with extension in the final column, borderless",
     _make_pdf([Table(LOCAL_EXT_FINAL, colWidths=[110, 60, 90])]),
     [LOCAL_EXT_FINAL], False),
    ("hyphenated number in the final column, borderless",
     _make_pdf([Table(HYPHEN_FINAL, colWidths=[110, 60, 70])]),
     [HYPHEN_FINAL], False),
    ("dotted number in the final column, borderless",
     _make_pdf([Table(DOTS_FINAL, colWidths=[110, 60, 70])]),
     [DOTS_FINAL], False),
    ("mixed formats in the final column, borderless",
     _make_pdf([Table(MIXED_FINAL, colWidths=[110, 60, 90])]),
     [MIXED_FINAL], False),
    ("spaced groups in a middle column, borderless",
     _make_pdf([Table(SPACED_MIDDLE, colWidths=[90, 110, 50])]),
     [SPACED_MIDDLE], False),
    ("each group in a column of its own, borderless",
     _make_pdf([Table(TOKEN_COLUMNS_ROWS,
                      colWidths=[80, 45, 45, 50, 50])]),
     [SPACED_MIDDLE], False),
    ("area code in a column of its own, borderless",
     _make_pdf([Table(PAREN_TOKEN_ROWS,
                      colWidths=[80, 55, 80, 50])]),
     [[["Name", "Phone", "Qty"],
       ["Alpha", "(415) 555-0132", "10"],
       ["Beta", "(212) 555-0147", "3"],
       ["Gamma", "(312) 555-0198", "7"]]], False),
    ("international number in a middle column, borderless",
     _make_pdf([Table(UK_MIDDLE, colWidths=[80, 140, 50])]),
     [UK_MIDDLE], False),
    ("phone numbers with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[90, 130, 50])]),
     [EMPTY_CELL], False),
    ("phone numbers in a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[70, 60, 110, 60])]),
     [FOUR_COL], False),
    ("phone numbers under booktabs rules",
     _make_pdf([Table(EMPTY_CELL[:4], colWidths=[110, 130, 60],
                      style=BOOKTABS)]),
     [EMPTY_CELL[:4]], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled phone numbers unchanged",
     _make_pdf([Table(EMPTY_CELL[:4], colWidths=[110, 130, 60],
                      style=GRID)]),
     [EMPTY_CELL[:4]], True),
    ("guard: labelled area and number stay split",
     _make_pdf([Table(LABELLED, colWidths=[110, 70, 90])]),
     [LABELLED], True),
    ("guard: grouped reference keeps old behaviour",
     _make_pdf([Table(REFERENCE, colWidths=[110, 60, 90])]),
     [[["Name", "Qty", "Ref", "", ""],
       ["Alpha", "10", "1234", "5678", "9012"],
       ["Beta", "3", "2345", "6789", "0123"],
       ["Gamma", "7", "3456", "7890", "1234"]]],
     True),
    ("guard: incomplete number keeps old behaviour",
     _make_pdf([Table(SHORT, colWidths=[90, 110, 50])]),
     [SHORT], True),
    ("guard: clipped description column keeps old behaviour",
     _make_pdf([Table(DESCRIPTION, colWidths=[110, 60, 140])]),
     [[["Name", "Qty", "Note"],
       ["Alpha", "10", "call ba"],
       ["Beta", "3", "left m"],
       ["Gamma", "7", "wrong"]]],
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
    print(f"phone numbers slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
