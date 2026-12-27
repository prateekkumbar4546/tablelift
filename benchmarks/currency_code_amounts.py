"""Currency-code amounts benchmark: amounts written with an ISO
code or a currency symbol in its own column, plus guards.

Statements and invoices often write an amount as two tokens,
"USD 45.00" or "45.00 USD", or set the symbol in a narrow
column of its own, accounting style. Read by word position, a
borderless table whose header is narrower than the amount
loses the amount past the inferred table edge, and the
geometry gate then rejects the whole table; a wider column
splits the code and the amount into two columns under a
half-empty header. Either way the total a reader wants to sum
is gone or stranded as text, because a code amount was not
typed as a number in the workbook either.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score is
cell-level F1 (a predicted cell counts when its text matches a
ground-truth cell, counted with multiplicity), plus an
exact-table count: a predicted table counts when its rows
match a ground-truth table exactly. Guards check that a real
currency column with its own header, a plain symbol amount
table, a ruled code table, and a prose page are unchanged.
An unknown three-letter code is not treated as currency and
stays text in the workbook.

Run from the project root:
    .venv/bin/python benchmarks/currency_code_amounts.py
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

CLIPPED = [["Item", "Qty", "Total"],
           ["Widget A", "10", "USD 45.00"],
           ["Widget B", "3", "USD 38.97"],
           ["Refund", "1", "(USD 5.00)"],
           ["Gadget", "7", "EUR 70.00"]]
RUPEES = [["Item", "Qty", "Total"],
          ["Widget A", "10", "Rs. 45.00"],
          ["Widget B", "3", "Rs. 38.97"],
          ["Gadget", "7", "Rs. 70.00"]]
SPLIT = [["Item", "Qty", "Total"],
         ["Widget A", "10", "USD 45.00"],
         ["Widget B", "3", "USD 38.97"],
         ["Gadget", "7", "USD 70.00"],
         ["Gizmo", "2", "USD 9.99"]]
TRAILING = [["Item", "Qty", "Total"],
            ["Widget A", "10", "45.00 USD"],
            ["Widget B", "3", "38.97 USD"],
            ["Gadget", "7", "70.00 USD"]]
# The symbol sits in a narrow column of its own in the source;
# the ground truth is the amount a reader sees, one cell.
SYMBOL_COLUMN_SOURCE = [["Item", "Qty", "", "Total"],
                        ["Widget A", "10", "$", "45.00"],
                        ["Widget B", "3", "$", "38.97"],
                        ["Gadget", "7", "$", "70.00"]]
SYMBOL_COLUMN = [["Item", "Qty", "Total"],
                 ["Widget A", "10", "$45.00"],
                 ["Widget B", "3", "$38.97"],
                 ["Gadget", "7", "$70.00"]]
FOUR_COL = [["Region", "Orders", "Revenue", "Costs"],
            ["North", "1,204", "USD 52,110", "USD 31,400"],
            ["South", "986", "USD 41,870", "USD 25,900"],
            ["East", "1,512", "USD 66,305", "USD 39,750"]]
NEGATIVES = [["Item", "Qty", "Total"],
             ["Widget A", "10", "USD 45.00"],
             ["Refund", "1", "-USD 5.00"],
             ["Chargeback", "1", "USD 12.50-"],
             ["Gadget", "7", "USD 70.00"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# A currency column with its own header is a real column and
# stays one; the amounts beside it are plain numbers.
OWN_HEADER_SOURCE = [["Item", "Currency", "Amount"],
                     ["Widget A", "USD", "45.00"],
                     ["Widget B", "EUR", "38.97"],
                     ["Gadget", "USD", "70.00"]]
UNKNOWN_CODE = [["Item", "Qty", "Code"],
                ["Widget A", "10", "ABC 45"],
                ["Widget B", "3", "XYZ 38"],
                ["Gadget", "7", "ABC 70"],
                ["Gizmo", "2", "XYZ 9"]]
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
    ("code amounts clipped by a narrow header, borderless",
     _make_pdf([Table(CLIPPED, colWidths=[120, 60, 100])]),
     [CLIPPED], False),
    ("rupee amounts clipped mid-number, borderless",
     _make_pdf([Table(RUPEES, colWidths=[120, 60, 100])]),
     [RUPEES], False),
    ("code amounts split into two columns, borderless",
     _make_pdf([Table(SPLIT, colWidths=[120, 60, 120])]),
     [SPLIT], False),
    ("trailing codes split into two columns, borderless",
     _make_pdf([Table(TRAILING, colWidths=[120, 60, 100])]),
     [TRAILING], False),
    ("symbol in its own column, borderless",
     _make_pdf([Table(SYMBOL_COLUMN_SOURCE,
                      colWidths=[120, 50, 20, 70])]),
     [SYMBOL_COLUMN], False),
    ("symbol in its own column, ruled",
     _make_pdf([Table(SYMBOL_COLUMN_SOURCE,
                      colWidths=[120, 50, 20, 70], style=GRID)]),
     [SYMBOL_COLUMN], False),
    ("code amounts in two money columns, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[90, 70, 110, 110])]),
     [FOUR_COL], False),
    ("negative code amounts, borderless",
     _make_pdf([Table(NEGATIVES, colWidths=[120, 60, 110])]),
     [NEGATIVES], False),
    ("guard: currency column with its own header stays split",
     _make_pdf([Table(OWN_HEADER_SOURCE, colWidths=[120, 80, 80])]),
     [OWN_HEADER_SOURCE], True),
    ("guard: plain symbol amounts unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled code amounts unchanged",
     _make_pdf([Table(CLIPPED, colWidths=[120, 60, 100],
                      style=GRID)]),
     [CLIPPED], True),
    ("code amounts under booktabs rules",
     _make_pdf([Table(CLIPPED, colWidths=[120, 60, 100],
                      style=BOOKTABS)]),
     [CLIPPED], False),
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
    print(f"currency code amounts slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
