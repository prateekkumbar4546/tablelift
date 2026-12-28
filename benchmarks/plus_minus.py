"""Plus-minus benchmark: value with tolerance split by extraction.

Reports and lab tables write an estimate with its tolerance as
"100 ± 5", "10.5 ± 0.3", "10 ± 2 %", or in plain text as
"100 +/- 5". Read by word position, the aligned gaps around the
separator can read as column boundaries, so one cell lands in
two, three, or four columns under one header and empty ones
beside it: "10.5 ±" beside "0.3", "100" beside "±" beside "5",
"USD 100" beside "±" beside "USD" beside "5". A tolerance
written with no value in front of it, "± 5 %", closing a row
under a short header splits the same way. The same values set
with uneven digit lengths, so the gaps do not line up, read
fine, which is why the failure hides until a column of
same-shaped estimates appears.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score
is cell-level F1 (a predicted cell counts when its text
matches a ground-truth cell, counted with multiplicity),
plus an exact-table count: a predicted table counts when
its rows match a ground-truth table exactly. Guards check
that a plain table, a ruled plus-minus table, an unspaced
plus-minus, a labelled mean and error pair, an unlabelled
tolerance column, a clipped description column, and a prose
page keep the old behaviour. A value with a tolerance stays
text in the workbook: it is two values, and typing it as one
number would invent a value the document never stated.

Run from the project root:
    .venv/bin/python benchmarks/plus_minus.py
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

PM = "\u00b1"
PLAIN_MIDDLE = [["Item", "Est", "Qty"],
                ["Alpha", f"100 {PM} 5", "10"],
                ["Beta", f"200 {PM} 8", "3"],
                ["Gamma", f"150 {PM} 3", "7"]]
DEC_MIDDLE = [["Item", "Mean", "Qty"],
              ["Alpha", f"10.5 {PM} 0.3", "10"],
              ["Beta", f"20.1 {PM} 1.2", "3"],
              ["Gamma", f"15.9 {PM} 0.1", "7"]]
PCT_TRAILING = [["Item", "Share", "Qty"],
                ["Alpha", f"10 {PM} 2 %", "10"],
                ["Beta", f"20 {PM} 3 %", "3"],
                ["Gamma", f"15 {PM} 1 %", "7"]]
PCT_BOTH = [["Item", "Share", "Qty"],
            ["Alpha", f"10% {PM} 2%", "10"],
            ["Beta", f"20% {PM} 3%", "3"],
            ["Gamma", f"15% {PM} 1%", "7"]]
PCT_TOL_ONLY = [["Item", "Est", "Qty"],
                ["Alpha", f"100 {PM} 5%", "10"],
                ["Beta", f"200 {PM} 8%", "3"],
                ["Gamma", f"150 {PM} 3%", "7"]]
MONEY_MIDDLE = [["Item", "Price", "Qty"],
                ["Alpha", f"$100 {PM} $5", "10"],
                ["Beta", f"$200 {PM} $8", "3"],
                ["Gamma", f"$150 {PM} $3", "7"]]
CODE_MIDDLE = [["Item", "Price", "Qty"],
               ["Alpha", f"USD 100 {PM} USD 5", "10"],
               ["Beta", f"USD 200 {PM} USD 8", "3"],
               ["Gamma", f"USD 150 {PM} USD 3", "7"]]
ASCII_MIDDLE = [["Item", "Est", "Qty"],
                ["Alpha", "100 +/- 5", "10"],
                ["Beta", "200 +/- 8", "3"],
                ["Gamma", "150 +/- 3", "7"]]
PLUS_MINUS_TEXT = [["Item", "Est", "Qty"],
                   ["Alpha", "100 +- 5", "10"],
                   ["Beta", "200 +- 8", "3"],
                   ["Gamma", "150 +- 3", "7"]]
GROUPED_MIDDLE = [["Item", "Est", "Qty"],
                  ["Alpha", f"1,000 {PM} 50", "10"],
                  ["Beta", f"2,000 {PM} 80", "3"],
                  ["Gamma", f"1,500 {PM} 30", "7"]]
EMPTY_CELL = [["Item", "Est", "Qty"],
              ["Alpha", f"100 {PM} 5", "10"],
              ["Beta", "", "3"],
              ["Gamma", f"150 {PM} 3", "7"],
              ["Delta", f"200 {PM} 8", "2"]]
FOUR_COL = [["Region", "Orders", "Mean", "Share"],
            ["North", "1,204", f"10.5 {PM} 0.3", "10 %"],
            ["South", "986", f"20.1 {PM} 1.2", "20 %"],
            ["East", "1,512", f"15.9 {PM} 0.1", "5 %"]]
PLAIN_FINAL = [["Item", "Qty", "Est"],
               ["Alpha", "10", f"100 {PM} 5"],
               ["Beta", "3", f"200 {PM} 8"],
               ["Gamma", "7", f"150 {PM} 3"]]
PCT_FINAL = [["Item", "Qty", "Share"],
             ["Alpha", "10", f"10 {PM} 2 %"],
             ["Beta", "3", f"20 {PM} 3 %"],
             ["Gamma", "7", f"15 {PM} 1 %"]]
DEC_FINAL = [["Item", "Qty", "Mean"],
             ["Alpha", "10", f"10.5 {PM} 0.3"],
             ["Beta", "3", f"20.1 {PM} 1.2"],
             ["Gamma", "7", f"15.9 {PM} 0.1"]]
CODE_FINAL = [["Item", "Qty", "Price"],
              ["Alpha", "10", f"USD 100 {PM} USD 5"],
              ["Beta", "3", f"USD 200 {PM} USD 8"],
              ["Gamma", "7", f"USD 150 {PM} USD 3"]]
PREFIX_FINAL = [["Item", "Qty", "Err"],
                ["Alpha", "10", f"{PM} 5 %"],
                ["Beta", "3", f"{PM} 3 %"],
                ["Gamma", "7", f"{PM} 1 %"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
UNSPACED = [["Item", "Est", "Qty"],
            ["Alpha", f"100{PM}5", "10"],
            ["Beta", f"200{PM}8", "3"],
            ["Gamma", f"150{PM}3", "7"]]
LABELLED_PAIR = [["Item", "Mean", "Error"],
                 ["Alpha", "100", "5"],
                 ["Beta", "200", "8"],
                 ["Gamma", "150", "3"]]
# A tolerance column of its own, written tight against its
# number, is a second column, not half of one cell.
UNLABELLED_TOL = [["Item", "Mean", ""],
                  ["Alpha", "100", f"{PM}5"],
                  ["Beta", "200", f"{PM}8"],
                  ["Gamma", "150", f"{PM}3"]]
UNLABELLED_PLAIN = [["Item", "Mean", ""],
                    ["Alpha", "100", "5"],
                    ["Beta", "200", "8"],
                    ["Gamma", "150", "3"]]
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
    ("plain values in a middle column, borderless",
     _make_pdf([Table(PLAIN_MIDDLE, colWidths=[110, 110, 60])]),
     [PLAIN_MIDDLE], False),
    ("decimal values in a middle column, borderless",
     _make_pdf([Table(DEC_MIDDLE, colWidths=[110, 110, 60])]),
     [DEC_MIDDLE], False),
    ("percent sign at the end, middle column, borderless",
     _make_pdf([Table(PCT_TRAILING, colWidths=[110, 110, 60])]),
     [PCT_TRAILING], False),
    ("percent signs on both values, borderless",
     _make_pdf([Table(PCT_BOTH, colWidths=[110, 110, 60])]),
     [PCT_BOTH], False),
    ("percent sign on the tolerance only, borderless",
     _make_pdf([Table(PCT_TOL_ONLY, colWidths=[110, 100, 60])]),
     [PCT_TOL_ONLY], False),
    ("money values in a middle column, borderless",
     _make_pdf([Table(MONEY_MIDDLE, colWidths=[110, 110, 60])]),
     [MONEY_MIDDLE], False),
    ("currency-code values in a middle column, borderless",
     _make_pdf([Table(CODE_MIDDLE, colWidths=[110, 150, 60])]),
     [CODE_MIDDLE], False),
    ("ascii separator in a middle column, borderless",
     _make_pdf([Table(ASCII_MIDDLE, colWidths=[110, 110, 60])]),
     [ASCII_MIDDLE], False),
    ("plus and minus signs in a middle column, borderless",
     _make_pdf([Table(PLUS_MINUS_TEXT, colWidths=[110, 110, 60])]),
     [PLUS_MINUS_TEXT], False),
    ("grouped values in a middle column, borderless",
     _make_pdf([Table(GROUPED_MIDDLE, colWidths=[110, 110, 60])]),
     [GROUPED_MIDDLE], False),
    ("values with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[110, 100, 60])]),
     [EMPTY_CELL], False),
    ("decimal values in a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[90, 70, 100, 70])]),
     [FOUR_COL], False),
    ("plain values in the final column, borderless",
     _make_pdf([Table(PLAIN_FINAL, colWidths=[110, 60, 50])]),
     [PLAIN_FINAL], False),
    ("percent values in the final column, borderless",
     _make_pdf([Table(PCT_FINAL, colWidths=[110, 60, 60])]),
     [PCT_FINAL], False),
    ("decimal values in the final column, borderless",
     _make_pdf([Table(DEC_FINAL, colWidths=[110, 60, 50])]),
     [DEC_FINAL], False),
    ("currency-code values in the final column, borderless",
     _make_pdf([Table(CODE_FINAL, colWidths=[110, 60, 60])]),
     [CODE_FINAL], False),
    ("tolerance alone in the final column, borderless",
     _make_pdf([Table(PREFIX_FINAL, colWidths=[110, 60, 40])]),
     [PREFIX_FINAL], False),
    ("decimal values under booktabs rules",
     _make_pdf([Table(DEC_MIDDLE, colWidths=[110, 110, 60],
                      style=BOOKTABS)]),
     [DEC_MIDDLE], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled decimal values unchanged",
     _make_pdf([Table(DEC_MIDDLE, colWidths=[110, 110, 60],
                      style=GRID)]),
     [DEC_MIDDLE], True),
    ("guard: unspaced values stay as written",
     _make_pdf([Table(UNSPACED, colWidths=[110, 110, 60])]),
     [UNSPACED], True),
    ("guard: labelled mean and error stay two columns",
     _make_pdf([Table(LABELLED_PAIR, colWidths=[110, 80, 80])]),
     [LABELLED_PAIR], True),
    ("guard: unlabelled tight tolerance stays its own column",
     _make_pdf([Table(UNLABELLED_TOL, colWidths=[110, 80, 80])]),
     [UNLABELLED_TOL], True),
    ("guard: unlabelled plain column stays its own column",
     _make_pdf([Table(UNLABELLED_PLAIN, colWidths=[110, 80, 80])]),
     [UNLABELLED_PLAIN], True),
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
    print(f"plus-minus slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
