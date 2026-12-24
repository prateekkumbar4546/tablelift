"""Stacked borderless table benchmark: two or three borderless tables
on one page, one below another, plus guards.

A single borderless table extracts through the text-position fallback,
and a borderless table beside a ruled one is covered by
benchmarks/side_by_side.py. This slice covers the remaining common
report layout: borderless tables stacked vertically with a gap, with
or without captions. Read as one page, the text strategy has to infer
one column grid for two unrelated tables, so it merges them, splits
multi-word cells, or rejects the page as prose and returns no table
at all.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below with reportlab flowables the
way a report generator would lay them out. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly. Cell
F1 alone cannot see two tables merged into one, because every cell
text still matches, so both numbers are reported. Guards check that
stacked prose paragraphs stay text and a single table stays one
table.

Run from the project root:
    .venv/bin/python benchmarks/stacked_borderless.py
"""
from __future__ import annotations

import io
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from reportlab.lib.pagesizes import LETTER  # noqa: E402
from reportlab.lib.styles import getSampleStyleSheet  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
)

from src.converter import extract_pages  # noqa: E402

ITEMS = [
    ["Item", "Qty", "Unit Price", "Total"],
    ["Widget A", "10", "$4.50", "$45.00"],
    ["Widget B", "3", "$12.99", "$38.97"],
    ["Service fee", "1", "$25.00", "$25.00"],
]
ITEMS_NEXT = [
    ["Item", "Qty", "Unit Price", "Total"],
    ["Cable", "7", "$1.25", "$8.75"],
    ["Adapter", "2", "$9.99", "$19.98"],
    ["Support plan", "1", "$40.00", "$40.00"],
]
REGIONS = [
    ["Region", "Units", "Revenue"],
    ["North", "120", "$4,200.00"],
    ["South", "85", "$2,975.00"],
    ["East", "210", "$7,350.00"],
    ["West", "64", "$2,240.00"],
]
PEOPLE = [
    ["Name", "City", "Status"],
    ["Ana Ruiz", "Austin", "Active"],
    ["Ben Cole", "Denver", "Paused"],
    ["Cora Lin", "Miami", "Active"],
    ["Dan Fox", "Boise", "Closed"],
]
RATES = [
    ["Plan", "Seats", "Price", "Term"],
    ["Basic", "5", "$49.00", "Monthly"],
    ["Team", "25", "$199.00", "Monthly"],
    ["Scale", "100", "$649.00", "Annual"],
]
TOTALS = [
    ["Metric", "Value"],
    ["Orders", "1,240"],
    ["Returns", "38"],
    ["Refunds", "$912.50"],
]
PROSE = (
    "Revenue rose 12 percent to 4.2 million dollars in 2026 while "
    "costs fell 3 percent to 1.8 million and headcount grew by 240 "
    "people across 14 offices during the year as retention improved "
    "steadily in every region the report covered.")

_sheet = getSampleStyleSheet()


def _caption(text):
    return Paragraph(text, _sheet["Heading2"])


def _prose():
    return Paragraph(PROSE, _sheet["BodyText"])


# (name, flowables, ground-truth tables, is_guard)
CASES = [
    ("items above regions, 22pt gap",
     [Table(ITEMS), Spacer(1, 22), Table(REGIONS)],
     [ITEMS, REGIONS], False),
    ("regions above items, 10pt gap",
     [Table(REGIONS), Spacer(1, 10), Table(ITEMS)],
     [REGIONS, ITEMS], False),
    ("captioned items above captioned regions",
     [_caption("Items sold"), Table(ITEMS), Spacer(1, 18),
      _caption("Revenue by region"), Table(REGIONS)],
     [ITEMS, REGIONS], False),
    ("people above rates, 30pt gap",
     [Table(PEOPLE), Spacer(1, 30), Table(RATES)],
     [PEOPLE, RATES], False),
    ("wide items above regions, 14pt gap",
     [Table(ITEMS, colWidths=[150, 70, 110, 110]), Spacer(1, 14),
      Table(REGIONS, colWidths=[150, 90, 140])],
     [ITEMS, REGIONS], False),
    ("three stacked tables",
     [Table(ITEMS), Spacer(1, 20), Table(REGIONS), Spacer(1, 20),
      Table(TOTALS)],
     [ITEMS, REGIONS, TOTALS], False),
    ("text-only people above regions, 18pt gap",
     [Table(PEOPLE), Spacer(1, 18), Table(REGIONS)],
     [PEOPLE, REGIONS], False),
    ("same schema twice, 26pt gap",
     [Table(ITEMS), Spacer(1, 26), Table(ITEMS_NEXT)],
     [ITEMS, ITEMS_NEXT], False),
    ("guard: two prose paragraphs, 22pt gap",
     [_prose(), Spacer(1, 22), _prose()],
     [], True),
    ("guard: single borderless table",
     [Table(ITEMS)],
     [ITEMS], True),
]


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _norm(cell):
    return re.sub(r"\s+", " ", str(cell or "")).strip().lower()


def _score(ground_truth, predicted):
    gt = Counter(_norm(c) for t in ground_truth for r in t for c in r
                 if _norm(c))
    pred = Counter(_norm(c) for t in predicted for r in t for c in r
                   if _norm(c))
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
    for name, elements, ground_truth, is_guard in CASES:
        pages = extract_pages(_make_pdf(elements), max_pages=10)
        predicted = [t for page in pages for t in page.tables]
        f1, exact = _score(ground_truth, predicted)
        print(f"{name}: cell F1 {f1:.4f}, tables {len(predicted)} "
              f"predicted / {len(ground_truth)} true, "
              f"{exact} exact")
        if not is_guard:
            f1s.append(f1)
            exact_total += exact
            table_total += len(ground_truth)
    print(f"stacked borderless slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
