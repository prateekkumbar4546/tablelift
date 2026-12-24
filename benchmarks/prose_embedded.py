"""Prose-embedded borderless table benchmark: a borderless table on a
page with ordinary paragraphs around it, plus guards.

A borderless table alone extracts through the text-position fallback,
and stacked or side-by-side tables are covered by the other slices.
This slice covers the common report page: an intro paragraph, a
borderless table, and a closing paragraph. Read as one page, the text
strategy has to infer one column grid for prose and table together,
so it either rejects the page as prose and returns no table at all,
or keeps the table with the prose sliced into fake rows under it.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below with reportlab flowables the
way a report generator would lay them out. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly. Cell
F1 alone cannot see prose sliced into extra rows under a real table
as clearly as the exact count does, so both numbers are reported.
Guards check that prose-only pages stay text and a lone table stays
one table.

Run from the project root:
    .venv/bin/python benchmarks/prose_embedded.py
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
PROSE_TWO = (
    "The next quarter should hold the same pattern, with hiring "
    "paced to demand and travel held flat, so the totals below are "
    "the ones finance will carry into the annual plan review.")

_sheet = getSampleStyleSheet()


def _prose(text=PROSE):
    return Paragraph(text, _sheet["BodyText"])


# (name, flowables, ground-truth tables, is_guard)
CASES = [
    ("prose above and below items",
     [_prose(), Spacer(1, 12), Table(ITEMS), Spacer(1, 12),
      _prose(PROSE_TWO)],
     [ITEMS], False),
    ("prose above regions only",
     [_prose(), Spacer(1, 12), Table(REGIONS)],
     [REGIONS], False),
    ("items above prose, 6pt gap",
     [Table(ITEMS), Spacer(1, 6), _prose()],
     [ITEMS], False),
    ("caption and prose above rates, prose below",
     [Paragraph("Pricing plans", _sheet["Heading2"]), _prose(),
      Spacer(1, 10), Table(RATES), Spacer(1, 10), _prose(PROSE_TWO)],
     [RATES], False),
    ("items, prose, then regions",
     [Table(ITEMS), Spacer(1, 12), _prose(), Spacer(1, 12),
      Table(REGIONS)],
     [ITEMS, REGIONS], False),
    ("text-only people between prose",
     [_prose(), Spacer(1, 14), Table(PEOPLE), Spacer(1, 14),
      _prose(PROSE_TWO)],
     [PEOPLE], False),
    ("rates, prose, then totals",
     [Table(RATES), Spacer(1, 12), _prose(), Spacer(1, 12),
      Table(TOTALS)],
     [RATES, TOTALS], False),
    ("wide items between prose",
     [_prose(), Spacer(1, 10),
      Table(ITEMS, colWidths=[150, 70, 110, 110]), Spacer(1, 10),
      _prose(PROSE_TWO)],
     [ITEMS], False),
    ("guard: three prose paragraphs",
     [_prose(), Spacer(1, 12), _prose(PROSE_TWO), Spacer(1, 12),
      _prose()],
     [], True),
    ("guard: single borderless table",
     [Table(ITEMS)],
     [ITEMS], True),
    ("guard: table with one footnote line",
     [Table(ITEMS), Spacer(1, 4),
      Paragraph("Notes: totals exclude tax and shipping charges.",
                _sheet["BodyText"])],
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
    print(f"prose-embedded slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
