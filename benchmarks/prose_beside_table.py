"""Prose beside table benchmark: a borderless table sharing a page
with a column of ordinary prose, plus guards.

Two-column report and newsletter pages put a table in one column and
running text in the other. Read as one page, the text strategy has
to infer one column grid for both: the prose is sliced into fake
cells beside the real ones, merged in as an extra column of sentence
fragments, or the whole page fails the gates and the table is lost
with no marker in the output. The side-by-side check only helped
when both sides were tables.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly.
Cell F1 alone understates the merge, because the real cells still
match while prose fragments ride along, so the exact-table count
carries the result. Guards check that a single table with a long
description column and a wide gap before its numeric columns stays
one table, two prose columns stay prose, two borderless tables side
by side still return both, and a lone table is unchanged.

Run from the project root:
    .venv/bin/python benchmarks/prose_beside_table.py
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
    Table,
    TableStyle,
)

from src.converter import extract_pages  # noqa: E402

ITEMS = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Service fee", "1", "$25.00"],
         ["Gadget", "7", "$70.00"]]
ITEMS_LONG = ITEMS + [["Cable", "12", "$60.00"],
                      ["Adapter", "5", "$22.50"],
                      ["Battery", "8", "$96.00"],
                      ["Charger", "4", "$51.96"]]
REGIONS = [["Region", "Revenue"],
           ["North", "$4,200.00"],
           ["South", "$2,975.00"],
           ["East", "$7,350.00"],
           ["West", "$2,240.00"],
           ["Central", "$3,395.00"]]
DESCRIBED = [["Description", "Qty", "Total"],
             ["Widget A deluxe edition", "10", "$45.00"],
             ["Widget B standard pack", "3", "$38.97"],
             ["Service fee monthly plan", "1", "$25.00"],
             ["Gadget with extra cable", "7", "$70.00"],
             ["Cable braided two metre", "12", "$60.00"]]
PROSE = ("The quarter closed with strong demand across all regions "
         "and channels, and the team expects similar growth in the "
         "next period as new stores open and existing ones expand "
         "their assortment for customers in every market served.")
NUMERIC_PROSE = ("Revenue rose 12 percent to 4.2 million in the "
                 "quarter while costs fell 3 percent and margin "
                 "reached 18.5 in the period under review, with "
                 "240 stores reporting and 96 percent of orders "
                 "arriving on time across the network this year.")
_SHEET = getSampleStyleSheet()
_TOP = TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")])


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _columns(left, right):
    """Two columns with a wide empty gutter between them."""
    return _make_pdf([Table([[left, "", right]],
                            colWidths=[200, 68, 200], style=_TOP)])


def _prose(text=PROSE):
    return Paragraph(text, _SHEET["BodyText"])


def _items(rows=ITEMS):
    return Table(rows, colWidths=[80, 40, 60])


def _regions():
    return Table(REGIONS, colWidths=[90, 90])


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("table left, prose right",
     _columns(_items(), _prose()), [ITEMS], False),
    ("prose left, table right",
     _columns(_prose(), _items()), [ITEMS], False),
    ("table left, number-heavy prose right",
     _columns(_items(), _prose(NUMERIC_PROSE)), [ITEMS], False),
    ("number-heavy prose left, table right",
     _columns(_prose(NUMERIC_PROSE), _items()), [ITEMS], False),
    ("two-column table left, prose right",
     _columns(_regions(), _prose()), [REGIONS], False),
    ("prose left, two-column table right",
     _columns(_prose(), _regions()), [REGIONS], False),
    ("tall table left, prose right",
     _columns(_items(ITEMS_LONG), _prose()), [ITEMS_LONG], False),
    ("prose left, tall table right",
     _columns(_prose(), _items(ITEMS_LONG)), [ITEMS_LONG], False),
    ("guard: single table, long descriptions, wide gap",
     _make_pdf([Table(DESCRIBED, colWidths=[300, 60, 80])]),
     [DESCRIBED], True),
    ("guard: two prose columns stay prose",
     _columns(_prose(), _prose(NUMERIC_PROSE)), [], True),
    ("guard: two borderless tables side by side",
     _columns(_items(), _regions()), [ITEMS, REGIONS], True),
    ("guard: lone borderless table unchanged",
     _make_pdf([_items()]), [ITEMS], True),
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
    print(f"prose beside table slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
