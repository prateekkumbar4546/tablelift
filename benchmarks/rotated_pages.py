"""Rotated-page table benchmark: tables on pages whose text runs
sideways or upside down, plus guards.

A landscape table page inside a portrait report, a page turned by a
rotation tool, or a table drawn rotated with no page-rotation flag
all carry the same text, but the line-based and text-position
strategies read coordinates as if the text ran left to right. A
rotated page used to come back as a table of fragments and reversed
strings ("latoT" for "Total") with no marker that anything was
wrong, which is worse than returning no table: the output looks
complete and the numbers are silently scrambled.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly.
Guards check that pages which already read correctly stay untouched:
a normal page, a landscape page with no rotation flag, and a page
whose rotation flag compensates for sideways-drawn content.

Run from the project root:
    .venv/bin/python benchmarks/rotated_pages.py
"""
from __future__ import annotations

import io
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import pymupdf  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.pagesizes import LETTER, landscape  # noqa: E402
from reportlab.pdfgen import canvas  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    PageBreak,
    SimpleDocTemplate,
    Table,
    TableStyle,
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
_GRID = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey)])


def _make_pdf(elements, pagesize=LETTER):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=pagesize).build(elements)
    return buf.getvalue()


def _with_rotation(pdf_bytes, rotations):
    """Copy of the PDF with a page-rotation flag set per page index."""
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    for index, rotation in rotations.items():
        doc[index].set_rotation(rotation)
    return doc.tobytes()


def _drawn_rotated(rows):
    """Table drawn sideways on a portrait page, no rotation flag:
    the way some generators emit a landscape table."""
    buf = io.BytesIO()
    page = canvas.Canvas(buf, pagesize=LETTER)
    page.saveState()
    page.translate(LETTER[0], 0)
    page.rotate(90)
    y = 700
    for row in rows:
        x = 72
        for cell in row:
            page.drawString(x, y, cell)
            x += 110
        y -= 20
    page.restoreState()
    page.showPage()
    page.save()
    return buf.getvalue()


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("borderless table, page rotated 90",
     _with_rotation(_make_pdf([Table(ITEMS)]), {0: 90}),
     [ITEMS], False),
    ("borderless table, page rotated 180",
     _with_rotation(_make_pdf([Table(ITEMS)]), {0: 180}),
     [ITEMS], False),
    ("borderless table, page rotated 270",
     _with_rotation(_make_pdf([Table(REGIONS)]), {0: 270}),
     [REGIONS], False),
    ("ruled table, page rotated 90",
     _with_rotation(_make_pdf([Table(ITEMS, style=_GRID)]), {0: 90}),
     [ITEMS], False),
    ("ruled table, page rotated 180",
     _with_rotation(_make_pdf([Table(REGIONS, style=_GRID)]), {0: 180}),
     [REGIONS], False),
    ("ruled table, page rotated 270",
     _with_rotation(_make_pdf([Table(ITEMS, style=_GRID)]), {0: 270}),
     [ITEMS], False),
    ("normal page then rotated page",
     _with_rotation(
         _make_pdf([Table(REGIONS), PageBreak(), Table(ITEMS)]),
         {1: 90}),
     [REGIONS, ITEMS], False),
    ("table drawn rotated, no rotation flag",
     _drawn_rotated(ITEMS),
     [ITEMS], False),
    ("guard: normal borderless page",
     _make_pdf([Table(ITEMS)]),
     [ITEMS], True),
    ("guard: landscape page, no rotation flag",
     _make_pdf([Table(ITEMS)], pagesize=landscape(LETTER)),
     [ITEMS], True),
    ("guard: rotation flag compensates sideways content",
     _with_rotation(_drawn_rotated(ITEMS), {0: 90}),
     [ITEMS], True),
]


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
    print(f"rotated-pages slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
