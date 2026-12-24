"""Side-by-side table benchmark: two tables sharing one page at the
same height, plus prose guards.

The stacked layout (one table above another) is covered by the band
check in src/converter.py. This slice covers the layout that check
cannot see: a borderless table beside a ruled one, where the
borderless table sits inside the ruled table's vertical span, so no
horizontal band contains it. Two borderless tables and two ruled
tables are included so the slice does not only measure the mixed
case, and two guard documents put number-heavy prose beside a ruled
table, where inventing a second table is the failure.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly. Cell
F1 alone cannot see two tables merged into one wide table, because
every cell text still matches, so both numbers are reported.

Run from the project root:
    .venv/bin/python benchmarks/side_by_side.py
"""
from __future__ import annotations

import io
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from reportlab.lib.pagesizes import LETTER  # noqa: E402
from reportlab.pdfgen import canvas  # noqa: E402

from src.converter import extract_pages  # noqa: E402

ITEMS = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "$45.00"],
    ["Widget B", "3", "$38.97"],
    ["Service fee", "1", "$25.00"],
]
REGIONS = [
    ["Region", "Units", "Revenue"],
    ["North", "120", "$4,200.00"],
    ["South", "85", "$2,975.00"],
    ["East", "210", "$7,350.00"],
]
REGIONS_LONG = REGIONS + [["West", "64", "$2,240.00"],
                          ["Central", "97", "$3,395.00"]]
PEOPLE = [
    ["Name", "City", "Status"],
    ["Ana Ruiz", "Austin", "Active"],
    ["Ben Cole", "Denver", "Paused"],
    ["Cora Lin", "Miami", "Active"],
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
PROSE_LINES = [
    "Revenue rose 12 percent to 4.2",
    "million dollars in 2026 while",
    "costs fell 3 percent to 1.8",
    "million and headcount grew by",
    "240 people across 14 offices",
    "during the year as retention",
    "improved steadily in every",
    "region the report covered and",
    "hiring slowed during winter.",
]

W3 = [86, 52, 86]          # three-column table, 224pt wide
W2 = [96, 84]              # two-column table, 180pt wide
W4 = [62, 52, 72, 62]      # four-column table, 248pt wide
LEFT_X = 48
RIGHT_X = 340              # gutter of 68pt after a 224pt left table
TOP = 700


def _draw_table(pdf, rows, x, top, widths, ruled, row_h=18):
    pdf.setFont("Helvetica", 10)
    for r, row in enumerate(rows):
        baseline = top - r * row_h
        cell_x = x
        for cell, width in zip(row, widths):
            pdf.drawString(cell_x + 4, baseline, cell)
            cell_x += width
    if ruled:
        total_w = sum(widths)
        grid_top = top + 12
        grid_bottom = top - (len(rows) - 1) * row_h - 6
        pdf.setStrokeColorRGB(0.5, 0.5, 0.5)
        pdf.setLineWidth(0.5)
        cell_x = x
        for width in widths + [0]:
            pdf.line(cell_x, grid_bottom, cell_x, grid_top)
            cell_x += width
        for r in range(len(rows) + 1):
            y = grid_top - r * row_h
            pdf.line(x, y, x + total_w, y)


def _draw_prose(pdf, x, top):
    pdf.setFont("Helvetica", 10)
    for i, line in enumerate(PROSE_LINES):
        pdf.drawString(x, top - i * 14, line)


def _make_pdf(draw):
    buf = io.BytesIO()
    pdf = canvas.Canvas(buf, pagesize=LETTER)
    draw(pdf)
    pdf.showPage()
    pdf.save()
    return buf.getvalue()


def _pair(left, right):
    """left/right: (rows, widths, ruled, top) drawn at LEFT_X/RIGHT_X."""
    def draw(pdf):
        rows, widths, ruled, top = left
        _draw_table(pdf, rows, LEFT_X, top, widths, ruled)
        rows, widths, ruled, top = right
        _draw_table(pdf, rows, RIGHT_X, top, widths, ruled)
    return draw


# (name, draw, ground-truth tables, is_guard)
CASES = [
    ("ruled left, borderless right",
     _pair((ITEMS, W3, True, TOP), (REGIONS, W3, False, TOP)),
     [ITEMS, REGIONS], False),
    ("borderless left, ruled right",
     _pair((REGIONS, W3, False, TOP), (ITEMS, W3, True, TOP)),
     [REGIONS, ITEMS], False),
    ("ruled left taller, borderless right lower",
     _pair((REGIONS_LONG, W3, True, TOP), (ITEMS, W3, False, TOP - 36)),
     [REGIONS_LONG, ITEMS], False),
    ("borderless left lower, ruled right taller",
     _pair((ITEMS, W3, False, TOP - 36), (REGIONS_LONG, W3, True, TOP)),
     [ITEMS, REGIONS_LONG], False),
    ("two borderless tables",
     _pair((ITEMS, W3, False, TOP), (REGIONS, W3, False, TOP)),
     [ITEMS, REGIONS], False),
    ("two ruled tables",
     _pair((ITEMS, W3, True, TOP), (REGIONS, W3, True, TOP)),
     [ITEMS, REGIONS], False),
    ("ruled left, text-only borderless right",
     _pair((ITEMS, W3, True, TOP), (PEOPLE, W3, False, TOP)),
     [ITEMS, PEOPLE], False),
    ("borderless two-column left, ruled four-column right",
     _pair((TOTALS, W2, False, TOP), (RATES, W4, True, TOP)),
     [TOTALS, RATES], False),
    ("guard: ruled left, numeric prose right",
     lambda pdf: (_draw_table(pdf, ITEMS, LEFT_X, TOP, W3, True),
                  _draw_prose(pdf, RIGHT_X, TOP)),
     [ITEMS], True),
    ("guard: numeric prose left, ruled right",
     lambda pdf: (_draw_prose(pdf, LEFT_X, TOP),
                  _draw_table(pdf, ITEMS, RIGHT_X, TOP, W3, True)),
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
    for name, draw, ground_truth, is_guard in CASES:
        pages = extract_pages(_make_pdf(draw), max_pages=10)
        predicted = [t for page in pages for t in page.tables]
        f1, exact = _score(ground_truth, predicted)
        print(f"{name}: cell F1 {f1:.4f}, tables {len(predicted)} "
              f"predicted / {len(ground_truth)} true, "
              f"{exact} exact")
        if not is_guard:
            f1s.append(f1)
            exact_total += exact
            table_total += len(ground_truth)
    print(f"side-by-side slice: mean cell F1 {sum(f1s) / len(f1s):.4f} "
          f"over {len(f1s)} documents, {exact_total}/{table_total} "
          f"tables exact")


if __name__ == "__main__":
    main()
