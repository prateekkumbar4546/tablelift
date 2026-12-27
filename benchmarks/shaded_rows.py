"""Shaded rows benchmark: a table styled with alternating row
shading and no ruling lines, plus guards.

Row shading is drawn as one filled rectangle per row. The
line-based strategy reads the rectangle edges as ruling lines:
the horizontal edges form rows, but there are no vertical edges
inside, so the table arrives as a single column of whole lines
such as "Widget A 10 $45.00", and a header row left unshaded
falls outside the rectangle stack and is lost entirely. Because
a ruled table was found, the borderless text strategy never
re-reads the region, so the columns are never recovered and
nothing in the output marks the loss.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level
F1 (a predicted cell counts when its text matches a ground-truth
cell, counted with multiplicity), plus an exact-table count: a
predicted table counts when its rows match a ground-truth table
exactly. Cell F1 alone understates the collapse, because a
merged line still contains every word, so the exact-table count
carries the result. Guards check that a genuine one-column ruled
list and a one-column shaded list stay one column, a ruled grid
and a booktabs table are unchanged, a shaded header alone and a
fully shaded table are unchanged, and a prose page stays prose.

Run from the project root:
    .venv/bin/python benchmarks/shaded_rows.py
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
    Spacer,
    Table,
    TableStyle,
)

from src.converter import extract_pages  # noqa: E402

ITEMS = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Service fee", "1", "$25.00"],
         ["Gadget", "7", "$70.00"],
         ["Cable", "12", "$60.00"]]
WIDE = [["Region", "Orders", "Returns", "Revenue"],
        ["North", "1,204", "31", "$52,110"],
        ["South", "986", "24", "$41,870"],
        ["East", "1,512", "40", "$66,305"],
        ["West", "873", "19", "$38,940"]]
WITH_TOTAL = ITEMS + [["Total", "", "$238.97"]]
SECOND = [["Date", "Category", "Amount"],
          ["2026-09-01", "Travel", "$210.40"],
          ["2026-09-15", "Software", "$49.00"],
          ["2026-09-28", "Meals", "$86.15"],
          ["2026-10-03", "Travel", "$132.75"]]
LIST_ROWS = [["Widget A"], ["Widget B"], ["Service fee"],
             ["Gadget"], ["Cable"]]
PROSE = ("The quarter closed with strong demand across all regions "
         "and channels, and the team expects similar growth in the "
         "next period as new stores open and existing ones expand "
         "their assortment for customers in every market served.")
_SHEET = getSampleStyleSheet()
_ZEBRA_BODY = TableStyle([("ROWBACKGROUNDS", (0, 1), (-1, -1),
                           [colors.white, colors.lightgrey])])
_ZEBRA_ALL = TableStyle([("ROWBACKGROUNDS", (0, 0), (-1, -1),
                          [colors.lightgrey, colors.white])])


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _table(rows, widths, style):
    return Table(rows, colWidths=widths, style=style)


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("shaded body rows, plain header",
     _make_pdf([_table(ITEMS, [160, 60, 80], _ZEBRA_BODY)]),
     [ITEMS], False),
    ("shaded rows from the header",
     _make_pdf([_table(ITEMS, [160, 60, 80], _ZEBRA_ALL)]),
     [ITEMS], False),
    ("shaded table under a caption paragraph",
     _make_pdf([Paragraph("Quarterly items by region and channel",
                          _SHEET["BodyText"]),
                Spacer(1, 12),
                _table(ITEMS, [160, 60, 80], _ZEBRA_BODY)]),
     [ITEMS], False),
    ("shaded table, right-aligned numbers",
     _make_pdf([_table(ITEMS, [160, 60, 80], TableStyle([
         ("ROWBACKGROUNDS", (0, 1), (-1, -1),
          [colors.white, colors.lightgrey]),
         ("ALIGN", (1, 0), (-1, -1), "RIGHT")]))]),
     [ITEMS], False),
    ("shaded four-column table",
     _make_pdf([_table(WIDE, [120, 80, 80, 100], _ZEBRA_BODY)]),
     [WIDE], False),
    ("shaded table with a totals row",
     _make_pdf([_table(WITH_TOTAL, [160, 60, 80], _ZEBRA_BODY)]),
     [WITH_TOTAL], False),
    ("two shaded tables stacked",
     _make_pdf([_table(ITEMS, [160, 60, 80], _ZEBRA_BODY),
                Spacer(1, 36),
                _table(SECOND, [110, 110, 80], _ZEBRA_BODY)]),
     [ITEMS, SECOND], False),
    ("shaded table above a borderless table",
     _make_pdf([_table(ITEMS, [160, 60, 80], _ZEBRA_BODY),
                Spacer(1, 36),
                Table(SECOND, colWidths=[110, 110, 80])]),
     [ITEMS, SECOND], False),
    ("guard: one-column ruled list stays one column",
     _make_pdf([_table([["Item"]] + LIST_ROWS, [200], TableStyle([
         ("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))]),
     [[["Item"]] + LIST_ROWS], True),
    ("guard: one-column shaded list stays one column",
     _make_pdf([_table(LIST_ROWS, [200], _ZEBRA_ALL)]),
     [LIST_ROWS], True),
    ("guard: ruled grid unchanged",
     _make_pdf([_table(ITEMS, [160, 60, 80], TableStyle([
         ("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))]),
     [ITEMS], True),
    ("guard: booktabs rules unchanged",
     _make_pdf([_table(ITEMS, [160, 60, 80], TableStyle([
         ("LINEABOVE", (0, 0), (-1, 0), 1, colors.black),
         ("LINEBELOW", (0, 0), (-1, 0), 0.5, colors.black),
         ("LINEBELOW", (0, -1), (-1, -1), 1, colors.black)]))]),
     [ITEMS], True),
    ("guard: shaded header alone unchanged",
     _make_pdf([_table(ITEMS, [160, 60, 80], TableStyle([
         ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey)]))]),
     [ITEMS], True),
    ("guard: fully shaded table unchanged",
     _make_pdf([_table(ITEMS, [160, 60, 80], TableStyle([
         ("BACKGROUND", (0, 0), (-1, -1), colors.lightgrey)]))]),
     [ITEMS], True),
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
    print(f"shaded rows slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
