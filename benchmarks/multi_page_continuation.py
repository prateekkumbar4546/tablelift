"""Multi-page continuation benchmark: one table split across pages
with its header row repeated on each page, plus guards.

A long table in a report or statement flows onto the next page and
the generator repeats the header row there so the page reads on its
own. Extracted page by page, that one table used to come back as
two or three separate tables, each with its own header row, so a
spreadsheet user had to delete the repeated headers and paste the
fragments together by hand before sorting or summing anything, and
a repeated header left in the middle silently breaks both.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level F1
(a predicted cell counts when its text matches a ground-truth cell,
counted with multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table exactly.
Cell F1 alone understates the split, because every fragment cell
still matches, so the exact-table count carries the result. Guards
check that separate tables sharing a header on consecutive pages
stay separate: captioned tables, short tables, a captioned table
after a full page, and a full page followed by a different table.

Run from the project root:
    .venv/bin/python benchmarks/multi_page_continuation.py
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
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from src.converter import extract_pages  # noqa: E402

HEADER = ["Item", "Qty", "Total"]
ROWS = [HEADER] + [[f"Item{i}", str(i), f"${i}.00"]
                   for i in range(1, 80)]
REGIONS = [["Region", "Units", "Revenue"]] + [
    [name, str(units), f"${units * 35}.00"]
    for name, units in [("North", 120), ("South", 85), ("East", 210),
                        ("West", 64), ("Central", 97), ("Coastal", 143)]
]
WIDE = [["Code", "Name", "Qty", "Price", "Total"]] + [
    [f"C{i:03d}", f"Part{i}", str(i % 9 + 1), "$2.50",
     f"${(i % 9 + 1) * 2.5:.2f}"] for i in range(1, 70)
]
_GRID = TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey)])
_WIDTHS = [160, 80, 100]
_SHEET = getSampleStyleSheet()


def _make_pdf(elements, running=False):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=LETTER)
    if running:
        def decorate(canvas, _doc):
            canvas.saveState()
            canvas.setFont("Helvetica", 9)
            canvas.drawString(72, 752, "Quarterly statement")
            canvas.drawCentredString(306, 36, f"Page {_doc.page}")
            canvas.restoreState()
        doc.build(elements, onFirstPage=decorate,
                  onLaterPages=decorate)
    else:
        doc.build(elements)
    return buf.getvalue()


def _long(rows, ruled=False, widths=_WIDTHS):
    return Table(rows, repeatRows=1, colWidths=widths,
                 style=_GRID if ruled else None)


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("ruled table over three pages, header repeated",
     _make_pdf([_long(ROWS, ruled=True)]), [ROWS], False),
    ("borderless table over three pages, header repeated",
     _make_pdf([_long(ROWS)]), [ROWS], False),
    ("ruled table over two pages, header repeated",
     _make_pdf([_long(ROWS[:45], ruled=True)]), [ROWS[:45]], False),
    ("borderless table over two pages, header repeated",
     _make_pdf([_long(ROWS[:45])]), [ROWS[:45]], False),
    ("ruled continuation with running header and page numbers",
     _make_pdf([_long(ROWS, ruled=True)], running=True),
     [ROWS], False),
    ("borderless continuation with running header and page numbers",
     _make_pdf([_long(ROWS)], running=True), [ROWS], False),
    ("table after an intro paragraph, then continuing",
     _make_pdf([Paragraph("Sales by item for the quarter follow.",
                          _SHEET["BodyText"]),
                Spacer(1, 10), _long(ROWS, ruled=True)]),
     [ROWS], False),
    ("wide ruled table over three pages, header repeated",
     _make_pdf([_long(WIDE, ruled=True,
                      widths=[70, 110, 60, 80, 90])]),
     [WIDE], False),
    ("guard: captioned tables with the same header stay separate",
     _make_pdf([Paragraph("January sales", _SHEET["Heading2"]),
                Table(ROWS[:6], colWidths=_WIDTHS), PageBreak(),
                Paragraph("February sales", _SHEET["Heading2"]),
                Table(ROWS[:6], colWidths=_WIDTHS)]),
     [ROWS[:6], ROWS[:6]], True),
    ("guard: short tables with the same header stay separate",
     _make_pdf([Table(ROWS[:6], colWidths=_WIDTHS), PageBreak(),
                Table(ROWS[:6], colWidths=_WIDTHS)]),
     [ROWS[:6], ROWS[:6]], True),
    ("guard: captioned table after a full page stays separate",
     _make_pdf([Table(ROWS[:35], colWidths=_WIDTHS), PageBreak(),
                Paragraph("February sales", _SHEET["Heading2"]),
                Spacer(1, 10),
                Table([HEADER] + ROWS[40:45], colWidths=_WIDTHS)]),
     [ROWS[:35], [HEADER] + ROWS[40:45]], True),
    ("guard: full page then a different table stays separate",
     _make_pdf([Table(ROWS[:35], colWidths=_WIDTHS), PageBreak(),
                Table(REGIONS, colWidths=_WIDTHS)]),
     [ROWS[:35], REGIONS], True),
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
    print(f"multi-page continuation slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
