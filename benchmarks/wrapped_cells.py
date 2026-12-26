"""Wrapped cells benchmark: a long cell that wraps onto a second
line inside a borderless table, plus guards.

A ruled table keeps a wrapped cell in one cell, because the grid
says where the row ends. A borderless table has no grid, so the
text strategy reads each visual line as its own row: the wrapped
cell arrives as two rows, one of them holding only the first or
the last line of the description with the quantity and total on
the other line, and a vertically centred row can fail the shape
gate and lose the whole table. Sorting or summing that output
needs the fragments pasted back together by hand.

All documents are synthetic with fictional data and known ground
truth, generated deterministically below. The score is cell-level
F1 (a predicted cell counts when its text matches a ground-truth
cell, counted with multiplicity), plus an exact-table count: a
predicted table counts when its rows match a ground-truth table
exactly. Cell F1 alone understates the split, because the
quantity and total cells still match while the description
arrives in pieces, so the exact-table count carries the result.
Guards check that section header rows stay rows, a caption above
a borderless table stays out of it, sparse empty cells stay
empty, long unwrapped descriptions are unchanged, a ruled
wrapped table is unchanged, and a prose page stays prose.

Run from the project root:
    .venv/bin/python benchmarks/wrapped_cells.py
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

DESCRIBED = [["Description", "Qty", "Total"],
             ["Widget A deluxe edition with carrying case and "
              "spare battery pack", "10", "$45.00"],
             ["Widget B standard pack", "3", "$38.97"],
             ["Service fee monthly plan with priority support "
              "included", "1", "$25.00"],
             ["Gadget", "7", "$70.00"]]
MIDDLE = [["SKU", "Description", "Total"],
          ["A-100", "Deluxe widget with carrying case and spare "
           "battery", "$45.00"],
          ["B-200", "Standard pack", "$38.97"],
          ["C-300", "Monthly plan with priority support included",
           "$25.00"],
          ["D-400", "Gadget", "$70.00"]]
THREE_LINE = [["Description", "Qty", "Total"],
              ["Widget A deluxe edition with carrying case, spare "
               "battery pack, travel adapter and printed setup "
               "guide for new users", "10", "$45.00"],
              ["Widget B standard pack", "3", "$38.97"],
              ["Gadget", "7", "$70.00"],
              ["Cable", "12", "$60.00"]]
SECTIONS = [["Item", "Qty", "Total"],
            ["Hardware", "", ""],
            ["Widget A", "10", "$45.00"],
            ["Widget B", "3", "$38.97"],
            ["Services", "", ""],
            ["Service fee", "1", "$25.00"],
            ["Support", "2", "$50.00"]]
ITEMS = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Service fee", "1", "$25.00"],
         ["Gadget", "7", "$70.00"]]
SPARSE = [["Item", "Qty", "Discount", "Total"],
          ["Widget A", "10", "", "$45.00"],
          ["Widget B", "", "5%", "$38.97"],
          ["Service fee", "1", "", "$25.00"],
          ["Gadget", "7", "10%", "$70.00"],
          ["Cable", "12", "", "$60.00"]]
UNWRAPPED = [["Description", "Qty", "Total"],
             ["Widget A deluxe edition", "10", "$45.00"],
             ["Widget B standard pack", "3", "$38.97"],
             ["Service fee monthly plan", "1", "$25.00"],
             ["Gadget with extra cable", "7", "$70.00"],
             ["Cable braided two metre", "12", "$60.00"]]
PROSE = ("The quarter closed with strong demand across all regions "
         "and channels, and the team expects similar growth in the "
         "next period as new stores open and existing ones expand "
         "their assortment for customers in every market served.")
_SHEET = getSampleStyleSheet()


def _make_pdf(elements):
    buf = io.BytesIO()
    SimpleDocTemplate(buf, pagesize=LETTER).build(elements)
    return buf.getvalue()


def _wrapped(rows, widths, valign, wrap_cols):
    """Table whose long cells are paragraphs, so they wrap."""
    cells = [[Paragraph(cell, _SHEET["BodyText"])
              if col in wrap_cols and len(cell.split()) >= 4 else cell
              for col, cell in enumerate(row)] for row in rows]
    style = TableStyle([("VALIGN", (0, 0), (-1, -1), valign)])
    return _make_pdf([Table(cells, colWidths=widths, style=style)])


def _plain(rows, widths, style=None):
    return _make_pdf([Table(rows, colWidths=widths, style=style)])


# (name, pdf bytes, ground-truth tables, is_guard)
CASES = [
    ("description wraps, top aligned",
     _wrapped(DESCRIBED, [220, 50, 70], "TOP", {0}), [DESCRIBED],
     False),
    ("description wraps, bottom aligned",
     _wrapped(DESCRIBED, [220, 50, 70], "BOTTOM", {0}), [DESCRIBED],
     False),
    ("description wraps, middle aligned",
     _wrapped(DESCRIBED, [220, 50, 70], "MIDDLE", {0}), [DESCRIBED],
     False),
    ("middle column wraps, top aligned",
     _wrapped(MIDDLE, [70, 220, 70], "TOP", {1}), [MIDDLE], False),
    ("middle column wraps, bottom aligned",
     _wrapped(MIDDLE, [70, 220, 70], "BOTTOM", {1}), [MIDDLE],
     False),
    ("middle column wraps, middle aligned",
     _wrapped(MIDDLE, [70, 220, 70], "MIDDLE", {1}), [MIDDLE],
     False),
    ("description wraps over three lines, top aligned",
     _wrapped(THREE_LINE, [200, 50, 70], "TOP", {0}), [THREE_LINE],
     False),
    ("description wraps over three lines, bottom aligned",
     _wrapped(THREE_LINE, [200, 50, 70], "BOTTOM", {0}),
     [THREE_LINE], False),
    ("guard: section header rows stay rows",
     _plain(SECTIONS, [180, 50, 70]), [SECTIONS], True),
    ("guard: caption above a borderless table",
     _make_pdf([Paragraph("Table 1: Quarterly items by region and "
                          "channel", _SHEET["BodyText"]),
                Spacer(1, 6),
                Table(ITEMS, colWidths=[160, 60, 80])]),
     [ITEMS], True),
    ("guard: sparse empty cells stay empty",
     _plain(SPARSE, [140, 50, 70, 70]), [SPARSE], True),
    ("guard: long unwrapped descriptions unchanged",
     _plain(UNWRAPPED, [300, 60, 80]), [UNWRAPPED], True),
    ("guard: ruled wrapped table unchanged",
     _make_pdf([Table(
         [[Paragraph(cell, _SHEET["BodyText"])
           if col == 0 and len(cell.split()) >= 4 else cell
           for col, cell in enumerate(row)] for row in DESCRIBED],
         colWidths=[220, 50, 70],
         style=TableStyle([
             ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
             ("VALIGN", (0, 0), (-1, -1), "TOP")]))]),
     [DESCRIBED], True),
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
    print(f"wrapped cells slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
