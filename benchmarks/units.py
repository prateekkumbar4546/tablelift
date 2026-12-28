"""Units benchmark: measurements split, clipped, or dropped.

Spec sheets, shipping tables, and lab reports write a
measurement as "12.5 kg", "500 ml", or "72 °F". Read by word
position, the unit is a second token: in the final column
under a short header it runs past the inferred table edge
and is clipped mid-unit ("12.5 k") or dropped outright, so
the workbook holds a bare number with no sign of what it
measures, and in other columns the aligned gap splits the
measurement into a value column and a unit column under an
empty header. A range or tolerance carrying a unit
("10 - 15 kg", "10.5 ± 0.3 kg") splits the same way.
Measurements also stayed text in the workbook, so a weight
column could not be summed or sorted.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score
is cell-level F1 (a predicted cell counts when its text
matches a ground-truth cell, counted with multiplicity),
plus an exact-table count: a predicted table counts when
its rows match a ground-truth table exactly. Guards check
that a plain table, a ruled measurement table, a unit
column with its own header, an unknown unit, a count beside
a grade column, a clipped description column, and a prose
page keep the old behaviour. Only a known unit types as a
number, with the unit kept in the display format, so a
mixed column is visibly mixed; a bare single letter that
could be a grade, a size, or a million ("10 m", "72 F")
stays text.

Run from the project root:
    .venv/bin/python benchmarks/units.py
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

KG_FINAL = [["Item", "Qty", "Wt"],
            ["Alpha", "10", "12.5 kg"],
            ["Beta", "3", "8.0 kg"],
            ["Gamma", "7", "20.25 kg"]]
LB_FINAL = [["Item", "Qty", "Wt"],
            ["Alpha", "10", "27.5 lb"],
            ["Beta", "3", "17.6 lb"],
            ["Gamma", "7", "44.1 lb"]]
CM_FINAL = [["Item", "Qty", "Len"],
            ["Alpha", "10", "120 cm"],
            ["Beta", "3", "85 cm"],
            ["Gamma", "7", "210 cm"]]
ML_FINAL = [["Item", "Qty", "Vol"],
            ["Alpha", "10", "500 ml"],
            ["Beta", "3", "250 ml"],
            ["Gamma", "7", "750 ml"]]
MIXED_FINAL = [["Item", "Qty", "Wt"],
               ["Alpha", "10", "12.5 kg"],
               ["Beta", "3", "27.5 lb"],
               ["Gamma", "7", "500 g"]]
GROUPED_FINAL = [["Item", "Qty", "Wt"],
                 ["Alpha", "10", "1,200 kg"],
                 ["Beta", "3", "850 kg"],
                 ["Gamma", "7", "2,450 kg"]]
TEMP_FINAL = [["Item", "Qty", "Temp"],
              ["Alpha", "10", "72 °F"],
              ["Beta", "3", "68 °F"],
              ["Gamma", "7", "75 °F"]]
NEGATIVE_FINAL = [["Item", "Qty", "Temp"],
                  ["Alpha", "10", "-5 °C"],
                  ["Beta", "3", "-12 °C"],
                  ["Gamma", "7", "3 °C"]]
TIGHT_FINAL = [["Item", "Qty", "Wt"],
               ["Alpha", "10", "12.5kg"],
               ["Beta", "3", "8.0kg"],
               ["Gamma", "7", "20.25kg"]]
KG_MIDDLE = [["Item", "Wt", "Qty"],
             ["Alpha", "12.5 kg", "10"],
             ["Beta", "8.0 kg", "3"],
             ["Gamma", "20.25 kg", "7"]]
# The unit set in a narrow column of its own, the way a spec
# sheet aligns it, is half of one measurement, not a column.
UNIT_COLUMN_ROWS = [["Item", "Wt", ""],
                    ["Alpha", "12.5", "kg"],
                    ["Beta", "8.0", "kg"],
                    ["Gamma", "20.25", "kg"]]
UNIT_COLUMN = [["Item", "Wt"],
               ["Alpha", "12.5 kg"],
               ["Beta", "8.0 kg"],
               ["Gamma", "20.25 kg"]]
RANGE_MIDDLE = [["Item", "Wt", "Qty"],
                ["Alpha", "10 - 15 kg", "10"],
                ["Beta", "8 - 12 kg", "3"],
                ["Gamma", "20 - 25 kg", "7"]]
RANGE_BOTH_MIDDLE = [["Item", "Wt", "Qty"],
                     ["Alpha", "10 kg - 15 kg", "10"],
                     ["Beta", "8 kg - 12 kg", "3"],
                     ["Gamma", "20 kg - 25 kg", "7"]]
RANGE_FINAL = [["Item", "Qty", "Wt"],
               ["Alpha", "10", "10 - 15 kg"],
               ["Beta", "3", "8 - 12 kg"],
               ["Gamma", "7", "20 - 25 kg"]]
PLUS_MINUS_FINAL = [["Item", "Qty", "Wt"],
                    ["Alpha", "10", "10.5 ± 0.3 kg"],
                    ["Beta", "3", "8.0 ± 0.2 kg"],
                    ["Gamma", "7", "20.0 ± 0.5 kg"]]
EMPTY_CELL = [["Item", "Wt", "Qty"],
              ["Alpha", "12.5 kg", "10"],
              ["Beta", "", "3"],
              ["Gamma", "20.25 kg", "7"],
              ["Delta", "9.5 kg", "2"]]
FOUR_COL = [["Region", "Orders", "Wt", "Share"],
            ["North", "120", "12.5 kg", "30%"],
            ["South", "80", "8.0 kg", "20%"],
            ["West", "95", "20.25 kg", "25%"]]
SPEED_FINAL = [["Item", "Qty", "Speed"],
               ["Alpha", "10", "60 mph"],
               ["Beta", "3", "45 mph"],
               ["Gamma", "7", "70 mph"]]
ENERGY_FINAL = [["Item", "Qty", "Use"],
                ["Alpha", "10", "1,200 kWh"],
                ["Beta", "3", "850 kWh"],
                ["Gamma", "7", "2,450 kWh"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# A unit column with its own header is a real column.
UNIT_LABELLED = [["Item", "Wt", "Unit"],
                 ["Alpha", "12.5", "kg"],
                 ["Beta", "8.0", "kg"],
                 ["Gamma", "20.25", "kg"]]
UNKNOWN = [["Item", "Note", "Qty"],
           ["Alpha", "12 blargs", "10"],
           ["Beta", "8 blargs", "3"],
           ["Gamma", "20 blargs", "7"]]
# A bare letter that could be a grade or a size stays text
# and keeps its own column shape.
GRADE = [["Item", "Score", "Grade"],
         ["Alpha", "92", "A"],
         ["Beta", "85", "B"],
         ["Gamma", "78", "C"]]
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
    ("kilograms in the final column, borderless",
     _make_pdf([Table(KG_FINAL, colWidths=[110, 60, 45])]),
     [KG_FINAL], False),
    ("pounds in the final column, borderless",
     _make_pdf([Table(LB_FINAL, colWidths=[110, 60, 45])]),
     [LB_FINAL], False),
    ("centimetres in the final column, borderless",
     _make_pdf([Table(CM_FINAL, colWidths=[110, 60, 45])]),
     [CM_FINAL], False),
    ("millilitres in the final column, borderless",
     _make_pdf([Table(ML_FINAL, colWidths=[110, 60, 45])]),
     [ML_FINAL], False),
    ("mixed units in the final column, borderless",
     _make_pdf([Table(MIXED_FINAL, colWidths=[110, 60, 45])]),
     [MIXED_FINAL], False),
    ("grouped weights in the final column, borderless",
     _make_pdf([Table(GROUPED_FINAL, colWidths=[110, 60, 55])]),
     [GROUPED_FINAL], False),
    ("temperatures in the final column, borderless",
     _make_pdf([Table(TEMP_FINAL, colWidths=[110, 60, 50])]),
     [TEMP_FINAL], False),
    ("negative temperatures in the final column, borderless",
     _make_pdf([Table(NEGATIVE_FINAL, colWidths=[110, 60, 50])]),
     [NEGATIVE_FINAL], False),
    ("unit written tight in the final column, borderless",
     _make_pdf([Table(TIGHT_FINAL, colWidths=[110, 60, 45])]),
     [TIGHT_FINAL], False),
    ("kilograms in a middle column, borderless",
     _make_pdf([Table(KG_MIDDLE, colWidths=[110, 90, 60])]),
     [KG_MIDDLE], False),
    ("unit in a column of its own, borderless",
     _make_pdf([Table(UNIT_COLUMN_ROWS, colWidths=[110, 70, 50])]),
     [UNIT_COLUMN], False),
    ("weight ranges in a middle column, borderless",
     _make_pdf([Table(RANGE_MIDDLE, colWidths=[90, 130, 50])]),
     [RANGE_MIDDLE], False),
    ("weight ranges with both units, middle column, borderless",
     _make_pdf([Table(RANGE_BOTH_MIDDLE, colWidths=[90, 150, 50])]),
     [RANGE_BOTH_MIDDLE], False),
    ("weight ranges in the final column, borderless",
     _make_pdf([Table(RANGE_FINAL, colWidths=[110, 60, 70])]),
     [RANGE_FINAL], False),
    ("tolerances with a unit in the final column, borderless",
     _make_pdf([Table(PLUS_MINUS_FINAL, colWidths=[110, 60, 80])]),
     [PLUS_MINUS_FINAL], False),
    ("measurements with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[110, 90, 60])]),
     [EMPTY_CELL], False),
    ("measurements in a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[80, 60, 90, 60])]),
     [FOUR_COL], False),
    ("speeds in the final column, borderless",
     _make_pdf([Table(SPEED_FINAL, colWidths=[110, 60, 50])]),
     [SPEED_FINAL], False),
    ("energy use in the final column, borderless",
     _make_pdf([Table(ENERGY_FINAL, colWidths=[110, 60, 65])]),
     [ENERGY_FINAL], False),
    ("measurements under booktabs rules",
     _make_pdf([Table(KG_MIDDLE, colWidths=[110, 90, 60],
                      style=BOOKTABS)]),
     [KG_MIDDLE], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled measurements unchanged",
     _make_pdf([Table(KG_MIDDLE, colWidths=[110, 90, 60],
                      style=GRID)]),
     [KG_MIDDLE], True),
    ("guard: unit column with its own header stays split",
     _make_pdf([Table(UNIT_LABELLED, colWidths=[110, 70, 60])]),
     [UNIT_LABELLED], True),
    ("guard: unknown unit stays as written",
     _make_pdf([Table(UNKNOWN, colWidths=[110, 90, 60])]),
     [UNKNOWN], True),
    ("guard: grade column stays as written",
     _make_pdf([Table(GRADE, colWidths=[110, 70, 60])]),
     [GRADE], True),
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
    print(f"units slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
