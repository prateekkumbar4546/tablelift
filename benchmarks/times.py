"""Times benchmark: clock times and time ranges split or clipped.

Schedules, opening hours, and event tables write a time as
"9:30 AM", "14:45", or "9:30:15 AM", and a window as
"9:30 AM - 11:00 AM". Read by word position, the meridiem is a
second token: in the final column under a short header it runs
past the inferred table edge and is silently dropped, so
"9:30 AM" arrives as "9:30" with the half of the day lost, and
the aligned gaps around a range separator split the window
into three columns under one header and empty ones beside it.
A 24-hour range in the final column loses the whole table.
Times also stayed text in the workbook, so a start column
could not be sorted or subtracted.

All documents are synthetic with fictional data and known
ground truth, generated deterministically below. The score
is cell-level F1 (a predicted cell counts when its text
matches a ground-truth cell, counted with multiplicity),
plus an exact-table count: a predicted table counts when
its rows match a ground-truth table exactly. Guards check
that a plain table, a ruled time table, a meridiem column
with its own header, ratio and invalid-time columns, a
clipped description column, and a prose page keep the old
behaviour. A time range stays text in the workbook: it is
two values, and typing it as one would invent a value the
document never stated. A bare time with no meridiem and an
hour from 1 to 12 also stays text there, because the half
of the day is ambiguous, the same reason slash dates stay
text.

Run from the project root:
    .venv/bin/python benchmarks/times.py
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

AMPM_FINAL = [["Item", "Qty", "At"],
              ["Alpha", "10", "9:30 AM"],
              ["Beta", "3", "11:45 AM"],
              ["Gamma", "7", "2:15 PM"]]
SECONDS_FINAL = [["Item", "Qty", "At"],
                 ["Alpha", "10", "9:30:15 AM"],
                 ["Beta", "3", "11:45:02 AM"],
                 ["Gamma", "7", "2:15:40 PM"]]
LOWER_FINAL = [["Item", "Qty", "At"],
               ["Alpha", "10", "9:30 am"],
               ["Beta", "3", "11:45 am"],
               ["Gamma", "7", "2:15 pm"]]
DOTTED_FINAL = [["Item", "Qty", "At"],
                ["Alpha", "10", "9:30 a.m."],
                ["Beta", "3", "11:45 a.m."],
                ["Gamma", "7", "2:15 p.m."]]
NOSPACE_FINAL = [["Item", "Qty", "At"],
                 ["Alpha", "10", "9:30AM"],
                 ["Beta", "3", "11:45AM"],
                 ["Gamma", "7", "2:15PM"]]
NOON_FINAL = [["Item", "Qty", "At"],
              ["Alpha", "10", "12:00 PM"],
              ["Beta", "3", "12:30 AM"],
              ["Gamma", "7", "1:15 PM"]]
RANGE_MIDDLE = [["Item", "Window", "Qty"],
                ["Alpha", "9:30 AM - 11:00 AM", "10"],
                ["Beta", "1:00 PM - 2:30 PM", "3"],
                ["Gamma", "3:15 PM - 4:45 PM", "7"]]
RANGE_FINAL = [["Item", "Qty", "Window"],
               ["Alpha", "10", "9:30 AM - 11:00 AM"],
               ["Beta", "3", "1:00 PM - 2:30 PM"],
               ["Gamma", "7", "3:15 PM - 4:45 PM"]]
RANGE_24H_FINAL = [["Item", "Qty", "Window"],
                   ["Alpha", "10", "09:30 - 11:00"],
                   ["Beta", "3", "13:00 - 14:30"],
                   ["Gamma", "7", "15:15 - 16:45"]]
RANGE_PARTIAL_FINAL = [["Item", "Qty", "Window"],
                       ["Alpha", "10", "9:30 - 11:00 AM"],
                       ["Beta", "3", "1:00 - 2:30 PM"],
                       ["Gamma", "7", "3:15 - 4:45 PM"]]
RANGE_EMPTY = [["Item", "Window", "Qty"],
               ["Alpha", "9:30 AM - 11:00 AM", "10"],
               ["Beta", "", "3"],
               ["Gamma", "3:15 PM - 4:45 PM", "7"],
               ["Delta", "1:00 PM - 2:30 PM", "2"]]
RANGE_FOUR_COL = [["Region", "Orders", "Window", "Share"],
                  ["North", "1,204", "9:30 AM - 11:00 AM", "10 %"],
                  ["South", "986", "1:00 PM - 2:30 PM", "20 %"],
                  ["East", "1,512", "3:15 PM - 4:45 PM", "5 %"]]
RANGE_ENDASH = [["Item", "Window", "Qty"],
                ["Alpha", "9:30 AM \u2013 11:00 AM", "10"],
                ["Beta", "1:00 PM \u2013 2:30 PM", "3"],
                ["Gamma", "3:15 PM \u2013 4:45 PM", "7"]]
RANGE_TO = [["Item", "Window", "Qty"],
            ["Alpha", "9:30 AM to 11:00 AM", "10"],
            ["Beta", "1:00 PM to 2:30 PM", "3"],
            ["Gamma", "3:15 PM to 4:45 PM", "7"]]
START_END = [["Item", "Start", "End"],
             ["Alpha", "9:30 AM", "11:00 AM"],
             ["Beta", "1:00 PM", "2:30 PM"],
             ["Gamma", "3:15 PM", "4:45 PM"]]
# The meridiem set in a narrow column of its own, the way a
# schedule aligns it, is half of one time, not a column.
MERIDIEM_COLUMN_ROWS = [["Item", "Start", ""],
                        ["Alpha", "9:30", "AM"],
                        ["Beta", "11:45", "AM"],
                        ["Gamma", "2:15", "PM"]]
MERIDIEM_COLUMN = [["Item", "Start"],
                   ["Alpha", "9:30 AM"],
                   ["Beta", "11:45 AM"],
                   ["Gamma", "2:15 PM"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# A meridiem column with its own header is a real column.
MERIDIEM_LABELLED = [["Item", "Start", "AM/PM"],
                     ["Alpha", "9:30", "AM"],
                     ["Beta", "11:45", "AM"],
                     ["Gamma", "2:15", "PM"]]
RATIO = [["Item", "Ratio", "Qty"],
         ["Alpha", "3:1", "10"],
         ["Beta", "16:9", "3"],
         ["Gamma", "4:3", "7"]]
INVALID = [["Item", "At", "Qty"],
           ["Alpha", "25:00", "10"],
           ["Beta", "9:60", "3"],
           ["Gamma", "13:00 PM", "7"]]
BARE = [["Item", "At", "Qty"],
        ["Alpha", "9:30", "10"],
        ["Beta", "11:45", "3"],
        ["Gamma", "2:15", "7"]]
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
    ("meridiem times in the final column, borderless",
     _make_pdf([Table(AMPM_FINAL, colWidths=[110, 60, 60])]),
     [AMPM_FINAL], False),
    ("times with seconds in the final column, borderless",
     _make_pdf([Table(SECONDS_FINAL, colWidths=[110, 60, 40])]),
     [SECONDS_FINAL], False),
    ("lowercase meridiem in the final column, borderless",
     _make_pdf([Table(LOWER_FINAL, colWidths=[110, 60, 60])]),
     [LOWER_FINAL], False),
    ("dotted meridiem in the final column, borderless",
     _make_pdf([Table(DOTTED_FINAL, colWidths=[110, 60, 60])]),
     [DOTTED_FINAL], False),
    ("meridiem written tight in the final column, borderless",
     _make_pdf([Table(NOSPACE_FINAL, colWidths=[110, 60, 40])]),
     [NOSPACE_FINAL], False),
    ("noon and midnight in the final column, borderless",
     _make_pdf([Table(NOON_FINAL, colWidths=[110, 60, 60])]),
     [NOON_FINAL], False),
    ("time ranges in a middle column, borderless",
     _make_pdf([Table(RANGE_MIDDLE, colWidths=[90, 160, 50])]),
     [RANGE_MIDDLE], False),
    ("time ranges in the final column, borderless",
     _make_pdf([Table(RANGE_FINAL, colWidths=[110, 60, 70])]),
     [RANGE_FINAL], False),
    ("24-hour ranges in the final column, borderless",
     _make_pdf([Table(RANGE_24H_FINAL, colWidths=[110, 60, 70])]),
     [RANGE_24H_FINAL], False),
    ("one meridiem for the range, final column, borderless",
     _make_pdf([Table(RANGE_PARTIAL_FINAL, colWidths=[110, 60, 70])]),
     [RANGE_PARTIAL_FINAL], False),
    ("time ranges with one empty cell, borderless",
     _make_pdf([Table(RANGE_EMPTY, colWidths=[90, 160, 50])]),
     [RANGE_EMPTY], False),
    ("time ranges in a four-column table, borderless",
     _make_pdf([Table(RANGE_FOUR_COL, colWidths=[80, 60, 150, 60])]),
     [RANGE_FOUR_COL], False),
    ("en dash time ranges in a middle column, borderless",
     _make_pdf([Table(RANGE_ENDASH, colWidths=[90, 160, 50])]),
     [RANGE_ENDASH], False),
    ("to time ranges in a middle column, borderless",
     _make_pdf([Table(RANGE_TO, colWidths=[90, 160, 50])]),
     [RANGE_TO], False),
    ("labelled start and end columns, borderless",
     _make_pdf([Table(START_END, colWidths=[110, 80, 80])]),
     [START_END], False),
    ("meridiem in a column of its own, borderless",
     _make_pdf([Table(MERIDIEM_COLUMN_ROWS, colWidths=[110, 70, 50])]),
     [MERIDIEM_COLUMN], False),
    ("time ranges under booktabs rules",
     _make_pdf([Table(RANGE_MIDDLE, colWidths=[90, 160, 50],
                      style=BOOKTABS)]),
     [RANGE_MIDDLE], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled time ranges unchanged",
     _make_pdf([Table(RANGE_MIDDLE, colWidths=[90, 160, 50],
                      style=GRID)]),
     [RANGE_MIDDLE], True),
    ("guard: meridiem column with its own header stays split",
     _make_pdf([Table(MERIDIEM_LABELLED, colWidths=[110, 70, 60])]),
     [MERIDIEM_LABELLED], True),
    ("guard: ratio column stays as written",
     _make_pdf([Table(RATIO, colWidths=[110, 70, 60])]),
     [RATIO], True),
    ("guard: invalid times stay as written",
     _make_pdf([Table(INVALID, colWidths=[110, 80, 60])]),
     [INVALID], True),
    ("guard: bare times stay as written",
     _make_pdf([Table(BARE, colWidths=[110, 80, 60])]),
     [BARE], True),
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
    print(f"times slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
