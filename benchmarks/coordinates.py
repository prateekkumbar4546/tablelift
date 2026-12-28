"""Coordinates benchmark: latitude and longitude split or clipped.

Site lists, survey reports, and asset registers write a
position as "40.7128, -74.0060", "40.7128 N, 74.0060 W",
or "40° 42' 46\" N, 74° 0' 22\" W". Read
by word position, the second half is extra tokens: in
the final column under a short header it runs past the
inferred table edge and is clipped or split into columns
of its own under empty headers, and a pair aligned token
by token in a middle column arrives as two, three, or
four columns instead of one cell. A coordinate pair here
is a latitude and a longitude, in that order, written as
signed decimal degrees, decimal degrees with hemisphere
letters, degrees and decimal minutes, or degrees,
minutes, and seconds, with the latitude within 90
degrees and the longitude within 180. It stays text in
the workbook, because it is two values, not one number:
typing either half alone would drop the other.

All documents are synthetic with fictional data and
known ground truth, generated deterministically below.
The score is cell-level F1 (a predicted cell counts when
its text matches a ground-truth cell, counted with
multiplicity), plus an exact-table count: a predicted
table counts when its rows match a ground-truth table
exactly. Guards check that a plain table, a ruled
coordinate table, labelled latitude and longitude
columns, a plain pair of numbers, an out-of-range
latitude, a clipped description column, and a prose page
keep the old behaviour.

Run from the project root:
    .venv/bin/python benchmarks/coordinates.py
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

DECIMAL_FINAL = [["Name", "Qty", "Coords"],
                 ["Alpha", "10", "40.7128, -74.0060"],
                 ["Beta", "3", "34.0522, -118.2437"],
                 ["Gamma", "7", "-33.8688, 151.2093"]]
DECIMAL_SHORT = [["Name", "Qty", "Coords"],
                 ["Alpha", "10", "40.71, -74.01"],
                 ["Beta", "3", "34.05, -118.24"],
                 ["Gamma", "7", "-33.87, 151.21"]]
DECIMAL_PLUS = [["Name", "Qty", "Coords"],
                ["Alpha", "10", "+40.7128, -74.0060"],
                ["Beta", "3", "+34.0522, -118.2437"],
                ["Gamma", "7", "-33.8688, +151.2093"]]
DECIMAL_SPACE = [["Name", "Qty", "Coords"],
                 ["Alpha", "10", "40.7128 -74.0060"],
                 ["Beta", "3", "34.0522 -118.2437"],
                 ["Gamma", "7", "-33.8688 151.2093"]]
HEMI_FINAL = [["Name", "Qty", "Coords"],
              ["Alpha", "10", "40.7128 N, 74.0060 W"],
              ["Beta", "3", "34.0522 N, 118.2437 W"],
              ["Gamma", "7", "33.8688 S, 151.2093 E"]]
DEGREE_FINAL = [["Name", "Qty", "Coords"],
                ["Alpha", "10", "40.7128° N, 74.0060° W"],
                ["Beta", "3", "34.0522° N, 118.2437° W"],
                ["Gamma", "7", "33.8688° S, 151.2093° E"]]
DMS_FINAL = [["Name", "Qty", "Coords"],
             ["Alpha", "10", "40° 42' 46\" N, 74° 0' 22\" W"],
             ["Beta", "3", "34° 3' 8\" N, 118° 14' 37\" W"],
             ["Gamma", "7", "51° 30' 26\" N, 0° 7' 39\" W"]]
DMS_TIGHT = [["Name", "Qty", "Coords"],
             ["Alpha", "10", "40°42'46\"N, 74°0'22\"W"],
             ["Beta", "3", "34°3'8\"N, 118°14'37\"W"],
             ["Gamma", "7", "51°30'26\"N, 0°7'39\"W"]]
DDM_FINAL = [["Name", "Qty", "Coords"],
             ["Alpha", "10", "40° 42.768' N, 74° 0.372' W"],
             ["Beta", "3", "34° 3.132' N, 118° 14.622' W"],
             ["Gamma", "7", "51° 30.433' N, 0° 7.650' W"]]
MIXED_FINAL = [["Name", "Qty", "Coords"],
               ["Alpha", "10", "40.7128, -74.0060"],
               ["Beta", "3", "34.0522 N, 118.2437 W"],
               ["Gamma", "7", "-33.8688, 151.2093"]]
DECIMAL_MIDDLE = [["Name", "Coords", "Qty"],
                  ["Alpha", "40.7128, -74.0060", "10"],
                  ["Beta", "34.0522, -118.2437", "3"],
                  ["Gamma", "-33.8688, 151.2093", "7"]]
HEMI_MIDDLE = [["Name", "Coords", "Qty"],
               ["Alpha", "40.7128 N, 74.0060 W", "10"],
               ["Beta", "34.0522 N, 118.2437 W", "3"],
               ["Gamma", "33.8688 S, 151.2093 E", "7"]]
# Each half aligned in a column of its own, the way a
# register aligns them, is one position, not two columns.
HALF_COLUMNS_ROWS = [["Name", "Coords", "", "Qty"],
                     ["Alpha", "40.7128,", "-74.0060", "10"],
                     ["Beta", "34.0522,", "-118.2437", "3"],
                     ["Gamma", "-33.8688,", "151.2093", "7"]]
TOKEN_COLUMNS_ROWS = [["Name", "Coords", "", "", "", "Qty"],
                      ["Alpha", "40.7128", "N,", "74.0060", "W", "10"],
                      ["Beta", "34.0522", "N,", "118.2437", "W", "3"],
                      ["Gamma", "33.8688", "S,", "151.2093", "E", "7"]]
EMPTY_CELL = [["Name", "Coords", "Qty"],
              ["Alpha", "40.7128, -74.0060", "10"],
              ["Beta", "", "3"],
              ["Gamma", "-33.8688, 151.2093", "7"],
              ["Delta", "51.5074, -0.1278", "2"]]
FOUR_COL = [["City", "Staff", "Coords", "Share"],
            ["North", "120", "40.7128, -74.0060", "30%"],
            ["South", "80", "34.0522, -118.2437", "20%"],
            ["West", "95", "51.5074, -0.1278", "25%"]]
PLAIN = [["Item", "Qty", "Total"],
         ["Widget A", "10", "$45.00"],
         ["Widget B", "3", "$38.97"],
         ["Gadget", "7", "$70.00"]]
# Labelled latitude and longitude columns are real columns.
LABELLED = [["Name", "Lat", "Lon"],
            ["Alpha", "40.7128", "-74.0060"],
            ["Beta", "34.0522", "-118.2437"],
            ["Gamma", "-33.8688", "151.2093"]]
# A plain pair of whole numbers is not read as a position.
NUMBER_PAIR = [["Name", "Qty", "Pair"],
               ["Alpha", "10", "40, 74"],
               ["Beta", "3", "34, 118"],
               ["Gamma", "7", "33, 151"]]
# A latitude past the pole is not a position either.
OUT_OF_RANGE = [["Name", "Qty", "Pair"],
                ["Alpha", "10", "140.7128, -74.0060"],
                ["Beta", "3", "134.0522, -118.2437"],
                ["Gamma", "7", "233.8688, 151.2093"]]
DESCRIPTION = [["Name", "Qty", "Note"],
               ["Alpha", "10", "call back - March"],
               ["Beta", "3", "left message - soon"],
               ["Gamma", "7", "wrong number - only"]]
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
    ("signed decimal degrees in the final column, borderless",
     _make_pdf([Table(DECIMAL_FINAL, colWidths=[110, 60, 90])]),
     [DECIMAL_FINAL], False),
    ("two-decimal degrees in the final column, borderless",
     _make_pdf([Table(DECIMAL_SHORT, colWidths=[110, 60, 80])]),
     [DECIMAL_SHORT], False),
    ("plus-signed degrees in the final column, borderless",
     _make_pdf([Table(DECIMAL_PLUS, colWidths=[110, 60, 100])]),
     [DECIMAL_PLUS], False),
    ("space-separated degrees in the final column, borderless",
     _make_pdf([Table(DECIMAL_SPACE, colWidths=[110, 60, 90])]),
     [DECIMAL_SPACE], False),
    ("hemisphere letters in the final column, borderless",
     _make_pdf([Table(HEMI_FINAL, colWidths=[110, 60, 110])]),
     [HEMI_FINAL], False),
    ("degree marks in the final column, borderless",
     _make_pdf([Table(DEGREE_FINAL, colWidths=[110, 60, 120])]),
     [DEGREE_FINAL], False),
    ("degrees minutes seconds in the final column, borderless",
     _make_pdf([Table(DMS_FINAL, colWidths=[110, 60, 150])]),
     [DMS_FINAL], False),
    ("tight degrees minutes seconds in the final column, borderless",
     _make_pdf([Table(DMS_TIGHT, colWidths=[110, 60, 120])]),
     [DMS_TIGHT], False),
    ("decimal minutes in the final column, borderless",
     _make_pdf([Table(DDM_FINAL, colWidths=[110, 60, 140])]),
     [DDM_FINAL], False),
    ("mixed formats in the final column, borderless",
     _make_pdf([Table(MIXED_FINAL, colWidths=[110, 60, 110])]),
     [MIXED_FINAL], False),
    ("signed decimal degrees in a middle column, borderless",
     _make_pdf([Table(DECIMAL_MIDDLE, colWidths=[80, 130, 50])]),
     [DECIMAL_MIDDLE], False),
    ("hemisphere letters in a middle column, borderless",
     _make_pdf([Table(HEMI_MIDDLE, colWidths=[80, 150, 50])]),
     [HEMI_MIDDLE], False),
    ("each half in a column of its own, borderless",
     _make_pdf([Table(HALF_COLUMNS_ROWS,
                      colWidths=[80, 75, 80, 50])]),
     [DECIMAL_MIDDLE], False),
    ("each token in a column of its own, borderless",
     _make_pdf([Table(TOKEN_COLUMNS_ROWS,
                      colWidths=[70, 60, 35, 65, 30, 45])]),
     [HEMI_MIDDLE], False),
    ("coordinates with one empty cell, borderless",
     _make_pdf([Table(EMPTY_CELL, colWidths=[90, 140, 50])]),
     [EMPTY_CELL], False),
    ("coordinates in a four-column table, borderless",
     _make_pdf([Table(FOUR_COL, colWidths=[70, 60, 130, 60])]),
     [FOUR_COL], False),
    ("coordinates under booktabs rules",
     _make_pdf([Table(EMPTY_CELL[:4], colWidths=[110, 140, 60],
                      style=BOOKTABS)]),
     [EMPTY_CELL[:4]], False),
    ("guard: plain table unchanged",
     _make_pdf([Table(PLAIN, colWidths=[120, 60, 80])]),
     [PLAIN], True),
    ("guard: ruled coordinates unchanged",
     _make_pdf([Table(EMPTY_CELL[:4], colWidths=[110, 140, 60],
                      style=GRID)]),
     [EMPTY_CELL[:4]], True),
    ("guard: labelled latitude and longitude stay split",
     _make_pdf([Table(LABELLED, colWidths=[110, 80, 90])]),
     [LABELLED], True),
    # The old behaviour loses this table entirely; a plain
    # pair of whole numbers must not be rescued as a position.
    ("guard: plain number pair keeps old behaviour",
     _make_pdf([Table(NUMBER_PAIR, colWidths=[110, 60, 70])]),
     [], True),
    ("guard: out-of-range latitude keeps old behaviour",
     _make_pdf([Table(OUT_OF_RANGE, colWidths=[110, 60, 110])]),
     [[["Name", "Qty", "Pair", ""],
       ["Alpha", "10", "140.7128,", "-74.0060"],
       ["Beta", "3", "134.0522,", "-118.2437"],
       ["Gamma", "7", "233.8688,", "151.2093"]]],
     True),
    ("guard: clipped description column keeps old behaviour",
     _make_pdf([Table(DESCRIPTION, colWidths=[110, 60, 140])]),
     [[["Name", "Qty", "Note"],
       ["Alpha", "10", "call ba"],
       ["Beta", "3", "left m"],
       ["Gamma", "7", "wrong"]]],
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
    print(f"coordinates slice: mean cell F1 "
          f"{sum(f1s) / len(f1s):.4f} over {len(f1s)} documents, "
          f"{exact_total}/{table_total} tables exact")


if __name__ == "__main__":
    main()
