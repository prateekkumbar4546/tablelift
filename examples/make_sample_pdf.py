"""Generate examples/sample_invoice.pdf, a small 2-page text-based PDF.

Needs reportlab (already in requirements.txt, or `pip install tablelift[examples]`
once published). Run from the repo root:

    .venv/bin/python examples/make_sample_pdf.py
"""
import os

from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Table, TableStyle

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_invoice.pdf")

styles = getSampleStyleSheet()
style = TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563eb")),
    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
    ("FONTSIZE", (0, 0), (-1, -1), 9),
])

invoice = [
    ["Item", "Qty", "Unit Price", "Total"],
    ["Widget A", "10", "$4.50", "$45.00"],
    ["Widget B", "3", "$12.99", "$38.97"],
    ["Service fee", "1", "$25.00", "$25.00"],
]
expenses = [
    ["Date", "Category", "Amount"],
    ["2026-09-01", "Travel", "$210.40"],
    ["2026-09-15", "Software", "$49.00"],
    ["2026-09-28", "Meals", "$86.15"],
]

doc = SimpleDocTemplate(OUT, pagesize=LETTER)
doc.build([
    Paragraph("ACME Corp, Invoice #1042", styles["Heading1"]),
    Table(invoice, style=style),
    PageBreak(),
    Paragraph("September expenses", styles["Heading1"]),
    Table(expenses, style=style),
])
print(f"wrote {OUT} (2 pages, 2 tables)")
