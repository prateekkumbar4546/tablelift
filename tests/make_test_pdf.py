"""Generate test PDFs: one 2-page text-based PDF with tables, one blank
(image-only style) PDF to exercise the scanned-PDF detector, and one
raster-table PDF (zero extractable text) for the AI extraction path.

Run from the project root:
    .venv/bin/python tests/make_test_pdf.py
"""
import os

from reportlab.lib.pagesizes import LETTER
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, PageBreak, Paragraph
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

OUT = os.path.join(os.path.dirname(__file__), "fixtures")
os.makedirs(OUT, exist_ok=True)

styles = getSampleStyleSheet()
tbl_style = TableStyle([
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

doc = SimpleDocTemplate(os.path.join(OUT, "invoice.pdf"), pagesize=LETTER)
doc.build([
    Paragraph("ACME Corp, Invoice #1042", styles["Heading1"]),
    Table(invoice, style=tbl_style),
    PageBreak(),
    Paragraph("September expenses", styles["Heading1"]),
    Table(expenses, style=tbl_style),
])
print("wrote tests/fixtures/invoice.pdf (2 pages, 2 tables)")

# Blank page with only a drawn rectangle: no extractable text -> scanned detector.
from reportlab.pdfgen import canvas  # noqa: E402

path = os.path.join(OUT, "blank.pdf")
c = canvas.Canvas(path, pagesize=LETTER)
c.setFillColor(colors.lightgrey)
c.rect(100, 100, 400, 600, fill=1, stroke=0)
c.showPage()
c.save()
print("wrote tests/fixtures/blank.pdf (no text -> should trigger scanned-PDF message)")

# Scanned-style PDF: a table rendered as a RASTER IMAGE embedded in the page,
# so there is zero extractable text: like a real scanned document.
from io import BytesIO  # noqa: E402

from PIL import Image, ImageDraw  # noqa: E402
from reportlab.platypus import Image as RLImage  # noqa: E402

W, H = 900, 420
img = Image.new("RGB", (W, H), "white")
d = ImageDraw.Draw(img)
rows = [
    ["Item", "Qty", "Unit Price", "Total"],
    ["Gadget X", "4", "$9.99", "$39.96"],
    ["Gadget Y", "2", "$24.50", "$49.00"],
]
col_w = [300, 150, 200, 250]
row_h = 70
for r, row in enumerate(rows):
    x = 0
    for ci, cell in enumerate(row):
        d.rectangle([x, r * row_h, x + col_w[ci], (r + 1) * row_h], outline="black")
        d.text((x + 10, r * row_h + 24), cell, fill="black")
        x += col_w[ci]

buf = BytesIO()
img.save(buf, format="PNG")
buf.seek(0)

doc2 = SimpleDocTemplate(os.path.join(OUT, "scanned_table.pdf"), pagesize=LETTER)
# NOTE: no text paragraph: a real scanned page has zero extractable text.
doc2.build([RLImage(buf, width=450, height=210)])
print("wrote tests/fixtures/scanned_table.pdf (raster table, no text -> AI path fixture)")
