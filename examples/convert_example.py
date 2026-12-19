"""Convert the sample PDF to XLSX and CSV and print the CSV.

Run from the repo root (after the README quickstart):

    .venv/bin/python examples/make_sample_pdf.py   # if sample_invoice.pdf is missing
    .venv/bin/python examples/convert_example.py

Writes examples/output/sample_invoice.xlsx and .csv.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)  # so `src` imports work from a plain clone

try:
    from src.converter import convert_pdf
except ImportError:  # installed as a package instead of cloned
    from tablelift.converter import convert_pdf

sample = os.path.join(HERE, "sample_invoice.pdf")
if not os.path.exists(sample):
    sys.exit("sample_invoice.pdf missing, run examples/make_sample_pdf.py first")

pdf_bytes = open(sample, "rb").read()
out_dir = os.path.join(HERE, "output")
os.makedirs(out_dir, exist_ok=True)

for fmt in ("xlsx", "csv"):
    data, ext, n_pages, n_tables = convert_pdf(pdf_bytes, max_pages=10, output_format=fmt)
    path = os.path.join(out_dir, f"sample_invoice.{ext}")
    with open(path, "wb") as fh:
        fh.write(data)
    print(f"wrote {path} ({n_pages} pages, {n_tables} tables)")
    if fmt == "csv":
        print("\n--- sample_invoice.csv ---")
        print(data.decode("utf-8"))
