"""Command-line interface: convert a PDF locally, or serve the web app.

    tablelift convert invoice.pdf                 # -> invoice.xlsx
    tablelift convert invoice.pdf -o out.csv
    tablelift serve --port 8000

Local conversion uses the deterministic text path only; scanned PDFs need
the web service with a configured vision endpoint (see README).
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .converter import (
    ABSOLUTE_MAX_PAGES,
    InvalidPDFError,
    PageLimitError,
    ScannedPDFError,
    convert_pdf,
)

__version__ = "0.1.0"
OUTPUT_FORMATS = ("xlsx", "csv", "json")


def _convert(args: argparse.Namespace) -> int:
    src = Path(args.input)
    if not src.is_file():
        print(f"error: no such file: {src}", file=sys.stderr)
        return 2
    suffix = Path(args.output).suffix if args.output else ""
    inferred = suffix[1:].lower()
    if inferred and inferred not in OUTPUT_FORMATS:
        print(f"error: unsupported output extension {suffix} (choose from {', '.join(OUTPUT_FORMATS)})",
              file=sys.stderr)
        return 2
    if args.format and inferred and args.format != inferred:
        print(f"error: --format {args.format} conflicts with output extension {suffix}", file=sys.stderr)
        return 2
    fmt = args.format or inferred or "xlsx"
    out = Path(args.output) if args.output else src.with_suffix(f".{fmt}")
    try:
        data, ext, n_pages, n_tables = convert_pdf(
            src.read_bytes(), max_pages=args.max_pages, output_format=fmt
        )
    except (InvalidPDFError, PageLimitError, ScannedPDFError, ValueError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    out.write_bytes(data)
    print(f"wrote {out} ({n_pages} page(s), {n_tables} table(s), format={ext})")
    return 0


def _serve(args: argparse.Namespace) -> int:
    import uvicorn

    # Import here so `convert` stays fast and dependency-light.
    from .main import app

    uvicorn.run(app, host=args.host, port=args.port)
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="tablelift",
        description="Convert PDF tables to Excel, CSV, or JSON.",
    )
    parser.add_argument("--version", action="version", version=f"tablelift {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p_convert = sub.add_parser("convert", help="convert one PDF file")
    p_convert.add_argument("input", help="path to a text-based PDF")
    p_convert.add_argument("-f", "--format", choices=OUTPUT_FORMATS,
                           help="output format (inferred from -o if present, otherwise xlsx)")
    p_convert.add_argument("-o", "--output", help="output path (default: input name with new extension)")
    p_convert.add_argument("--max-pages", type=int, default=ABSOLUTE_MAX_PAGES,
                           help=f"reject PDFs over this many pages (default: {ABSOLUTE_MAX_PAGES})")
    p_convert.set_defaults(func=_convert)

    p_serve = sub.add_parser("serve", help="run the web service")
    p_serve.add_argument("--host", default="127.0.0.1")
    p_serve.add_argument("--port", type=int, default=8000)
    p_serve.set_defaults(func=_serve)

    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
