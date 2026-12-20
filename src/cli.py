"""Command-line interface: convert PDFs locally, or serve the web app.

    tablelift convert invoice.pdf                 # -> invoice.xlsx
    tablelift convert invoice.pdf -o out.csv
    tablelift convert a.pdf b.pdf -f csv --out-dir converted/
    tablelift convert invoices/ -f xlsx --out-dir converted/
    tablelift serve --port 8000

Batch runs convert every input, report each failure, and exit non-zero
if any file failed, without aborting the rest. A directory input means
the PDF files directly inside it (not recursive), in name order.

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


def _expand_inputs(inputs: list[str]) -> tuple[list[Path], list[str]]:
    """Expand directory inputs to their PDFs. Returns (files, errors)."""
    files: list[Path] = []
    errors: list[str] = []
    for raw in inputs:
        path = Path(raw)
        if path.is_dir():
            pdfs = sorted(
                (p for p in path.iterdir()
                 if p.is_file() and p.suffix.lower() == ".pdf"),
                key=lambda p: p.name.lower(),
            )
            if pdfs:
                files.extend(pdfs)
            else:
                errors.append(f"no PDF files in directory: {path}")
        elif path.is_file():
            files.append(path)
        else:
            errors.append(f"no such file: {path}")
    return files, errors


def _convert_one(src: Path, out: Path, fmt: str, max_pages: int) -> None:
    data, ext, n_pages, n_tables = convert_pdf(
        src.read_bytes(), max_pages=max_pages, output_format=fmt
    )
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    print(f"wrote {out} ({n_pages} page(s), {n_tables} table(s), format={ext})")


def _convert(args: argparse.Namespace) -> int:
    if args.output and args.out_dir:
        print("error: use either --output or --out-dir, not both", file=sys.stderr)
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

    files, errors = _expand_inputs(args.input)
    if not files and len(args.input) == 1 and not Path(args.input[0]).is_dir():
        # Preserve the single-file behaviour: a missing input is a usage error.
        for message in errors:
            print(f"error: {message}", file=sys.stderr)
        return 2
    if args.output and len(files) != 1:
        print("error: --output names a single file, so it needs exactly one "
              "input PDF; use --out-dir for a batch", file=sys.stderr)
        return 2
    out_dir = Path(args.out_dir) if args.out_dir else None
    planned: list[tuple[Path, Path]] = []
    seen: dict[Path, Path] = {}
    for src in files:
        if args.output:
            out = Path(args.output)
        elif out_dir is not None:
            out = out_dir / f"{src.stem}.{fmt}"
        else:
            out = src.with_suffix(f".{fmt}")
        key = out.resolve()
        if key in seen:
            errors.append(
                f"{src}: output {out} would overwrite the result for "
                f"{seen[key]}; rename one input or convert them separately")
            continue
        seen[key] = src
        planned.append((src, out))

    failures = len(errors)
    for message in errors:
        print(f"error: {message}", file=sys.stderr)
    converted = 0
    for src, out in planned:
        try:
            _convert_one(src, out, fmt, args.max_pages)
            converted += 1
        except (InvalidPDFError, PageLimitError, ScannedPDFError, ValueError,
                OSError) as exc:
            failures += 1
            print(f"error: {src}: {exc}", file=sys.stderr)
    if converted + failures > 1:
        print(f"converted {converted} of {converted + failures} file(s)")
    return 1 if failures else 0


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

    p_convert = sub.add_parser(
        "convert", help="convert one or more PDFs (files and/or directories)")
    p_convert.add_argument(
        "input", nargs="+",
        help="path(s) to text-based PDFs, or directories holding PDFs")
    p_convert.add_argument("-f", "--format", choices=OUTPUT_FORMATS,
                           help="output format (inferred from -o if present, otherwise xlsx)")
    p_convert.add_argument("-o", "--output",
                           help="output path for a single input (default: input name with new extension)")
    p_convert.add_argument("--out-dir",
                           help="write one output per input into this directory (created if missing)")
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
