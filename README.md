# TableLift: PDF tables to clean Excel

Invoices, statements, and reports arrive as PDFs; the numbers you actually
need are locked in tables you end up retyping or copy-pasting into a
spreadsheet, where columns collapse and totals drift. TableLift extracts
those tables and gives you a clean `.xlsx` (one sheet per page, headers
highlighted, columns auto-sized), or CSV, TSV, or JSON if you prefer.

It runs three ways from the same conversion core:

- **CLI**: convert a file locally, no server, no account.
- **Web service**: FastAPI app with an upload form, per-account daily
  quotas, and Stripe billing for a Pro tier.
- **ChatGPT plugin (MCP)**: the same conversion exposed as a
  `pdf_to_excel` tool.

Text-based PDFs take a free, deterministic extraction path. Scanned /
image-only PDFs can go through an optional vision-model path when one is
configured; otherwise they are rejected with a clear message instead of a
silent bad result.

**Status:** v0.2.0, working locally, 246/246 end-to-end checks passing.
Not yet deployed, there is no hosted demo yet, it is not on PyPI yet
(packaging is ready; see below), and `plugin/mcp.json` still points at a
placeholder domain until the backend has a public HTTPS URL.

## 30-second quickstart

```bash
git clone https://github.com/prateekkumbar4546/tablelift.git
cd tablelift
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt

# One-command demo: generates a sample invoice PDF, converts it to
# CSV and XLSX in tablelift-demo/, and prints the extracted CSV:
.venv/bin/python -m src.cli demo

# Or convert the bundled sample (2 pages, 2 tables) to CSV and XLSX:
.venv/bin/python examples/convert_example.py

# Or convert any text-based PDF with the CLI:
.venv/bin/python -m src.cli convert examples/sample_invoice.pdf -f xlsx
```

Installing the package from a clone also works and puts a `tablelift`
command on your PATH:

```bash
.venv/bin/pip install .
.venv/bin/tablelift convert examples/sample_invoice.pdf -f csv
.venv/bin/tablelift convert examples/sample_invoice.pdf -o invoice.csv
.venv/bin/tablelift serve --port 8000   # web UI at http://localhost:8000
```

The CLI infers the format from the output extension (`.xlsx`, `.csv`,
`.tsv`, or `.json`, case-insensitive). Without an extension it uses `-f` or defaults
to XLSX. An unsupported extension or a mismatch such as `-f json -o invoice.csv`
stops the command before it writes the file.

Batch conversion takes several inputs at once, files and/or directories
(the PDFs directly inside a directory, not recursive), and writes one
output per input:

```bash
.venv/bin/tablelift convert invoice1.pdf invoice2.pdf -f csv --out-dir converted/
.venv/bin/tablelift convert invoices/ -f xlsx --out-dir converted/
```

Every file is attempted: a scanned or invalid PDF is reported by name
and the rest still convert. The exit code is non-zero if any file
failed, and a batch never overwrites one output with another input of
the same name. `-o` stays single-file only; use `--out-dir` for batches.

### Windows PowerShell

With Git and Python installed, open PowerShell in the folder where you keep projects.

```powershell
git clone https://github.com/prateekkumbar4546/tablelift.git
cd tablelift
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m src.cli demo
```

Look in `tablelift-demo\` for the sample PDF and its CSV and XLSX exports.
If PowerShell blocks activation, skip the activation line and use
`.\.venv\Scripts\python.exe` in place of `python` for both remaining commands.

## Example output

Real output from `examples/convert_example.py` on the bundled
`examples/sample_invoice.pdf` (regenerate it any time with
`examples/make_sample_pdf.py`):

```csv
# Page 1: Table 1
Item,Qty,Unit Price,Total
Widget A,10,$4.50,$45.00
Widget B,3,$12.99,$38.97
Service fee,1,$25.00,$25.00

# Page 2: Table 1
Date,Category,Amount
2026-09-01,Travel,$210.40
2026-09-15,Software,$49.00
2026-09-28,Meals,$86.15
```

The XLSX output has one sheet per page (`Page 1`, `Page 2`), the first row
of each table styled as a header, and column widths fitted to content.
Data cells that are unambiguously numbers, currency amounts, percentages,
dates, clock times, or measurements are written as typed Excel values with
matching display formats, so a Total column can be summed and an Amount
column sorted without cleanup: `10`, `$45.00`, `12.5%`, `2026-09-01`, and
`12.5 kg` arrive as a number, a currency amount, a percentage, a date, and
a measurement, not as text. CSV, TSV, and JSON keep
the extracted strings verbatim. Pages without tables fall back to their
text, one line per row, so nothing is silently dropped.

## Features

- **Formats:** XLSX (sheet per page), CSV and TSV (all tables, with
  page/table markers), JSON (pages, tables, and text lines). TSV is
  the same layout tab-delimited, so amounts containing commas need
  no quoting; cells holding a tab, quote, or newline are quoted.
- **Typed Excel cells:** quantities, currency amounts (including
  accounting negatives such as `($45.00)` and code amounts such as
  `USD 45.00`, `45.00 EUR`, and `Rs. 45.00`, with the code kept in
  the display format), amounts carrying a footnote marker (the
  marker kept in the display format), percentages, unambiguous
  dates, unambiguous clock times (`9:30 AM`, `14:45`), and
  measurements with a known unit (`12.5 kg`, `500 ml`, `72 °F`,
  `1,200 kWh`, with the unit kept in the display format) become
  real Excel values with display formats that match the source
  text. Ambiguous values stay text on purpose: codes with leading
  zeros, long identifier-like digit strings, slash dates that could
  be month-first or day-first, a bare time whose half of the
  day is unstated (`9:30`), an unknown unit (`12 blargs`), and a
  bare letter that could be a grade, a size, or a million
  (`10 m`, `72 F`). Extracted cells that look like spreadsheet
  formulas are written as inert text in XLSX and quoted in CSV and TSV,
  never as
  live formulas.
- **Borderless tables:** pages with no ruling lines fall back to a
  text-position strategy that infers columns from word alignment, with
  a shape check and a geometry check so prose pages, including
  number-heavy prose, stay plain text instead of being sliced into
  fake columns: a candidate whose inferred column boundaries cut
  through words on most lines is running text, not a table. A
  borderless table sharing a page with a ruled table is extracted
  too, stacked above or below it or beside it at the same height:
  the bands and side strips outside the ruled tables are checked
  with the same gates and merged back in reading order, instead of
  the borderless table being silently dropped. Two borderless
  tables side by side are split at a wide empty gutter between
  them; with a narrow gutter they still merge into one wide table.
  Two or more borderless tables stacked on one page are split at a
  wide empty band between them, and each band must pass the same
  gates with no inferred boundary cutting through a word, so
  stacked prose paragraphs stay prose. A borderless table embedded
  in prose, with paragraphs above or below it, is extracted the
  same way: when reading the page whole fails the gates or slices
  through words on more than one line, the table band is kept and
  the prose band is left as text, instead of the table being lost
  or the prose arriving as fake rows. A borderless table beside a
  column of prose, the two-column report page, is extracted the
  same way: the table side of a wide empty gutter is kept on its
  own instead of the prose merging in as a column of sentence
  fragments or the table being lost, while a single table whose
  description column sits across a wide gap from its numeric
  columns stays one table. A long cell that wraps onto a second
  line inside a borderless table is rejoined into one cell,
  whether the row is top, bottom, or middle aligned, instead of
  arriving as two rows with half the description on each, while
  section header rows stay rows of their own. See the benchmark
  notes below.
- **Rotated pages:** a page whose text runs sideways or upside
  down, a landscape table page inside a portrait report, a page
  turned by a rotation tool, or a table drawn rotated with no
  rotation flag, is turned upright before extraction instead of
  coming back as fragments and reversed strings. Pages that
  already read correctly are left untouched. See the benchmark
  notes below.
- **Shaded rows:** a table styled with alternating row shading
  and no ruling lines is read as a table with its columns and
  header intact, instead of one column of whole lines. The
  shading rectangles look like ruling lines to a line-based
  reader, horizontal edges with no verticals, so the region is
  re-read by word position under the same gates as a borderless
  table, and a genuine one-column list, ruled or shaded, stays
  one column. See the benchmark notes below.
- **Wrapped headers:** a borderless table whose header cells
  wrap onto a second line keeps one header row, instead of the
  continuation line arriving as a fake data row and a header
  word running past the edge the data columns suggest being
  clipped mid-word. The header lines are rejoined only when
  they sit at the tight leading wrapped lines inside one cell
  are set at, hold no digits, and sit over data rows that
  mostly do, so a section header row and a group header with
  year labels keep their rows. See the benchmark notes below.
- **Currency-code amounts:** an amount written as two tokens,
  `USD 45.00` or `45.00 USD`, or with the symbol in a narrow
  column of its own, stays one cell under its header instead of
  splitting into a code column and an amount column, and a final
  amount column wider than its header is rebuilt whole instead
  of the table being rejected for the words past the inferred
  edge. A currency column with its own header stays a column of
  its own. See the benchmark notes below.
- **Footnote markers:** a small raised marker on a header, a
  row label, or an amount stays on its cell as a superscript
  character, instead of arriving as a fake row above its host
  row in a borderless table or a stray first line inside the
  cell in a ruled one, and a two-digit marker is not clipped
  to one digit by the inferred table edge. An amount or
  percentage carrying a marker still types as a number in the
  workbook, with the marker in the display format; a plain
  integer with a marker stays text, because an exponent and a
  count with a note look alike. See the benchmark notes below.
- **Final-column dates:** a spelled-out date such as
  `12 Jan 2026` or `Jan 12, 2026` closing each row under a
  short `Date` header stays whole, instead of the year running
  past the inferred table edge and the whole table being
  rejected, and the same holds for a percentage written with a
  space (`12.5 %`) and a spaced negative (`- 1,234.56`). The
  column is rebuilt only when every rebuilt cell types as a
  number, amount, percentage, or date, so a clipped
  description column and a month and year with no day keep
  the old behaviour. See the benchmark notes below.
- **Ranges:** a range such as `10 - 15 %`, `$100 - $200`, or
  `Jan 12, 2026 - Jan 20, 2026` stays one cell, instead of
  the second endpoint running past the inferred table edge
  and the whole table being rejected, or the gap around the
  separator splitting the range into two or three columns
  under one header and empty ones beside it. Both endpoints
  must be typed values of the same kind, dates with dates
  and values with values, so a dash inside a description is
  never read as a range, and a range stays text in the
  workbook because it is two values, not one number. See
  the benchmark notes below.
- **Plus-minus values:** a value with a tolerance such as
  `100 ± 5`, `10.5 ± 0.3`, `10 ± 2 %`, or `100 +/- 5` stays
  one cell, instead of the aligned gaps around the separator
  splitting it into two, three, or four columns under one
  header and empty ones beside it, and a tolerance on its
  own (`± 5 %`) closing a row under a short header comes
  back whole. Both values must type as numbers, amounts, or
  percentages, so a tolerance in words is never read as a
  value, a labelled mean and error pair stays two columns,
  and the cell stays text in the workbook because it is two
  values, not one number. See the benchmark notes below.
- **Clock times and time ranges:** a time such as `9:30 AM` or
  `9:30:15 AM` closing a row under a short header keeps its
  meridiem, instead of the meridiem running past the inferred
  table edge and being silently dropped, and a window such as
  `9:30 AM - 11:00 AM` or `09:30 - 11:00` stays one cell instead
  of splitting into three columns under one header and empty
  ones beside it, or losing the whole table in the final column.
  A meridiem aligned in a column of its own rejoins its time,
  while a meridiem column with its own header and labelled
  start and end columns stay separate. Unambiguous times become
  real Excel times, so a start column can be sorted and
  subtracted; a bare `9:30` stays text because the half of the
  day is unstated, and a range stays text because it is two
  values, not one. See the benchmark notes below.
- **Measurements with units:** a measurement such as `12.5 kg`,
  `500 ml`, or `72 °F` closing a row under a short header keeps
  its unit, instead of the unit running past the inferred table
  edge and being clipped mid-unit (`12.5 k`) or dropped outright
  so the workbook holds a bare number, and a range or tolerance
  carrying a unit (`10 - 15 kg`, `10.5 ± 0.3 kg`) stays one cell
  instead of splitting into columns under one header and empty
  ones beside it. A unit aligned in a column of its own rejoins
  its value, while a unit column with its own header stays
  separate. Only a known unit types as a number in the workbook,
  with the unit in the display format so a column mixing
  kilograms and pounds is visibly mixed; an unknown unit and a
  bare letter that could be a grade or a million stay text. See
  the benchmark notes below.
- **Dimensions:** a size such as `10 x 20 cm`, `1920 x 1080`,
  `8.5 x 11 in`, or `10 x 20 x 30 cm` closing a row under a
  short header stays one cell, instead of the second side
  running past the inferred table edge and arriving clipped
  (`10 x`, `8 x 1`), or the separator and sides splitting into
  columns of their own under empty headers. A side may carry
  the unit, a mixed fraction (`8 1/2 x 11 in`), or a foot or
  inch mark, and a size aligned token by token rejoins into
  one cell, while labelled width and depth columns stay
  separate and a word size (`small x large`) is never read as
  a dimension. The cell stays text in the workbook because it
  is two or three values, not one number. See the benchmark
  notes below.
- **Phone numbers:** a number such as `(415) 555-0132`,
  `415 555 0132`, `+44 20 7946 0958`, or
  `415-555-0132 ext. 123` closing a row under a short
  header stays one cell, instead of the extra groups
  running past the inferred table edge and arriving
  clipped, split into columns of their own under empty
  headers, or losing the whole table. A number aligned
  group by group rejoins into one cell, while labelled
  area and number columns stay separate, and an
  incomplete number or a grouped reference is never read
  as a phone number. The cell stays text in the workbook
  because it is an identifier, not a quantity. See the
  benchmark notes below.
- **Coordinates:** a latitude and longitude pair such as
  `40.7128, -74.0060`, `40.7128 N, 74.0060 W`, or
  `40° 42' 46" N, 74° 0' 22" W` closing a row under a
  short header stays one cell, instead of the second half
  running past the inferred table edge and arriving
  clipped, split into columns of its own under empty
  headers, or losing the hemisphere letter. A pair
  aligned token by token rejoins into one cell, while
  labelled latitude and longitude columns stay separate,
  and a plain pair of whole numbers or an out-of-range
  latitude is never read as a position. The cell stays
  text in the workbook because it is two values, not one
  number. See the benchmark notes below.
- **Multi-page tables:** a table that flows onto the next page
  with its header row repeated there is stitched back into one
  table under the first header, instead of arriving as separate
  tables with a header row in the middle of the data. The stitch
  only happens when the header repeats exactly, the earlier part
  runs to the foot of its page, and the continuation starts at
  the head of the next page in the same columns with no new
  caption above it, so separate tables that merely share a
  header stay separate. A page that held only a continuation
  points at the sheet with the full table. See the benchmark
  notes below.
- **Honest failure:** scanned, corrupt, oversized, and over-page-limit
  PDFs get specific errors, never a silently empty workbook.
- **Optional AI extraction** for scanned PDFs via any OpenAI-compatible
  vision endpoint, with per-account monthly page allowances and optional
  metered overage (details below).
- **Quotas + billing:** free/Pro tiers enforced identically by the API and
  the MCP tool; failed conversions never burn quota. Stripe Checkout and
  webhooks provision/revoke Pro.
- **Guardrails:** upload size caps, per-IP rate limiting, security
  headers, request IDs, HMAC-signed account tokens for production mode.
- **Deployable:** Dockerfile, Render (`render.yaml`), Fly.io (`fly.toml`),
  and Procfile configs included; see [DEPLOYMENT.md](DEPLOYMENT.md).

## Benchmark

Measured on a fixed set of 64 synthetic PDFs with known ground truth:
8 documents each for clean ruled, borderless, multi-page, merged
cells, currency formats, wrapped text, scanned image-only, and a fake
PII tier. The score is cell-level F1 (a predicted cell counts when its
text matches a ground-truth cell). Synthetic documents are a starting
point, not a claim about real-world files: ruled tiers saturate for
line-based extraction, which is itself part of the result.

| Extractor | Cell F1 (all 64) | Borderless tier | Scanned tier |
|---|---:|---:|---:|
| TableLift v0.1.0 (ruled lines only) | 0.905 | 0.000 | 0.000 |
| TableLift v0.2.0 (text fallback) | 0.953 | 0.971 | 0.000 |
| PyMuPDF `find_tables` baseline | 0.905 | 0.000 | 0.000 |
| Naive text split on whitespace | 0.676 | 0.749 | 0.000 |

Before the fallback, a borderless page produced no table at all
(F1 0.000). With it, the borderless tier scores 0.971 and no other
tier moved: clean, currency, merged, wrapped, and PII stayed at
1.000, multi-page at 0.989. Scanned image-only documents still score
0.000 on the deterministic path and raise the scanned-PDF error, so
they route to the optional vision path instead of returning invented
cells. The remaining borderless misses are split or merged cells in
wide text columns; check extracted cells before trusting totals.

A separate synthetic stress slice (8 documents per tier, fictional
data, same cell F1) found a worse failure the 64 above cannot see:
on a page mixing one ruled table with one borderless table, the
fallback never ran, so the borderless table was lost with no marker
in the output (mean F1 0.7725, one of two tables returned on all 8
documents). The band check described above fixes the stacked layout:
both tables now return on all 8 mixed documents at mean F1 0.9881,
and re-running the 64-document set after the change gives the same
micro F1 0.9529 with the same 2,872 correct cells, so no tier there
moved. Synthetic slices locate failure modes; they do not estimate
accuracy on real documents.

A side-by-side slice (`benchmarks/side_by_side.py`, 8 synthetic
documents with two tables at the same height, plus 2 guards with
number-heavy prose beside a ruled table) measured the layout the
band check cannot see. Before the side-strip check, a borderless
table beside a ruled one was dropped and two borderless tables
merged into one: mean cell F1 0.7875, 8 of 16 tables exact. Cell F1
alone understates the merge, because every merged cell text still
matches, so the slice reports exact tables too. After the check,
all 8 documents return both tables: mean cell F1 1.0000, 16 of 16
tables exact, and both prose guards still return only the ruled
table. Re-running the 64-document set after this change again gives
micro F1 0.9529 with the same 2,872 correct cells. Known limits of
the fix: two borderless tables need an empty gutter of at least 48
points between them to split, a single table with a wider empty
column gap than that can split into two tables with its cells
preserved, and a borderless table squeezed into a strip narrower
than 48 points beside a ruled table is not checked.

A stacked slice (`benchmarks/stacked_borderless.py`, 8 synthetic
documents with two or three borderless tables one below another,
with and without captions, plus guards for stacked prose paragraphs
and a single table) measured the layout the checks above still
missed. Read as one page, the text strategy has to infer one column
grid for two unrelated tables: before the band split it returned no
table at all on 7 of the 8 documents and one merged table on the
eighth, for mean cell F1 0.1077 and 0 of 17 tables exact. After
the split, all 8 documents return every table: mean cell F1 1.0000,
17 of 17 tables exact, the prose guard still returns no table, and
re-running the side-by-side slice still gives mean cell F1 1.0000
with 16 of 16 tables exact. Known limits of the fix: stacked
tables need a gap between text lines of at least 24 points and at
least 1.45 times the median line spacing to split, so tables set
close together still merge or drop, and a single table with a
section gap that large can split into two tables with its cells
preserved.

A prose-embedded slice (`benchmarks/prose_embedded.py`, 8 synthetic
documents with a borderless table and ordinary paragraphs on the
same page, plus guards for prose-only pages, a lone table, and a
footnote line) measured the usual report page. Before the fix, a
table between paragraphs was lost entirely or kept with the prose
sliced into fake rows under it: mean cell F1 0.4361 and 0 of 10
tables exact. After it, all 8 documents return their tables clean:
mean cell F1 1.0000, 10 of 10 tables exact, every guard unchanged,
and re-running the side-by-side and stacked slices still gives mean
cell F1 1.0000 on both. Known limits of the fix: the paragraph and
the table need a line gap of at least 20 points and at least 1.3
times the median line spacing between them, so prose set tight
against a table can still merge into it or hide it, and an embedded
table needs at least three rows to be kept this way. These slices
are synthetic with fictional data; they locate failure modes and do
not estimate accuracy on real documents.

A rotated-pages slice (`benchmarks/rotated_pages.py`, 8 synthetic
documents with ruled and borderless tables on pages rotated 90,
180, and 270 degrees, a normal page followed by a rotated one, and
a table drawn rotated with no rotation flag, plus guards for a
normal page, a landscape page, and a rotation flag that compensates
for sideways-drawn content) measured a silent scramble. Both
extraction strategies read coordinates as if text ran left to
right, so a rotated page returned a table of fragments and
reversed strings: mean cell F1 0.2891 and 1 of 9 tables exact, the
one exact table being the normal page of the mixed document. A
page whose characters mostly do not run left to right is now
turned to the rotation that makes them readable before extraction,
and only the rotation flag changes, never the page content. After
the fix, all 8 documents extract clean: mean cell F1 1.0000, 9 of
9 tables exact, and every guard unchanged. Known limits of the
fix: the decision is per page by majority, so a page mixing an
upright table with a rotated one follows the majority, and a
rotated scanned page still has no text to judge by and routes to
the vision path as before.

A multi-page continuation slice
(`benchmarks/multi_page_continuation.py`, 8 synthetic documents
with ruled and borderless tables flowing over two or three pages
with the header repeated on each page, with and without a running
header and page numbers, plus guards for captioned and short
tables sharing a header, a captioned table after a full page, and
a different table after a full page) measured the fragments a
long table used to arrive as. Cell F1 understates the split,
because every fragment cell still matches: before the stitch the
slice scored mean cell F1 0.9878 with 0 of 8 tables exact, the
misses being the repeated header rows. After it, all 8 documents
return one table with the header once: mean cell F1 1.0000, 8 of
8 tables exact, every guard unchanged, and re-running the slices
above still gives mean cell F1 1.0000 on each. Known limits of
the fix: a continuation whose header is not repeated, or whose
earlier part stops short of the foot of its page, stays a
separate table, and two separate tables with the same header,
the first filling its page and the second starting at the head
of the next with no caption, would stitch into one with every
cell preserved. These slices are synthetic with fictional data;
they locate failure modes and do not estimate accuracy on real
documents.

A prose-beside-table slice (`benchmarks/prose_beside_table.py`, 8
synthetic documents with a borderless table in one column and
ordinary or number-heavy prose in the other, plus guards for a
single table with long descriptions across a wide gap, two prose
columns, two borderless tables side by side, and a lone table)
measured the two-column layout the checks above still missed. Read
as one page, the prose merged in as a column of sentence fragments
beside the real cells, or the page failed the gates and the table
was lost: mean cell F1 0.5617 and 0 of 8 tables exact. The table
side of the gutter is now kept on its own under the same strict
gates as the embedded band, and it also wins over a clean
whole-page reading that spans the gutter when the other side reads
as wrapped prose, which is the merge no boundary cut reveals:
after the fix, all 8 documents return their table clean, mean
cell F1 1.0000, 8 of 8 tables exact, every guard unchanged, and
re-running the slices above still gives mean cell F1 1.0000 on
each. Known limits of the fix: the columns need an empty gutter
of at least 48 points between them and the table needs at least
three rows to be kept this way, a prose column whose lines mostly
start with a capital letter can still merge into the table when
the whole-page reading is otherwise clean, and a single table
whose description column is lowercase multi-word phrases across a
wide gap from its numeric columns can lose that column from the
table, though its text stays in the page text. These slices are
synthetic with fictional data; they locate failure modes and do
not estimate accuracy on real documents.

A wrapped-cells slice (`benchmarks/wrapped_cells.py`, 8 synthetic
documents with a description cell wrapping onto a second or third
line inside a borderless table, in the first or a middle column,
top, bottom, and middle aligned, plus guards for section header
rows, a caption, sparse empty cells, long unwrapped descriptions,
a ruled wrapped table, and a prose page) measured the row split
the checks above still missed. With no grid to say where the row
ends, each visual line arrived as its own row, half the
description on a row of its own, and a middle-aligned row lost
the table entirely: mean cell F1 0.7606 and 0 of 8 tables exact.
Lone-cell rows are now rejoined to the data row they belong to
when the row shape and the case of the text agree that one is a
continuation of the other, so section headers and captions stay
where they are: after the fix, all 8 documents return their table
clean, mean cell F1 1.0000, 8 of 8 tables exact, every guard
unchanged, and re-running the slices above still gives mean cell
F1 1.0000 on each. Known limits of the fix: a wrapped cell whose
continuation line starts with a capital letter or a digit, and
two cells wrapping in the same row, still arrive split with every
word preserved, and a wrapped cell in the final column can still
be cut short by the inferred column boundary. These slices are
synthetic with fictional data; they locate failure modes and do
not estimate accuracy on real documents.

A shaded-rows slice (`benchmarks/shaded_rows.py`, 8 synthetic
documents with alternating row shading and no ruling lines,
shading from the header or the body, under a caption, with
right-aligned numbers, four columns, a totals row, two shaded
tables stacked, and a shaded table above a borderless one, plus
guards for one-column ruled and shaded lists, a ruled grid,
booktabs rules, a shaded header alone, a fully shaded table,
and a prose page) measured a silent collapse. Row shading is
drawn as one filled rectangle per row, and the line-based
strategy reads the rectangle edges as ruling lines: rows form,
columns do not, so the table arrived as a single column of
whole lines and an unshaded header was lost entirely, mean
cell F1 0.0708 and 1 of 10 tables exact, the one exact table
being the borderless neighbour. A single-column ruled table is
now re-read by word position and only replaced when that
reading passes the borderless gates, covers at least as many
rows, and does not reach into a neighbouring ruled table, with
the rectangle stack anchoring which row is the header so a
caption above stays out: after the fix, all 8 documents return
their tables clean, mean cell F1 1.0000, 10 of 10 tables exact,
every guard unchanged, and re-running the slices above still
gives mean cell F1 1.0000 on each. Known limits of the fix: a
shaded table whose text reading fails the borderless gates,
for example one with mostly long sentence cells, keeps the
single-column reading with every word preserved. These slices
are synthetic with fictional data; they locate failure modes
and do not estimate accuracy on real documents.

A wrapped-headers slice (`benchmarks/wrapped_headers.py`, 8
synthetic documents with one or every header cell wrapping
onto a second line, borderless, booktabs, and shaded-header
styles, explicit two-line breaks, four columns, a single-line
header clipped by narrow data, and wrapped headers under a
caption, plus guards for a plain header, a section header row,
a group header with year labels, an all-text table, a ruled
wrapped header, a wrapped description cell, and a prose page)
measured the header split the checks above still missed. Read
by word position, each visual line is a row, so the second
header line arrived as a fake data row and a header word past
the inferred table edge was clipped mid-word with the rest
lost: mean cell F1 0.7753 and 0 of 8 tables exact. Header
lines at tight leading over mostly numeric data rows are now
rebuilt from the page words, each assigned to the column its
centre falls in, so clipped words come back whole: after the
fix, all 8 documents return their tables clean, mean cell F1
1.0000, 8 of 8 tables exact, every guard unchanged,
re-running the slices above still gives mean cell F1 1.0000
on each, and re-running the 64-document set gives the same
2,872 correct cells as before the change. Known limits of
the fix: a header set at loose leading, a header holding
digits such as year labels, and a wrapped header over
all-text data rows stay split with every word preserved.
These slices are synthetic with fictional data; they locate
failure modes and do not estimate accuracy on real documents.

A currency-code amounts slice
(`benchmarks/currency_code_amounts.py`, 9 synthetic documents
with amounts written as `USD 45.00`, `45.00 USD`, and
`Rs. 45.00`, negative and accounting forms, two money columns,
booktabs rules, and the symbol in a narrow column of its own,
borderless and ruled, plus guards for a currency column with
its own header, plain symbol amounts, a ruled code table, and
a prose page) measured the two-token amount the checks above
still missed. Read by word position, the gap between code and
amount reads as a column boundary, so the pair split under a
half-empty header, and when the header was narrower than the
amount the inferred table edge cut the amount word and the
geometry gate rejected the whole table, or kept a cell clipped
mid-number: mean cell F1 0.2941 and 0 of 9 tables exact, with
five of the nine documents returning no table at all. Split
code and amount columns are now rejoined when one header cell
of the pair is empty and every data row is a currency amount,
a clipped final currency column is rebuilt from the page
words when at least two data lines carry a word past the edge
and every rebuilt cell types as an amount, and code amounts
type as numbers in the workbook with the code in the display
format, so the column can be summed: after the fix, all 9
documents return their tables clean, mean cell F1 1.0000, 9
of 9 tables exact, every guard unchanged, and re-running the
slices above still gives mean cell F1 1.0000 on each. Known
limits of the fix: an unknown three-letter code and a
lowercase code are not read as currency, a headerless table
keeps a split code column, and a clipped final column that is
not a typed value keeps the old behaviour. These slices
are synthetic with fictional data; they locate failure modes
and do not estimate accuracy on real documents.

A footnote-markers slice (`benchmarks/footnote_markers.py`, 9
synthetic documents with markers on headers, row labels, and
amounts, borderless, ruled, and booktabs styles, asterisk,
dagger, and letter markers, markers on currency-code amounts,
a four-column statement, the notes printed below the table,
and an exponent, plus guards for a plain table, a
smaller-font column set on the same baseline, product codes
at full size, and prose with a citation marker) measured the
marker split the checks above still missed. A marker is set
smaller than its host text and raised above the baseline, so
it sits on its own visual line: a borderless table gained a
fake row holding only the marker, a ruled table kept it as a
stray first line inside the cell, and a two-digit marker was
clipped to one digit: mean cell F1 0.4645 and 0 of 9 tables
exact. A character that is smaller than the character it
follows, raised at both top and bottom, and hard against it
is now rewritten as the superscript character a reader sees
and moved onto the host baseline before extraction, so word
grouping and cell reading keep it with its host, and an
amount or percentage carrying a marker types as a number
with the marker in the display format: after the fix, all 9
documents return their tables clean, mean cell F1 1.0000, 9
of 9 tables exact, every guard unchanged, and re-running the
slices above still gives mean cell F1 1.0000 on each. Known
limits of the fix: a marker set at the same size as its host,
a raised q (Unicode has no superscript q), and subscripts
keep the old behaviour, and a plain integer with a marker
stays text in the workbook. These slices are synthetic with
fictional data; they locate failure modes and do not
estimate accuracy on real documents.

A final-column dates slice
(`benchmarks/final_column_dates.py`, 9 synthetic documents
with day-first, month-first, and full-month spelled-out
dates closing each row under a short header, mixed date
formats, a four-column table, booktabs rules, percentages
written with a space, spaced negative amounts, and one empty
date cell, plus guards for a plain table, a ruled date
table, dates in a middle column, slash dates, a month and
year with no day, a clipped description column, and a prose
page) measured the multi-word typed value the checks above
still missed. The inferred table edge follows the narrow
header, so the year of the date sat past that edge and the
geometry gate rejected the whole table, or kept one date
clipped mid-year when the other formats fit: mean cell F1
0.1989 and 0 of 9 tables exact, with seven of the nine
documents returning no table at all. The clipped final
column repair built for currency amounts now accepts any
typed value, a number, amount, percentage, or date, when at
least one data line carries a word past the edge, at least
two cells carry a mark of their type, and every rebuilt
cell types, so a single clipped date among mixed formats
also comes back whole: after the fix, all 9 documents
return their tables clean, mean cell F1 1.0000, 9 of 9
tables exact, every guard unchanged, and re-running the
slices above still gives mean cell F1 1.0000 on each. Known
limits of the fix: a month and year with no day, a clipped
description column, and a clipped column of plain numbers
with no mark of type keep the old behaviour, and slash
dates stay text in the workbook because the reading order
is ambiguous. These slices are synthetic with fictional
data; they locate failure modes and do not estimate
accuracy on real documents.

A ranges slice (`benchmarks/ranges.py`, 17 synthetic
documents with percent, number, money, full date, ISO date,
day and month, year-end, to, year, and negative percent
ranges in the final column, money and ISO ranges in a
middle column, one empty range cell, a four-column table,
and booktabs rules, plus guards for a plain table, a ruled
range table, a middle-column range, an unspaced range, a
labelled pair of bound columns, an unlabelled negative
column, a clipped description column, and a prose page)
measured the two-endpoint value the checks above still
missed. A range is not itself a typed value, so the clipped
final column repair rejected it and the geometry gate
rejected the whole table or kept the range cut in half,
and the aligned gap around the separator split other
ranges into two or three columns under one header: mean
cell F1 0.4200 and 0 of 17 tables exact, with seven of the
17 documents returning no table at all. The repair now
accepts two typed endpoints and a separator as the same
evidence a typed value gives, and split range columns are
rejoined when the first header is the only labelled one
and at least two rows join into a range: after the fix,
all 17 documents return their tables clean, mean cell F1
1.0000, 17 of 17 tables exact, every guard unchanged, and
re-running the slices above still gives mean cell F1
1.0000 on each. Known limits of the fix: a range whose
endpoints are not typed values, such as a word range, and a
range split under a labelled second
header keep the old behaviour, and ranges stay text in the
workbook because typing two values as one number would
invent a value the document never stated. These slices
are synthetic with fictional data; they locate failure
modes and do not estimate accuracy on real documents.

A plus-minus slice (`benchmarks/plus_minus.py`, 18 synthetic
documents with plain, decimal, percent, money, currency-code,
ascii, grouped, and empty-cell values with a tolerance in a
middle column, a four-column table, plain, percent, decimal,
and currency-code values and a tolerance on its own in the
final column, and booktabs rules, plus guards for a plain
table, a ruled table, an unspaced value, a labelled mean and
error pair, unlabelled tolerance and plain columns, a
clipped description column, and a prose page) measured the
value with a tolerance the checks above still missed. The
aligned gaps around the separator read as column boundaries,
so one cell arrived in two, three, or four columns under one
header and empty ones beside it: mean cell F1 0.6304 and 0
of 18 tables exact. Split columns are now rejoined when the
first header is the only labelled one and at least two rows
join into two typed values and a plus-minus separator, and
the clipped final column repair accepts the same evidence:
after the fix, all 18 documents return their tables clean,
mean cell F1 1.0000, 18 of 18 tables exact, every guard
unchanged, and re-running the slices above still gives mean
cell F1 1.0000 on each. Known limits of the fix: a value
in scientific notation
and a tolerance in words keep the old behaviour, an
unlabelled tolerance column written with spaces around the
sign merges into the value column with its text preserved,
and the cell stays text in the workbook because typing two
values as one number would invent a value the document
never stated. These slices are synthetic with fictional
data; they locate failure modes and do not estimate
accuracy on real documents.

A times slice (`benchmarks/times.py`, 17 synthetic
documents with meridiem, seconds, lowercase, dotted, tight,
and noon and midnight times in the final column, time ranges
in a middle column, the final column, 24-hour form, and
one-meridiem form, one empty range cell, a four-column
table, en dash and to ranges, labelled start and end
columns, a meridiem in a column of its own, and booktabs
rules, plus guards for a plain table, a ruled time table, a
meridiem column with its own header, ratio, invalid-time,
and bare-time columns, a clipped description column, and a
prose page) measured the clock time the checks above still
missed. The meridiem is a second token, so in the final
column it ran past the inferred edge and was silently
dropped, the aligned gaps around a range separator split
the window into three columns under one header, and a
24-hour range in the final column lost the whole table:
mean cell F1 0.5913 and 1 of 17 tables exact, the one exact
table being the meridiem written tight against its time.
Clock times are now typed values when the half of the day
is stated or only the 24-hour clock uses the hour, range
endpoints accept the clock shape including a meridiem
stated once, split columns rejoin when the first header is
the only labelled one, and the clipped final column repair
accepts the same evidence: after the fix, all 17 documents
return their tables clean, mean cell F1 1.0000, 17 of 17
tables exact, every guard unchanged, and re-running the
slices above still gives mean cell F1 1.0000 on each. Known
limits of the fix: a bare time with an hour from 1 to 12, a
time with fractional seconds, `24:00`, and a duration over
a day keep the old behaviour in the workbook, a range whose
second endpoint is a bare hour (`9:30 AM - 11`) is not read
as a range, and a time range stays text in the workbook
because typing two values as one time would invent a value
the document never stated. These slices are synthetic with
fictional data; they locate failure modes and do not
estimate accuracy on real documents.

A units slice (`benchmarks/units.py`, 20 synthetic
documents with kilograms, pounds, centimetres, millilitres,
mixed units, grouped weights, temperatures, negative
temperatures, a tight unit, a middle column, a unit in a
column of its own, weight ranges with the unit once and
twice, a final-column range, a tolerance with a unit, one
empty cell, a four-column table, speeds, energy use, and
booktabs rules, plus guards for a plain table, a ruled
measurement table, a unit column with its own header, an
unknown unit, a grade column, a clipped description column,
and a prose page) measured the measurement the checks above
still missed. The unit is a second token, so in the final
column it ran past the inferred edge and was clipped
mid-unit or dropped with no trace, a unit aligned in a
column of its own stayed split under an empty header, and
a range carrying both units split with a column boundary
cutting through the first unit: mean cell F1 0.7730 and 7
of 20 tables exact, and measurements stayed text in the
workbook so a weight column could not be summed. A known
unit is now a typed value with the unit in the display
format, split columns rejoin when the first header is the
only labelled one, a boundary that cuts a word is rejoined
tight only when the result types as one value, and the
clipped final column repair is attempted on every
candidate and stands on its own evidence, so a unit sitting
wholly past the edge with nothing cut through it is
recovered too: after the fix, all 20 documents return
their tables clean, mean cell F1 1.0000, 20 of 20 tables
exact, every guard unchanged, and re-running the slices
above still gives mean cell F1 1.0000 on each. Known
limits of the fix: an unknown unit, a lowercase unit that
is not printed that way (`10 mb`), a bare letter that
could be a grade, a size, or a million (`10 m`, `72 F`),
and a measurement in accounting parentheses keep the old
behaviour, and a range or tolerance carrying a unit stays
text in the workbook because it is two values, not one.
These slices are synthetic with fictional data; they
locate failure modes and do not estimate accuracy on real
documents.

A dimensions slice (`benchmarks/dimensions.py`, 17 synthetic
documents with centimetre, plain resolution, millimetre,
decimal inch, foot, multiplication-sign, three-sided,
unit-on-both-sides, grouped, mixed-fraction, foot-mark,
and pixel sizes in the final column, a middle column, each
token in a column of its own, one empty cell, a
four-column table, and booktabs rules, plus guards for a
plain table, a ruled dimension table, labelled width and
depth columns, word sizes, an unknown unit, a clipped
description column, and a prose page) measured the size
the checks above still missed. The separator and the
second side are extra tokens, so in the final column they
ran past the inferred edge and arrived clipped (`10 x`,
`8 x 1`), split into columns under empty headers, or lost
the whole table, and a size aligned token by token
arrived as five columns: mean cell F1 0.6691 and 4 of 17
tables exact. A dimension is now two or three plain
numbers or lengths joined by `x` or the multiplication
sign, with the unit written once, on every side, or not
at all, and a side may be a mixed fraction or carry a
foot or inch mark; split columns rejoin when the first
header is the only labelled one, and the clipped final
column repair rebuilds the whole size from the page words
even when it also split, so the second half alone is
never mistaken for the value: after the fix, all 17
documents return their tables clean, mean cell F1
1.0000, 17 of 17 tables exact, every guard unchanged,
and re-running the slices above still gives mean cell
F1 1.0000 on each. Known limits of the fix: a size with
an unknown unit, a word size, and a side that is not a
plain number, a length, or a proper fraction keep the
old behaviour, and the cell stays text in the workbook
because it is two or three values, not one number. These
slices are synthetic with fictional data; they locate
failure modes and do not estimate accuracy on real
documents.

A phone numbers slice (`benchmarks/phone_numbers.py`,
18 synthetic documents with parenthesised, spaced,
international, five-digit-group, two-digit-group,
extension, x-extension, local-with-extension,
hyphenated, dotted, and mixed-format numbers in the
final column, spaced and international numbers in a
middle column, each group in a column of its own, an
area code in a column of its own, one empty cell, a
four-column table, and booktabs rules, plus guards for
a plain table, a ruled phone table, labelled area and
number columns, a grouped reference, an incomplete
number, a clipped description column, and a prose
page) measured the identifier the checks above still
missed. The extra groups are extra tokens, so in the
final column they ran past the inferred edge and
arrived clipped, split into columns under empty
headers, or lost the whole table, and a number aligned
group by group arrived as three columns: mean cell F1
0.7109 and 5 of 18 tables exact. A phone number is now
a full North American number, an international number
with a plus sign and country code, or either with an
extension, and a local number counts only with an
extension; split columns rejoin when the first header
is the only labelled one, a group cut in half by a
column boundary rejoins tight, and the clipped final
column repair rebuilds the whole number from the page
words: after the fix, all 18 documents return their
tables clean, mean cell F1 1.0000, 18 of 18 tables
exact, every guard unchanged, and re-running the
slices above still gives mean cell F1 1.0000 on each.
Known limits of the fix: an incomplete number, a
grouped reference with no phone grouping, and a
national trunk form with a leading zero and no country
code keep the old behaviour, and the cell stays text
in the workbook because it is an identifier, not a
quantity. These slices are synthetic with fictional
data; they locate failure modes and do not estimate
accuracy on real documents.

A coordinates slice (`benchmarks/coordinates.py`, 17
synthetic documents with signed, two-decimal,
plus-signed, and space-separated decimal degrees,
hemisphere letters, degree marks, degrees minutes
seconds in spaced and tight forms, decimal minutes, and
mixed formats in the final column, signed and hemisphere
pairs in a middle column, each half and each token in a
column of its own, one empty cell, a four-column table,
and booktabs rules, plus guards for a plain table, a
ruled coordinate table, labelled latitude and longitude
columns, a plain pair of whole numbers, an out-of-range
latitude, a clipped description column, and a prose
page) measured the position the checks above still
missed. The second half is extra tokens, so in the
final column it ran past the inferred edge and arrived
clipped or split into columns under empty headers, the
hemisphere letter was dropped, one document lost its
table entirely, and a pair aligned token by token
arrived as four columns: mean cell F1 0.7062 and 3 of
17 tables exact. A coordinate pair is now a latitude
and a longitude in that order, as signed decimal
degrees with at least two decimal places, decimal
degrees with hemisphere letters, decimal minutes, or
degrees, minutes, and seconds, with the latitude
within 90 degrees and the longitude within 180; split
columns rejoin when the first header is the only
labelled one, and the clipped final column repair
rebuilds the whole pair from the page words: after the
fix, all 17 documents return their tables clean, mean
cell F1 1.0000, 17 of 17 tables exact, every guard
unchanged, and re-running the slices above still gives
mean cell F1 1.0000 on each. Known limits of the fix: a
plain pair of whole numbers, a one-decimal signed pair,
an out-of-range latitude, and a signed degrees-minutes-
seconds pair with no hemisphere letters keep the old
behaviour, the pair is read latitude first, and the
cell stays text in the workbook because it is two
values, not one number. These slices are synthetic with
fictional data; they locate failure modes and do not
estimate accuracy on real documents.

## Web service

```bash
cp .env.example .env   # optional for local dev; billing stays disabled until keys are set
.venv/bin/uvicorn src.main:app --reload --port 8000
```

Open http://localhost:8000 for the upload form, or convert from the
terminal:

```bash
curl -F "file=@tests/fixtures/invoice.pdf" -F "email=you@example.com" \
  "http://localhost:8000/convert?output_format=xlsx" -o out.xlsx
```

`POST /convert` takes multipart `file` + `email` (or an `X-Account-Email`
header) and `?output_format=xlsx|csv|tsv|json`.

### Tiers

|                | Free | Pro ($9/mo) |
|---|---|---|
| Pages/month | 50 | 1,000 |
| Files/day (abuse guard) | 5 | 500 |
| Max pages/file  | 10 | 200 |
| Formats | xlsx, csv, tsv, json | xlsx, csv, tsv, json |
| AI extraction (scanned PDFs) |, | 200 pages/month included |

Pricing meters pages, not files, because extraction work scales with
pages: a 2-page invoice and a 200-page report are not the same job.
File-only metering let Free reach 1,500 pages a month (5 files a day at
10 pages, for 30 days), enough that a steady freelancer never needed
Pro, and let Pro reach 3,000,000 pages a month in the worst case.
`benchmarks/pricing_pages.py` runs synthetic account archetypes against
both meters: the page allowances keep an occasional user free, put a
300-page freelancer and an 800-page bookkeeper on Pro, and cap the
worst case at 1,000 pages. That is a metering check on invented
archetypes, not a demand forecast; there is no hosted instance and no
paying user yet, so revenue is $0. Allowances are env-configurable
(`FREE_MONTHLY_PAGES`, `PRO_MONTHLY_PAGES`), a file that would exceed
the remaining allowance is refused whole, and failed conversions burn
no pages. The waitlist asks expected monthly volume in the same page
units, so launch demand can be counted against these allowances before
any price is charged.

The ChatGPT plugin is free to use within the free tier; recurring revenue
comes from the **Pro subscription ($9/mo)** billed on the website via
Stripe. OpenAI's rules prohibit showing plans, upsells, or checkout links
*inside* ChatGPT, the plugin only ever delivers the free conversion.
Users subscribe on the website, then sign in inside ChatGPT.

## AI extraction for scanned PDFs

When a PDF has no extractable text, the backend falls back to AI
extraction **iff** `AI_API_KEY` and `AI_MODEL` are set, otherwise the
scanned-PDF rejection stands. Each page is rendered to PNG (PyMuPDF) and
sent to a vision-capable model through any OpenAI-compatible
chat-completions endpoint (OpenRouter, Together, …). The model returns
strict JSON tables, which flow through the same XLSX/CSV/TSV/JSON writers as
the text path. Responses carry `X-AI-Extracted: true`; the MCP tool
returns `ai_extracted: true`. Verify extracted cells before trusting
them, vision models can misread digits.

Metering (all env-configurable, no code changes to reprice):

- Scanned pages count toward both the monthly page allowance above
  and the AI allowance below, so the AI path cannot bypass the meter.
- Included monthly AI pages: `AI_PRO_MONTHLY_PAGES` (default 200),
  `AI_FREE_MONTHLY_PAGES` (default 0).
- Overage: `AI_OVERAGE_MODE=block` (default) refuses pages past the
  allowance with 402; `meter` allows them and counts them at
  `AI_OVERAGE_USD_PER_PAGE` (default $0.02), visible in
  `/billing/status` as `ai_overage_usd_accrued`.
- Failed model calls never burn quota; usage is recorded only after a
  successful extraction.
- Per-file hard cap: `AI_MAX_PAGES_PER_FILE` (default 25).

Cost reality check: ~$0.01/page at current hosted vision pricing. At the
default metering, 200 included pages cost ~$2 of the $9 Pro subscription,
before hosting, payment fees, and support. At the full 1,000-page
allowance that is $0.009 of revenue per page.

## Limitations (read before deploying)

- **Auth is operator-issued, not self-serve.** `AUTH_MODE=token` requires
  an HMAC-signed, email-bound account token (`src/auth.py`) for `/convert`
  and `/billing/status`; the default `off` mode is email-claim and for
  local development only. Magic-link email delivery is not wired up yet,
  see [DEPLOYMENT.md](DEPLOYMENT.md).
- **Scanned PDFs need a vision endpoint.** Without `AI_API_KEY` +
  `AI_MODEL` they are rejected. There is no bundled OCR.
- **PyMuPDF is AGPL-licensed.** It renders scanned pages for the AI path.
  Fine while you comply (offer the source), but for a commercial SaaS
  consider swapping the renderer before scale. The rest of TableLift is
  MIT.
- **Single-instance storage.** Usage records live in `data/accounts.json`
  (single-file JSON) and rate limits are in-memory. Fine for v1 volume on
  one instance with a persistent disk; move to Postgres + a shared store
  before scaling out.
- **Metered AI overage is counted, not charged.** Stripe usage-based
  billing for overage is not wired up yet.
- **Table detection is heuristic** (pdfplumber). Ruled tables extract
  best. Borderless pages use the text-position fallback described
  above, including beside a ruled table; two borderless tables with
  a narrow gutter between them still merge into one, and a
  borderless table whose cells are mostly long sentences may be
  left as text lines by the shape check. Heavily merged layouts may
  need cleanup. The first row of each table is treated as the
  header.
- **Cell typing is conservative.** XLSX typing covers plain and grouped
  numbers, `$`/`€`/`£`/`¥` and currency-code amounts, percentages, ISO
  dates, dates with a spelled-out month, unambiguous clock times, and
  measurements with a known unit. Slash dates (`09/01/2026`),
  decimal-comma amounts (`1.234,56`), fractions, ranges, unknown units,
  and bare letters that could be a grade or a million stay text rather
  than being guessed, and header rows always stay text so year labels
  are not reformatted.

## Roadmap

- [ ] Publish to PyPI (packaging in `pyproject.toml` is ready and
      build-verified; not yet uploaded)
- [ ] Deploy a hosted demo on a public HTTPS domain; point
      `plugin/mcp.json` at it and submit the ChatGPT plugin
- [ ] Magic-link email auth to replace operator-issued tokens
- [ ] Stripe usage-based billing for metered AI overage
- [ ] Postgres-backed accounts for multi-instance deployment
- [x] TSV export
- [x] Batch-convert multiple PDFs in one CLI run
- [x] Clearer errors for password-protected PDFs
- [x] Text-position fallback for borderless tables
- [x] Typed XLSX cells (numbers, currency, percentages, dates, times,
      measurements) with a spreadsheet formula guard

## Test

```bash
.venv/bin/python tests/make_test_pdf.py   # (re)generate fixtures
.venv/bin/python tests/test_e2e.py        # 228 checks: health, convert xlsx/csv/tsv/json,
                                          # typed XLSX cells + formula guard,
                                          # borderless tables, stacked,
                                          # side-by-side, prose-beside and
                                          # wrapped-cell layouts + guards,
                                          # rotated pages, shaded rows,
                                          # scanned-PDF 422, 5/day quota -> 429 on 6th,
                                          # monthly page allowance,
                                          # landing page, billing 503 without keys, Pro waitlist join/dedup/volume bucket, MCP tool,
                                          # AI extraction path (mocked vision model),
                                          # signed account tokens, production surface
```

## ChatGPT plugin

1. `src/pdf_tool.py` defines the `pdf_to_excel` MCP tool (base64 PDF in,
   file out, quota enforced per email).
2. `src/main.py` mounts it at `/mcp` over streamable HTTP, that's the URL
   the plugin calls in production: `https://YOUR-DOMAIN.example/mcp`.
3. `plugin/` is the Agent Plugins package: `plugin.json` (kebab-case name,
   problem-first description), `skills/tablelift/SKILL.md` (the agent
   workflow), `mcp.json` (server URL).

To test in ChatGPT developer mode: deploy the backend to a public HTTPS
domain, enable **Developer mode** (Settings → Security and login),
register your MCP server URL (`https://your-domain/mcp`) on the Plugins
page, then upload a PDF in chat and ask "convert this PDF to Excel".

When you register the production MCP URL, the OpenAI portal issues a
challenge token. Paste it into `.env` as `OPENAI_APPS_CHALLENGE_TOKEN`,
the backend serves it at `/.well-known/openai-apps-challenge`.

Submission checklist (platform.openai.com/apps-manage):

- [ ] Backend live on public HTTPS domain; `/health` returns ok
- [ ] `plugin/mcp.json` URL updated from placeholder to `https://your-domain/mcp`
- [ ] `OPENAI_APPS_CHALLENGE_TOKEN` set; `/.well-known/openai-apps-challenge` serves it
- [ ] Listing assets ready: icon, screenshots, problem-first description,
      starter prompts, test credentials (a demo email), privacy-policy +
      terms URLs, support contact email
- [ ] Submitter has **Apps Management: Write** permission + verified identity
- [ ] Submit → track review → fix issues → publish when approved
- [ ] Stripe webhook endpoint created pointing at
      `https://your-domain/billing/webhook`; `STRIPE_WEBHOOK_SECRET` set

## Deployment

Docker, Render, Fly.io, and Procfile configs are included; see
[DEPLOYMENT.md](DEPLOYMENT.md) for the env checklist, smoke test, and
single-instance/persistent-disk constraint. You will need:

1. **OpenAI developer account** with **Apps Management: Write** permission
   (for submitting the plugin).
2. **Public HTTPS hosting / domain** for the backend. Update `BASE_URL`
   and `plugin/mcp.json` to it.
3. **Stripe account keys**: `STRIPE_SECRET_KEY`, `STRIPE_PUBLISHABLE_KEY`,
   `STRIPE_PRICE_ID` (a $9/mo recurring price), `STRIPE_WEBHOOK_SECRET`.
   Paste into `.env` on the server, never into code.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md) and the
[Code of Conduct](CODE_OF_CONDUCT.md). Issues labelled `good first issue`
are scoped for newcomers. License: MIT, see [LICENSE](LICENSE). Please
never commit secrets; keys live in `.env` only.

**Working product name:** `tablelift` (kebab-case). Changeable, rename
the `name` in `plugin/plugin.json`, the FastMCP name in `src/pdf_tool.py`,
and the `title` in `src/main.py`.

## Citation

If you use this software, please cite it:

```bibtex
@software{tablelift2026,
  author = {Kumbar, Prateek Kumar},
  title = {TableLift: PDF tables to clean Excel},
  version = {0.2.0},
  year = {2026},
  url = {https://github.com/prateekkumbar4546/tablelift}
}
```

Benchmark preprint: "Where PDF Table Extraction Fails: A
Reproducible Tiered Benchmark and a Shipped Borderless Fallback",
Zenodo, 2026. Preprint, not peer reviewed.
DOI: [10.5281/zenodo.25845983](https://doi.org/10.5281/zenodo.25845983).
