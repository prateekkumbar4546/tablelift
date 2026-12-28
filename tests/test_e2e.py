"""End-to-end tests for the TableLift backend.

Run from the project root:
    .venv/bin/python tests/test_e2e.py

Covers: /health, /convert (xlsx/csv/tsv/json), scanned-PDF rejection,
password-protected PDF rejection,
free-tier quota (5/day), page-limit enforcement, landing page, MCP tool,
and the AI extraction path (mocked vision model): enable/disable, Pro vs
free, monthly metering, quota exhaustion, fenced/garbage model JSON, and
no-quota-burn on model failure.
"""
import io
import json
import os
import sys
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from fastapi.testclient import TestClient  # noqa: E402

# Isolate test data from any real data dir, and reset it so re-runs are reliable.
os.environ["DATA_DIR"] = os.path.join(os.path.dirname(__file__), "test_data")
_test_accounts = os.path.join(os.path.dirname(__file__), "test_data", "accounts.json")
if os.path.exists(_test_accounts):
    os.remove(_test_accounts)
_test_waitlist = os.path.join(os.path.dirname(__file__), "test_data", "waitlist.json")
if os.path.exists(_test_waitlist):
    os.remove(_test_waitlist)

from src.cli import main as cli  # noqa: E402
from src.main import app  # noqa: E402
from src.pdf_tool import pdf_to_excel as mcp_pdf_to_excel  # noqa: E402

FIX = os.path.join(os.path.dirname(__file__), "fixtures")
client = TestClient(app)
EMAIL = "tester@example.com"
passed = []


def check(name, cond, extra=""):
    assert cond, f"FAILED: {name} {extra}"
    passed.append(name)
    print(f"  ok: {name}" + (f" ({extra})" if extra else ""))


def post_convert(path, email=EMAIL, fmt="xlsx", headers=None):
    with open(path, "rb") as fh:
        files = {"file": (os.path.basename(path), fh, "application/pdf")}
        return client.post(
            f"/convert?output_format={fmt}",
            files=files,
            data={"email": email},
            headers=headers or {},
        )


print("== /health ==")
r = client.get("/health")
check("health 200", r.status_code == 200)
check("health payload", r.json().get("ok") is True)

print("== /convert xlsx ==")
r = post_convert(f"{FIX}/invoice.pdf")
check("xlsx 200", r.status_code == 200, f"status={r.status_code}")
check("xlsx content-type", "spreadsheetml" in r.headers["content-type"])
check("xlsx disposition", r.headers["content-disposition"].endswith('.xlsx"'))
check("xlsx pages header", r.headers.get("X-Pages") == "2")
check("xlsx tables header", r.headers.get("X-Tables") == "2")

from openpyxl import load_workbook  # noqa: E402
wb = load_workbook(io.BytesIO(r.content))
check("two sheets", wb.sheetnames == ["Page 1", "Page 2"], str(wb.sheetnames))
ws = wb["Page 1"]
check("header row", ws["A1"].value == "Item" and ws["D1"].value == "Total")
check("data row", ws["A2"].value == "Widget A" and ws["D4"].value == 25.0)

print("== /convert csv ==")
r = post_convert(f"{FIX}/invoice.pdf", fmt="csv", email="csv@example.com")
check("csv 200", r.status_code == 200)
check("csv content", b"Widget A" in r.content and b"# Page 2" in r.content)

print("== /convert tsv ==")
r = post_convert(f"{FIX}/invoice.pdf", fmt="tsv", email="tsv@example.com")
check("tsv 200", r.status_code == 200, f"status={r.status_code}")
check("tsv content-type and disposition",
      "tab-separated-values" in r.headers["content-type"]
      and r.headers["content-disposition"].endswith('.tsv"'))
check("tsv content is tab-delimited",
      b"Widget A\t10\t$4.50\t$45.00" in r.content
      and b"# Page 2, Table 1" in r.content)

print("== /convert json ==")
r = post_convert(f"{FIX}/invoice.pdf", fmt="json", email="json@example.com")
check("json 200", r.status_code == 200)
body = r.json()
check("json tables", body["tables_extracted"] == 2 and body["pages"] == 2)

print("== scanned PDF rejection ==")
r = post_convert(f"{FIX}/blank.pdf", email="scan@example.com")
check("scanned -> 422", r.status_code == 422, f"status={r.status_code}")
check("scanned message", "scanned" in r.json()["detail"].lower())

print("== free-tier quota (5/day) ==")
qemail = "quota@example.com"
for i in range(5):
    r = post_convert(f"{FIX}/invoice.pdf", email=qemail)
    check(f"conversion {i+1} allowed", r.status_code == 200)
r = post_convert(f"{FIX}/invoice.pdf", email=qemail)
check("6th conversion rejected", r.status_code == 429, f"status={r.status_code}")

print("== monthly page allowance (page-based pricing) ==")
from src import accounts as _accounts  # noqa: E402
st = client.get("/billing/status", params={"email": qemail}).json()
check("page status counts pages, not files",
      st["pages_per_month"] == 50 and st["pages_used_this_month"] == 10
      and st["pages_remaining_this_month"] == 40, str(st))
_accounts.FREE_MONTHLY_PAGES = 3
try:
    r = post_convert(f"{FIX}/invoice.pdf", email="pages@example.com")
    check("file within page allowance allowed", r.status_code == 200)
    r = post_convert(f"{FIX}/invoice.pdf", email="pages@example.com")
    check("file over page allowance rejected", r.status_code == 429
          and "Monthly page allowance" in r.json()["detail"],
          f"status={r.status_code}")
    st = client.get("/billing/status",
                    params={"email": "pages@example.com"}).json()
    check("rejected file burns no pages",
          st["pages_used_this_month"] == 2
          and st["pages_remaining_this_month"] == 1, str(st))
finally:
    _accounts.FREE_MONTHLY_PAGES = 50

print("== landing page ==")
r = client.get("/")
check("landing 200", r.status_code == 200)
check("landing has pricing", "Pro" in r.text and "$9" in r.text)
check("landing prices by pages", "50 pages per month" in r.text
      and "1,000 pages per month" in r.text)
check("landing has checkout button", "upgradeBtn" in r.text)

print("== billing without keys -> 503 ==")
r = client.post("/billing/checkout", json={"email": EMAIL})
check("checkout 503 unconfigured", r.status_code == 503)

print("== pro waitlist ==")
r = client.post("/waitlist", json={"email": "Wait@Example.com", "source": "pricing"})
check("waitlist join", r.status_code == 200 and r.json() == {"joined": True, "already": False, "position": 1}, r.text)
r = client.post("/waitlist", json={"email": "wait@example.com"})
check("waitlist dedup case-insensitive", r.json() == {"joined": True, "already": True, "position": 1}, r.text)
r = client.post("/waitlist", json={"email": "not-an-email"})
check("waitlist rejects invalid email", r.status_code == 400, f"status={r.status_code}")
r = client.post("/waitlist", json={"email": "second@example.com"})
check("waitlist second position", r.json().get("position") == 2, r.text)
check("landing offers waitlist fallback", "waitlistNote" in client.get("/").text)
r = client.post("/waitlist", json={"email": "third@example.com",
                                   "source": "pricing",
                                   "pages_per_month": "200-1000"})
check("waitlist volume bucket join", r.status_code == 200
      and r.json().get("position") == 3, r.text)
r = client.post("/waitlist", json={"email": "fourth@example.com",
                                   "pages_per_month": "lots"})
check("waitlist rejects unknown volume bucket", r.status_code == 400,
      f"status={r.status_code}")
from src import waitlist as _waitlist  # noqa: E402
check("waitlist demand counted by bucket",
      _waitlist.count_by_pages_bucket()["200-1000"] == 1
      and _waitlist.count_by_pages_bucket()["unknown"] == 2)

print("== MCP tool ==")
with open(f"{FIX}/invoice.pdf", "rb") as fh:
    import base64
    b64 = base64.b64encode(fh.read()).decode()
res = mcp_pdf_to_excel(b64, "mcp@example.com", "xlsx")
check("mcp ok", "content_base64" in res, str(res.get("error", "")))
check("mcp counts", res.get("tables_extracted") == 2 and res.get("pages") == 2)
res2 = mcp_pdf_to_excel("not-base64!!!", "mcp@example.com", "xlsx")
check("mcp bad input handled", "error" in res2)

print("== AI extraction path (mocked model) ==")
import src.ai_extractor as ai_mod  # noqa: E402
from src import accounts as accounts_mod  # noqa: E402

# Save env; AI config in ai_extractor is read per-call, accounts.py at import.
_saved_env = {k: os.environ.get(k) for k in
              ("AI_API_KEY", "AI_MODEL", "AI_API_BASE", "AI_MAX_PAGES_PER_FILE")}
for k in _saved_env:
    os.environ.pop(k, None)

FAKE_MODEL_JSON = (
    '{"tables": [[["Item","Qty","Unit Price","Total"],'
    '["Gadget X","4","$9.99","$39.96"],["Gadget Y","2","$24.50","$49.00"]]],'
    ' "text_lines": []}'
)


def fake_chat(image_png: bytes) -> str:
    assert image_png[:8] == b"\x89PNG\r\n\x1a\n", "expected PNG bytes"
    return FAKE_MODEL_JSON


def fake_chat_fenced(image_png: bytes) -> str:
    return "```json\n" + FAKE_MODEL_JSON + "\n```"


def fake_chat_garbage(image_png: bytes) -> str:
    return "definitely not json"


_orig_chat = ai_mod._chat_complete
try:
    # 1. AI disabled -> scanned PDF still 422, even for Pro.
    accounts_mod.set_pro("aipro@example.com")
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aipro@example.com")
    check("ai disabled: scanned -> 422", r.status_code == 422, f"status={r.status_code}")

    # 2. AI enabled -> Pro scanned PDF converts via the AI path.
    os.environ["AI_API_KEY"] = "test-key"
    os.environ["AI_MODEL"] = "test-model"
    ai_mod._chat_complete = fake_chat
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aipro@example.com")
    check("ai enabled: scanned -> 200", r.status_code == 200, f"status={r.status_code}")
    check("ai extracted header", r.headers.get("X-AI-Extracted") == "true")
    wb2 = load_workbook(io.BytesIO(r.content))
    check("ai xlsx content", wb2["Page 1"]["A2"].value == "Gadget X"
          and wb2["Page 1"]["D3"].value == 49.0)

    # 3. Monthly AI quota is metered.
    st = client.get("/billing/status", params={"email": "aipro@example.com"}).json()
    check("ai status configured", st["ai_configured"] is True)
    check("ai included cap", st["ai_included_monthly"] == 200)
    check("ai used this month", st["ai_included_used_this_month"] == 1)
    check("ai remaining", st["ai_included_remaining"] == 199)

    # 4. Free account + AI enabled -> 402, neutral message (no pricing words).
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aifree@example.com")
    check("ai free tier -> 402", r.status_code == 402, f"status={r.status_code}")
    detail = r.json()["detail"].lower()
    check("ai 402 message sane", "scanned" in detail or "pro" in detail)

    # 5. Monthly allowance exhausted -> 402 in block mode.
    accounts_mod.AI_PRO_MONTHLY_PAGES = 1  # monkeypatch: allowance already used
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aipro@example.com")
    check("ai exhausted -> 402", r.status_code == 402, f"status={r.status_code}")
    check("ai exhausted message", "allowance used up" in r.json()["detail"])
    accounts_mod.AI_PRO_MONTHLY_PAGES = 200

    # 6. Model returning fenced JSON still parses.
    accounts_mod.set_pro("aipro2@example.com")
    ai_mod._chat_complete = fake_chat_fenced
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aipro2@example.com")
    check("ai fenced json -> 200", r.status_code == 200, f"status={r.status_code}")
    wb3 = load_workbook(io.BytesIO(r.content))
    check("ai fenced content", wb3["Page 1"]["A2"].value == "Gadget X")

    # 7. Malformed model output -> 502, and quota NOT burned.
    ai_mod._chat_complete = fake_chat_garbage
    r = post_convert(f"{FIX}/scanned_table.pdf", email="aipro2@example.com")
    check("ai garbage json -> 502", r.status_code == 502, f"status={r.status_code}")
    st2 = client.get("/billing/status", params={"email": "aipro2@example.com"}).json()
    check("ai failed call burns no quota", st2["ai_included_used_this_month"] == 1)

    # 8. MCP tool AI path (Pro) + neutral error for free tier.
    with open(f"{FIX}/scanned_table.pdf", "rb") as fh:
        scan_b64 = base64.b64encode(fh.read()).decode()
    ai_mod._chat_complete = fake_chat
    mres = mcp_pdf_to_excel(scan_b64, "aipro@example.com", "xlsx")
    check("mcp ai ok", "content_base64" in mres, str(mres.get("error", "")))
    check("mcp ai flag", mres.get("ai_extracted") is True and mres.get("tables_extracted") == 1)
    mres2 = mcp_pdf_to_excel(scan_b64, "mcpfree@example.com", "xlsx")
    check("mcp ai free tier neutral error", "error" in mres2)
    err_txt = mres2["error"].lower()
    check("mcp no pricing mention",
          "pro" not in err_txt and "plan" not in err_txt and "$" not in err_txt,
          mres2["error"])
finally:
    ai_mod._chat_complete = _orig_chat
    for k, v in _saved_env.items():
        if v is None:
            os.environ.pop(k, None)
        else:
            os.environ[k] = v

print("== production surface ==")
check("healthz", client.get("/healthz").json().get("ok") is True)
ready = client.get("/readyz")
check("readyz 200", ready.status_code == 200 and ready.json()["storage_writable"] is True)
check("privacy page", "Uploaded files" in client.get("/privacy").text)
check("terms page", "1,000 pages per month" in client.get("/terms").text)
check("sitemap", "/privacy" in client.get("/sitemap.xml").text)
check("security headers", client.get("/healthz").headers.get("X-Content-Type-Options") == "nosniff")

print("== failed conversions do not burn quota ==")
before = client.get("/billing/status", params={"email": "scan@example.com"}).json()
check("scanned attempt left quota intact", before["conversions_remaining_today"] == 5,
      str(before["conversions_remaining_today"]))
check("scanned attempt burned no pages", before["pages_used_this_month"] == 0,
      str(before["pages_used_this_month"]))

print("== signed account tokens ==")
os.environ["AUTH_SECRET"] = "test-secret-for-unit-checks"
from src import auth as auth_mod  # noqa: E402
tok = auth_mod.mint_token("auth@example.com")
check("token verifies for owner", auth_mod.verify_token(tok, "auth@example.com"))
check("token rejected for other email", not auth_mod.verify_token(tok, "other@example.com"))
check("tampered token rejected", not auth_mod.verify_token(tok + "x", "auth@example.com"))
os.environ["AUTH_MODE"] = "token"
try:
    r = post_convert(f"{FIX}/invoice.pdf", email="auth@example.com")
    check("token mode: no token -> 401", r.status_code == 401, f"status={r.status_code}")
    r = post_convert(f"{FIX}/invoice.pdf", email="auth@example.com",
                     headers={"Authorization": f"Bearer {tok}"})
    check("token mode: valid token -> 200", r.status_code == 200, f"status={r.status_code}")
finally:
    os.environ.pop("AUTH_MODE", None)
    os.environ.pop("AUTH_SECRET", None)

print("== CLI output formats ==")
with TemporaryDirectory() as tmp:
    source = Path(tmp) / "invoice.pdf"
    source.write_bytes((Path(FIX) / "invoice.pdf").read_bytes())
    args = ["convert", str(source)]
    csv_path = source.with_suffix(".csv")
    json_path = source.with_suffix(".JSON")
    check("CLI infers CSV", cli([*args, "-o", str(csv_path)]) == 0
          and b"Widget A," in csv_path.read_bytes())
    check("CLI infers uppercase JSON", cli([*args, "-o", str(json_path)]) == 0
          and len(json.loads(json_path.read_bytes())["pages"]) == 2)
    tsv_path = source.with_suffix(".tsv")
    check("CLI infers TSV", cli([*args, "-o", str(tsv_path)]) == 0
          and b"Widget A\t10\t" in tsv_path.read_bytes())
    check("CLI defaults to XLSX", cli(args) == 0
          and source.with_suffix(".xlsx").read_bytes().startswith(b"PK"))

    original = csv_path.read_bytes()
    errors = io.StringIO()
    with redirect_stderr(errors):
        status = cli([*args, "-f", "xlsx", "-o", str(csv_path)])
    check("CLI explains conflicting formats", status != 0
          and "xlsx" in errors.getvalue() and ".csv" in errors.getvalue())
    check("CLI preserves existing output on conflict", csv_path.read_bytes() == original)
    unknown = source.with_suffix(".txt")
    with redirect_stderr(errors):
        status = cli([*args, "-o", str(unknown)])
    check("CLI rejects unsupported extensions before writing", status != 0 and not unknown.exists())

print("== CLI demo ==")
with TemporaryDirectory() as tmp:
    demo_dir = Path(tmp) / "demo"
    out = io.StringIO()
    with redirect_stdout(out):
        status = cli(["demo", "--out-dir", str(demo_dir)])
    check("CLI demo succeeds and prints extracted CSV",
          status == 0 and "Widget A,10,$4.50,$45.00" in out.getvalue())
    check("CLI demo writes sample, CSV, and XLSX",
          (demo_dir / "sample_invoice.pdf").read_bytes().startswith(b"%PDF")
          and b"Widget B," in (demo_dir / "sample_invoice.csv").read_bytes()
          and (demo_dir / "sample_invoice.xlsx").read_bytes().startswith(b"PK"))

print("== CLI batch conversion ==")
with TemporaryDirectory() as tmp:
    root = Path(tmp)
    invoice = root / "invoice.pdf"
    invoice.write_bytes((Path(FIX) / "invoice.pdf").read_bytes())
    sample = root / "sample_invoice.pdf"
    sample.write_bytes((Path(__file__).parent.parent / "examples"
                        / "sample_invoice.pdf").read_bytes())
    scanned = root / "scanned_table.pdf"
    scanned.write_bytes((Path(FIX) / "scanned_table.pdf").read_bytes())
    out_dir = root / "converted"
    check("CLI batch writes one output per input",
          cli(["convert", str(invoice), str(sample), "-f", "csv",
               "--out-dir", str(out_dir)]) == 0
          and b"Widget A," in (out_dir / "invoice.csv").read_bytes()
          and b"Widget A," in (out_dir / "sample_invoice.csv").read_bytes())
    errors = io.StringIO()
    with redirect_stderr(errors):
        status = cli(["convert", str(invoice), str(scanned), str(sample),
                      "-f", "json", "--out-dir", str(root / "mixed")])
    check("CLI batch reports a scanned file without stopping the rest",
          status != 0 and "scanned_table.pdf" in errors.getvalue()
          and (root / "mixed" / "invoice.json").exists()
          and (root / "mixed" / "sample_invoice.json").exists()
          and not (root / "mixed" / "scanned_table.json").exists())
    folder = root / "folder"
    folder.mkdir()
    (folder / "a.pdf").write_bytes(invoice.read_bytes())
    (folder / "b.PDF").write_bytes(sample.read_bytes())
    (folder / "notes.txt").write_text("not a pdf")
    check("CLI converts the PDFs in a directory",
          cli(["convert", str(folder), "-f", "csv",
               "--out-dir", str(root / "from_folder")]) == 0
          and (root / "from_folder" / "a.csv").exists()
          and (root / "from_folder" / "b.csv").exists())
    single = root / "single.csv"
    with redirect_stderr(errors):
        status = cli(["convert", str(invoice), str(sample), "-o", str(single)])
    check("CLI rejects --output for a batch before writing",
          status != 0 and not single.exists())
    twin_dir = root / "twin"
    twin_dir.mkdir()
    twin = twin_dir / "invoice.pdf"
    twin.write_bytes(sample.read_bytes())
    with redirect_stderr(errors):
        status = cli(["convert", str(invoice), str(twin), "-f", "csv",
                      "--out-dir", str(root / "clash")])
    check("CLI batch does not overwrite a same-named output",
          status != 0 and "overwrite" in errors.getvalue()
          and b"Widget A," in (root / "clash" / "invoice.csv").read_bytes())

print("== password-protected PDF ==")
import base64 as _b64  # noqa: E402

import pymupdf  # noqa: E402

_locked_doc = pymupdf.open(f"{FIX}/invoice.pdf")
_locked_buf = io.BytesIO()
_locked_doc.save(_locked_buf, encryption=pymupdf.PDF_ENCRYPT_AES_256,
                 user_pw="secret", owner_pw="owner")
_locked = _locked_buf.getvalue()
r = client.post("/convert?output_format=xlsx",
                files={"file": ("locked.pdf", io.BytesIO(_locked), "application/pdf")},
                data={"email": "locked@example.com"})
check("password-protected -> 400", r.status_code == 400, f"status={r.status_code}")
check("password-protected message", "password-protected" in r.json()["detail"])
_mcp_locked = mcp_pdf_to_excel(_b64.b64encode(_locked).decode(),
                               "locked-mcp@example.com", "xlsx")
check("mcp password-protected message",
      "password-protected" in _mcp_locked.get("error", ""))
with TemporaryDirectory() as tmp:
    locked_path = Path(tmp) / "locked.pdf"
    locked_path.write_bytes(_locked)
    errors = io.StringIO()
    with redirect_stderr(errors):
        status = cli(["convert", str(locked_path)])
    check("CLI password-protected message", status != 0
          and "password-protected" in errors.getvalue()
          and not locked_path.with_suffix(".xlsx").exists())

print("== borderless tables (text-position fallback) ==")
from reportlab.lib import colors as _colors  # noqa: E402
from reportlab.lib.enums import TA_JUSTIFY as _JUSTIFY  # noqa: E402
from reportlab.lib.pagesizes import LETTER as _LETTER  # noqa: E402
from reportlab.lib.styles import ParagraphStyle as _ParagraphStyle  # noqa: E402
from reportlab.lib.styles import getSampleStyleSheet as _styles  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    PageBreak as _PageBreak,
    Paragraph as _Paragraph,
    Spacer as _Spacer,
    SimpleDocTemplate as _Doc,
    Table as _Table,
    TableStyle as _TableStyle,
)

from src.converter import _looks_like_table, extract_pages  # noqa: E402

_sheet = _styles()
_rows = [
    ["Item", "Qty", "Unit Price", "Total"],
    ["Widget A", "10", "$4.50", "$45.00"],
    ["Widget B", "3", "$12.99", "$38.97"],
    ["Service fee", "1", "$25.00", "$25.00"],
]


def _make_pdf(elements):
    buf = io.BytesIO()
    _Doc(buf, pagesize=_LETTER).build(elements)
    return buf.getvalue()


_borderless = _make_pdf([
    _Paragraph("Invoice 1042", _sheet["Heading1"]),
    _Table(_rows),  # no grid style: a borderless table
])
_pages = extract_pages(_borderless, max_pages=10)
check("borderless table extracted", _pages[0].tables == [_rows],
      str(_pages[0].tables))
r = client.post("/convert?output_format=csv",
                files={"file": ("borderless.pdf", io.BytesIO(_borderless),
                                "application/pdf")},
                data={"email": "borderless@example.com"})
check("borderless via API", r.status_code == 200
      and r.headers.get("X-Tables") == "1"
      and b"Widget A,10,$4.50,$45.00" in r.content,
      f"status={r.status_code}")

_prose_text = " ".join(
    ["The quarterly report describes revenue growth across every region "
     "and notes that hiring slowed during the winter months while "
     "customer retention improved steadily."] * 4)
_prose = _make_pdf([
    _Paragraph("Quarterly report", _sheet["Heading1"]),
    _Paragraph(_prose_text, _sheet["BodyText"]),
])
_pages = extract_pages(_prose, max_pages=10)
check("prose page is not sliced into a fake table",
      _pages[0].tables == [] and len(_pages[0].text_lines) > 1,
      str(_pages[0].tables))

# Number-heavy prose used to pass the shape gate: the sliced cells are
# short and many contain digits, so cell length and digit share cannot
# tell it from a table. The inferred column boundaries cut through
# words on most lines, which real table gutters never do.
_numeric_prose_text = " ".join(
    ["Revenue rose 12 percent to 4.2 million dollars in 2026 while "
     "costs fell 3 percent to 1.8 million and headcount grew by 240 "
     "people across 14 offices during the year."] * 4)
_justified = _ParagraphStyle("justified", parent=_sheet["BodyText"],
                             alignment=_JUSTIFY)
for _label, _style in [("numeric prose", _sheet["BodyText"]),
                       ("justified numeric prose", _justified)]:
    _numeric_prose = _make_pdf([
        _Paragraph("Quarterly report", _sheet["Heading1"]),
        _Paragraph(_numeric_prose_text, _style),
    ])
    _pages = extract_pages(_numeric_prose, max_pages=10)
    check(f"{_label} is not sliced into a fake table",
          _pages[0].tables == [] and len(_pages[0].text_lines) > 1,
          str(_pages[0].tables))

_text_only_rows = [
    ["Name", "City", "Status"],
    ["Ana Ruiz", "Austin", "Active"],
    ["Ben Cole", "Denver", "Paused"],
    ["Cora Lin", "Miami", "Active"],
    ["Dan Fox", "Boise", "Closed"],
]
check("borderless text-only table still extracts",
      extract_pages(_make_pdf([_Table(_text_only_rows)]),
                    max_pages=10)[0].tables == [_text_only_rows])

_ruled = _Table(_rows, style=_TableStyle(
    [("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)]))
_mixed = _make_pdf([_ruled, _PageBreak(), _Table(_rows)])
_pages = extract_pages(_mixed, max_pages=10)
check("ruled page then borderless page both extract",
      [p.tables for p in _pages] == [[_rows], [_rows]])

# A ruled table and a borderless table on the SAME page: the fallback
# used to run only when no ruled table was found, so the borderless
# table was silently dropped and the output looked complete.
_region_rows = [
    ["Region", "Units", "Revenue"],
    ["North", "120", "$4,200.00"],
    ["South", "85", "$2,975.00"],
    ["East", "210", "$7,350.00"],
    ["West", "64", "$2,240.00"],
]
for _label, _elements, _expected in [
    ("ruled then borderless on one page both extract",
     [_Table(_rows, style=_TableStyle(
         [("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)])),
      _Spacer(1, 22), _Table(_region_rows)],
     [_rows, _region_rows]),
    ("borderless then ruled on one page both extract",
     [_Table(_region_rows), _Spacer(1, 22),
      _Table(_rows, style=_TableStyle(
          [("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)]))],
     [_region_rows, _rows]),
]:
    _pages = extract_pages(_make_pdf(_elements), max_pages=10)
    check(_label, _pages[0].tables == _expected, str(_pages[0].tables))

# Prose next to a ruled table must not become a second fake table.
_pages = extract_pages(_make_pdf([
    _Table(_rows, style=_TableStyle(
        [("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)])),
    _Spacer(1, 22),
    _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
]), max_pages=10)
check("prose below a ruled table is not a fake second table",
      _pages[0].tables == [_rows], str(_pages[0].tables))

# Side by side at the same height: the borderless table sits inside
# the ruled table's vertical span, so no horizontal band contains it.
# An outer borderless table with a wide empty middle column lays the
# pair out the way a report page would. Two borderless tables used to
# merge into one wide table with every cell present but no boundary.
_grid = _TableStyle([("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)])
_item_widths = [62, 34, 52, 52]
_region_widths = [62, 52, 86]


def _side_by_side(left, right):
    return _make_pdf([_Table(
        [[left, "", right]], colWidths=[200, 68, 200],
        style=_TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))])


for _label, _left, _right, _expected in [
    ("ruled left, borderless right, same height",
     _Table(_rows, style=_grid, colWidths=_item_widths),
     _Table(_region_rows, colWidths=_region_widths),
     [_rows, _region_rows]),
    ("borderless left, ruled right, same height",
     _Table(_region_rows, colWidths=_region_widths),
     _Table(_rows, style=_grid, colWidths=_item_widths),
     [_region_rows, _rows]),
    ("two borderless tables side by side stay two tables",
     _Table(_rows, colWidths=_item_widths),
     _Table(_region_rows, colWidths=_region_widths),
     [_rows, _region_rows]),
]:
    _pages = extract_pages(_side_by_side(_left, _right), max_pages=10)
    check(_label, _pages[0].tables == _expected, str(_pages[0].tables))

# Number-heavy prose beside a ruled table, in the narrow strip the
# side-by-side check reads, must not become a fake second table.
_pages = extract_pages(_side_by_side(
    _Table(_rows, style=_grid, colWidths=_item_widths),
    _Paragraph(_numeric_prose_text, _sheet["BodyText"])), max_pages=10)
check("prose beside a ruled table is not a fake second table",
      _pages[0].tables == [_rows], str(_pages[0].tables))

# Two borderless tables stacked on one page used to merge into one
# table with split cells, or fail the gates as a whole and return no
# table at all. A wide empty band between them splits the page, and
# each band must pass the gates on its own with no boundary cutting
# through a word, so stacked prose paragraphs stay prose.
for _label, _elements, _expected in [
    ("two stacked borderless tables stay two tables",
     [_Table(_rows), _Spacer(1, 22), _Table(_region_rows)],
     [_rows, _region_rows]),
    ("captioned stacked borderless tables stay two tables",
     [_Paragraph("Items sold", _sheet["Heading2"]), _Table(_rows),
      _Spacer(1, 18),
      _Paragraph("Revenue by region", _sheet["Heading2"]),
      _Table(_region_rows)],
     [_rows, _region_rows]),
    ("three stacked borderless tables stay three tables",
     [_Table(_rows), _Spacer(1, 20), _Table(_region_rows),
      _Spacer(1, 20), _Table(_text_only_rows)],
     [_rows, _region_rows, _text_only_rows]),
]:
    _pages = extract_pages(_make_pdf(_elements), max_pages=10)
    check(_label, _pages[0].tables == _expected, str(_pages[0].tables))

_pages = extract_pages(_make_pdf([
    _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
    _Spacer(1, 22),
    _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
]), max_pages=10)
check("stacked prose paragraphs are not sliced into fake tables",
      _pages[0].tables == [] and len(_pages[0].text_lines) > 1,
      str(_pages[0].tables))

# A borderless table embedded in prose, the usual report page, used
# to be lost entirely when paragraphs sat above and below it, or kept
# with the prose sliced into fake rows when the prose was the
# minority of lines. The band split now keeps the table band when
# reading the page whole fails the gates or slices through words on
# more than one line, while prose-only pages stay prose.
for _label, _elements, _expected in [
    ("borderless table between prose paragraphs extracts clean",
     [_Paragraph(_numeric_prose_text, _sheet["BodyText"]),
      _Spacer(1, 12), _Table(_rows), _Spacer(1, 12),
      _Paragraph(_prose_text, _sheet["BodyText"])],
     [_rows]),
    ("prose below a borderless table is not sliced into rows",
     [_Table(_rows), _Spacer(1, 6),
      _Paragraph(_numeric_prose_text, _sheet["BodyText"])],
     [_rows]),
    ("borderless tables around a prose paragraph stay two tables",
     [_Table(_rows), _Spacer(1, 12),
      _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
      _Spacer(1, 12), _Table(_region_rows)],
     [_rows, _region_rows]),
]:
    _pages = extract_pages(_make_pdf(_elements), max_pages=10)
    check(_label, _pages[0].tables == _expected, str(_pages[0].tables))

_pages = extract_pages(_make_pdf([
    _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
    _Spacer(1, 12),
    _Paragraph(_prose_text, _sheet["BodyText"]),
    _Spacer(1, 12),
    _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
]), max_pages=10)
check("prose paragraphs alone are not sliced into a fake table",
      _pages[0].tables == [] and len(_pages[0].text_lines) > 1,
      str(_pages[0].tables))

# A borderless table beside a column of prose, the two-column report
# page, used to merge the prose in as a column of sentence fragments
# or lose the table entirely. The table side of the gutter is now
# kept on its own, while a single table whose description column
# sits across a wide gap from its numeric columns stays one table
# and two prose columns stay prose.
for _label, _left, _right, _expected in [
    ("borderless table left, prose right, extracts clean",
     _Table(_rows, colWidths=_item_widths),
     _Paragraph(_prose_text, _sheet["BodyText"]), [_rows]),
    ("prose left, borderless table right, extracts clean",
     _Paragraph(_prose_text, _sheet["BodyText"]),
     _Table(_rows, colWidths=_item_widths), [_rows]),
    ("number-heavy prose left, borderless table right",
     _Paragraph(_numeric_prose_text, _sheet["BodyText"]),
     _Table(_rows, colWidths=_item_widths), [_rows]),
    ("two prose columns are not sliced into a fake table",
     _Paragraph(_prose_text, _sheet["BodyText"]),
     _Paragraph(_numeric_prose_text, _sheet["BodyText"]), []),
]:
    _pages = extract_pages(_side_by_side(_left, _right), max_pages=10)
    check(_label, _pages[0].tables == _expected, str(_pages[0].tables))

_described_rows = [
    ["Description", "Qty", "Total"],
    ["Widget A deluxe edition", "10", "$45.00"],
    ["Widget B standard pack", "3", "$38.97"],
    ["Service fee monthly plan", "1", "$25.00"],
    ["Gadget with extra cable", "7", "$70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_described_rows, colWidths=[300, 60, 80])]), max_pages=10)
check("single table with long descriptions stays one table",
      _pages[0].tables == [_described_rows], str(_pages[0].tables))

# A description that wraps onto a second line inside a borderless
# table used to arrive as two rows, one holding only half the
# description, and a middle-aligned row could lose the table
# entirely. The halves now rejoin, while section header rows,
# short and capitalised, stay rows of their own.
_wrapped_rows = [
    ["Description", "Qty", "Total"],
    ["Widget A deluxe edition with carrying case and spare "
     "battery pack", "10", "$45.00"],
    ["Widget B standard pack", "3", "$38.97"],
    ["Service fee monthly plan with priority support included",
     "1", "$25.00"],
    ["Gadget", "7", "$70.00"],
]
for _valign in ("TOP", "BOTTOM", "MIDDLE"):
    _cells = [[_Paragraph(cell, _sheet["BodyText"])
               if col == 0 and len(cell.split()) >= 4 else cell
               for col, cell in enumerate(row)]
              for row in _wrapped_rows]
    _pages = extract_pages(_make_pdf([_Table(
        _cells, colWidths=[220, 50, 70],
        style=_TableStyle([("VALIGN", (0, 0), (-1, -1), _valign)]))]),
        max_pages=10)
    check(f"wrapped description rejoins, {_valign.lower()} aligned",
          _pages[0].tables == [_wrapped_rows], str(_pages[0].tables))

_section_rows = [
    ["Item", "Qty", "Total"],
    ["Hardware", "", ""],
    ["Widget A", "10", "$45.00"],
    ["Services", "", ""],
    ["Service fee", "1", "$25.00"],
    ["Support", "2", "$50.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_section_rows, colWidths=[180, 50, 70])]), max_pages=10)
check("section header rows stay rows",
      _pages[0].tables == [_section_rows], str(_pages[0].tables))

# A rotated page used to come back as a table of fragments and
# reversed strings, with no marker that anything was wrong. Pages
# whose text does not run left to right are turned upright first,
# while a page whose rotation flag compensates for sideways-drawn
# content already reads correctly and must stay untouched.
def _with_rotation(pdf_bytes, rotations):
    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    for index, rotation in rotations.items():
        doc[index].set_rotation(rotation)
    return doc.tobytes()


for _label, _pdf, _expected in [
    ("borderless table on a page rotated 90 extracts clean",
     _with_rotation(_make_pdf([_Table(_rows)]), {0: 90}), [[_rows]]),
    ("borderless table on a page rotated 180 extracts clean",
     _with_rotation(_make_pdf([_Table(_rows)]), {0: 180}), [[_rows]]),
    ("ruled table on a page rotated 270 extracts clean",
     _with_rotation(_make_pdf([_Table(_rows, style=_grid)]), {0: 270}),
     [[_rows]]),
    ("normal page then rotated page both extract",
     _with_rotation(_make_pdf([_Table(_region_rows), _PageBreak(),
                               _Table(_rows)]), {1: 90}),
     [[_region_rows], [_rows]]),
]:
    _pages = extract_pages(_pdf, max_pages=10)
    check(_label, [p.tables for p in _pages] == _expected,
          str([p.tables for p in _pages]))

# A table split across pages with its header repeated on each page
# used to come back as separate tables with a header row in the
# middle of the data. The fragments now stitch into one table under
# the first header, while separate tables that merely share a
# header, short or captioned, stay separate.
_long_rows = [["Item", "Qty", "Total"]] + [
    [f"Item{i}", str(i), f"${i}.00"] for i in range(1, 80)]
for _label, _style in [("ruled", _grid), ("borderless", None)]:
    _pages = extract_pages(_make_pdf([
        _Table(_long_rows, repeatRows=1, colWidths=[160, 80, 100],
               style=_style)]), max_pages=10)
    check(f"{_label} table over three pages stitches into one",
          len(_pages) == 3
          and _pages[0].tables == [_long_rows]
          and _pages[1].tables == [] and _pages[1].continued_from == 1
          and _pages[2].tables == [] and _pages[2].continued_from == 1,
          str([(len(p.tables), p.continued_from) for p in _pages]))

_pages = extract_pages(_make_pdf([
    _Table(_long_rows[:6], colWidths=[160, 80, 100]), _PageBreak(),
    _Table(_long_rows[:6], colWidths=[160, 80, 100])]), max_pages=10)
check("short tables with the same header stay separate",
      [p.tables for p in _pages]
      == [[_long_rows[:6]], [_long_rows[:6]]]
      and all(p.continued_from is None for p in _pages))

_pages = extract_pages(_make_pdf([
    _Table(_long_rows[:35], colWidths=[160, 80, 100]), _PageBreak(),
    _Paragraph("February sales", _sheet["Heading2"]), _Spacer(1, 10),
    _Table([_long_rows[0]] + _long_rows[40:45],
           colWidths=[160, 80, 100])]), max_pages=10)
check("captioned table after a full page stays separate",
      len(_pages[0].tables) == 1 and len(_pages[1].tables) == 1
      and _pages[1].continued_from is None,
      str([p.tables for p in _pages]))

_list = _make_pdf([_Paragraph(x, _sheet["BodyText"])
                   for x in ["Apples", "Bananas", "Cherries", "Dates"]])
check("single-column list stays text",
      extract_pages(_list, max_pages=10)[0].tables == [])

check("shape gate rejects prose-like rows", not _looks_like_table([
    ["The quarterly report describes", "revenue growth across"],
    ["every region and notes that", "hiring slowed during"],
    ["the winter months while", "customer retention improved"],
]))
check("shape gate accepts short-cell rows", _looks_like_table(_rows))
check("shape gate accepts long cells with numeric columns",
      _looks_like_table([
          ["Item", "Description", "Qty", "Total"],
          ["Widget A", "A sturdy widget for everyday use", "10", "$45.00"],
          ["Widget B", "Compact model with spare parts", "3", "$38.97"],
      ]))

print("== shaded rows (alternating row shading, no ruling lines) ==")
_shaded_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "$45.00"],
    ["Widget B", "3", "$38.97"],
    ["Service fee", "1", "$25.00"],
    ["Gadget", "7", "$70.00"],
    ["Cable", "12", "$60.00"],
]
for _label, _style in [
        ("shaded body rows keep columns and the plain header",
         _TableStyle([("ROWBACKGROUNDS", (0, 1), (-1, -1),
                       [_colors.white, _colors.lightgrey])])),
        ("shaded rows from the header keep columns",
         _TableStyle([("ROWBACKGROUNDS", (0, 0), (-1, -1),
                       [_colors.lightgrey, _colors.white])]))]:
    _pages = extract_pages(_make_pdf([
        _Table(_shaded_rows, colWidths=[160, 60, 80], style=_style)]),
        max_pages=10)
    check(_label, _pages[0].tables == [_shaded_rows],
          str(_pages[0].tables))

_pages = extract_pages(_make_pdf([
    _Paragraph("Quarterly items by region and channel",
               _sheet["BodyText"]),
    _Spacer(1, 12),
    _Table(_shaded_rows, colWidths=[160, 60, 80], style=_TableStyle([
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [_colors.white, _colors.lightgrey])]))]), max_pages=10)
check("caption above a shaded table stays out of it",
      _pages[0].tables == [_shaded_rows], str(_pages[0].tables))

_list_rows = [["Widget A"], ["Widget B"], ["Service fee"],
              ["Gadget"], ["Cable"]]
_pages = extract_pages(_make_pdf([
    _Table(_list_rows, colWidths=[200], style=_TableStyle([
        ("ROWBACKGROUNDS", (0, 0), (-1, -1),
         [_colors.white, _colors.lightgrey])]))]), max_pages=10)
check("one-column shaded list stays one column",
      _pages[0].tables == [_list_rows], str(_pages[0].tables))

_pages = extract_pages(_make_pdf([
    _Table([["Item"]] + _list_rows, colWidths=[200],
           style=_TableStyle([
               ("GRID", (0, 0), (-1, -1), 0.5, _colors.black)]))]),
    max_pages=10)
check("one-column ruled list stays one column",
      _pages[0].tables == [[["Item"]] + _list_rows],
      str(_pages[0].tables))

print("== wrapped headers (borderless header cells on two lines) ==")
_head_style = _ParagraphStyle("head", parent=_sheet["BodyText"],
                              fontName="Helvetica-Bold", fontSize=10,
                              leading=12)
_wrapped_header_rows = [
    ["Customer account number", "Quantity ordered", "Total amount due"],
    ["A-101", "10", "$45.00"],
    ["A-102", "3", "$38.97"],
    ["A-103", "7", "$25.00"],
    ["A-104", "12", "$60.00"],
]
_header_cells = [[_Paragraph(cell, _head_style) if index == 0 else cell
                  for cell in row]
                 for index, row in enumerate(_wrapped_header_rows)]
for _label, _style in [
        ("wrapped borderless header rejoins into one row", None),
        ("wrapped booktabs header rejoins into one row",
         _TableStyle([("LINEABOVE", (0, 0), (-1, 0), 1, _colors.black),
                      ("LINEBELOW", (0, 0), (-1, 0), 0.5, _colors.black),
                      ("LINEBELOW", (0, -1), (-1, -1), 1,
                       _colors.black)]))]:
    _pages = extract_pages(_make_pdf([
        _Table(_header_cells, colWidths=[90, 70, 80], style=_style)]),
        max_pages=10)
    check(_label, _pages[0].tables == [_wrapped_header_rows],
          str(_pages[0].tables))

_clipped_header_rows = [
    ["Customer account", "Total amount"],
    ["North region", "$1,204.50"],
    ["South region", "$986.00"],
    ["East region", "$1,512.25"],
    ["West region", "$873.00"],
]
_pages = extract_pages(_make_pdf([
    _Table([[_Paragraph(cell, _head_style) if index == 0 else cell
             for cell in row]
            for index, row in enumerate(_clipped_header_rows)],
           colWidths=[110, 110])]), max_pages=10)
check("header word clipped by narrow data comes back whole",
      _pages[0].tables == [_clipped_header_rows], str(_pages[0].tables))

_section_rows = [
    ["Fruit", "", ""],
    ["Item", "Qty", "Total"],
    ["Apple", "10", "$5.00"],
    ["Pear", "4", "$2.00"],
    ["Kale", "2", "$3.50"],
]
_pages = extract_pages(_make_pdf([
    _Table(_section_rows, colWidths=[120, 60, 80])]), max_pages=10)
check("section header row above the header stays its own row",
      _pages[0].tables == [_section_rows], str(_pages[0].tables))

_group_header_rows = [
    ["", "2025", "2026"],
    ["Region", "Orders", "Orders"],
    ["North", "10", "12"],
    ["South", "8", "9"],
    ["East", "7", "11"],
]
_pages = extract_pages(_make_pdf([
    _Table(_group_header_rows, colWidths=[120, 80, 80])]), max_pages=10)
check("group header with year labels stays two rows",
      _pages[0].tables == [_group_header_rows], str(_pages[0].tables))

print("== currency-code amounts (code and amount in one cell) ==")
_code_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "USD 45.00"],
    ["Widget B", "3", "USD 38.97"],
    ["Refund", "1", "(USD 5.00)"],
    ["Gadget", "7", "EUR 70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_code_rows, colWidths=[120, 60, 100])]), max_pages=10)
check("code amounts clipped by a narrow header keep the table",
      _pages[0].tables == [_code_rows], str(_pages[0].tables))

_rupee_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "Rs. 45.00"],
    ["Widget B", "3", "Rs. 38.97"],
    ["Gadget", "7", "Rs. 70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_rupee_rows, colWidths=[120, 60, 100])]), max_pages=10)
check("rupee amounts clipped mid-number come back whole",
      _pages[0].tables == [_rupee_rows], str(_pages[0].tables))

_split_code_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "USD 45.00"],
    ["Widget B", "3", "USD 38.97"],
    ["Gadget", "7", "USD 70.00"],
    ["Gizmo", "2", "USD 9.99"],
]
_pages = extract_pages(_make_pdf([
    _Table(_split_code_rows, colWidths=[120, 60, 120])]),
    max_pages=10)
check("code and amount split into two columns rejoin",
      _pages[0].tables == [_split_code_rows], str(_pages[0].tables))

_trailing_code_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "45.00 USD"],
    ["Widget B", "3", "38.97 USD"],
    ["Gadget", "7", "70.00 USD"],
]
_pages = extract_pages(_make_pdf([
    _Table(_trailing_code_rows, colWidths=[120, 60, 100])]),
    max_pages=10)
check("amount and trailing code split into two columns rejoin",
      _pages[0].tables == [_trailing_code_rows],
      str(_pages[0].tables))

_symbol_source_rows = [
    ["Item", "Qty", "", "Total"],
    ["Widget A", "10", "$", "45.00"],
    ["Widget B", "3", "$", "38.97"],
    ["Gadget", "7", "$", "70.00"],
]
_symbol_rows = [
    ["Item", "Qty", "Total"],
    ["Widget A", "10", "$45.00"],
    ["Widget B", "3", "$38.97"],
    ["Gadget", "7", "$70.00"],
]
for _label, _style in [
        ("symbol in its own column rejoins, borderless", None),
        ("symbol in its own column rejoins, ruled",
         _TableStyle([("GRID", (0, 0), (-1, -1), 0.5,
                       _colors.black)]))]:
    _pages = extract_pages(_make_pdf([
        _Table(_symbol_source_rows, colWidths=[120, 50, 20, 70],
               style=_style)]), max_pages=10)
    check(_label, _pages[0].tables == [_symbol_rows],
          str(_pages[0].tables))

_own_header_rows = [
    ["Item", "Currency", "Amount"],
    ["Widget A", "USD", "45.00"],
    ["Widget B", "EUR", "38.97"],
    ["Gadget", "USD", "70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_own_header_rows, colWidths=[120, 80, 80])]),
    max_pages=10)
check("currency column with its own header stays split",
      _pages[0].tables == [_own_header_rows], str(_pages[0].tables))

print("== superscript footnote markers ==")


def _marker_cells(rows):
    cells = []
    for row in rows:
        line = []
        for cell in row:
            if "^" in cell:
                host, marker = cell.split("^", 1)
                cell = f"{host}<super>{marker}</super>"
            line.append(_Paragraph(cell, _sheet["BodyText"]))
        cells.append(line)
    return cells


_marker_rows = [
    ["Item", "Qty", "Total¹"],
    ["Widget A²", "10", "$45.00¹"],
    ["Widget B", "3", "$38.97*"],
    ["Gadget", "7³", "12.5%²"],
    ["Gizmo", "2", "$9.99¹²"],
]
_marker_source = [
    ["Item", "Qty", "Total^1"],
    ["Widget A^2", "10", "$45.00^1"],
    ["Widget B", "3", "$38.97^*"],
    ["Gadget", "7^3", "12.5%^2"],
    ["Gizmo", "2", "$9.99^12"],
]
for _label, _style in [
        ("footnote markers stay on their cells, borderless", None),
        ("footnote markers stay on their cells, ruled",
         _TableStyle([("GRID", (0, 0), (-1, -1), 0.5,
                       _colors.black)]))]:
    _pages = extract_pages(_make_pdf([
        _Table(_marker_cells(_marker_source),
               colWidths=[140, 70, 110], style=_style)]),
        max_pages=10)
    check(_label, _pages[0].tables == [_marker_rows],
          str(_pages[0].tables))

_small_style = _ParagraphStyle("smallnote", parent=_sheet["BodyText"],
                               fontSize=8, leading=10)
_pages = extract_pages(_make_pdf([
    _Table(_marker_cells(_marker_source), colWidths=[140, 70, 110]),
    _Spacer(1, 6),
    _Paragraph("1. Includes tax. 2. Restocked in March.",
               _small_style)]), max_pages=10)
check("footnote notes below the table stay out of it",
      _pages[0].tables == [_marker_rows], str(_pages[0].tables))

_code_marker_rows = [
    ["Item", "Qty", "Total¹"],
    ["Widget A", "10", "USD 45.00¹"],
    ["Widget B", "3", "USD 38.97"],
    ["Gadget", "7", "EUR 70.00²"],
]
_pages = extract_pages(_make_pdf([
    _Table(_marker_cells([
        ["Item", "Qty", "Total^1"],
        ["Widget A", "10", "USD 45.00^1"],
        ["Widget B", "3", "USD 38.97"],
        ["Gadget", "7", "EUR 70.00^2"],
    ]), colWidths=[120, 60, 120])]), max_pages=10)
check("footnote markers on code amounts keep one cell",
      _pages[0].tables == [_code_marker_rows],
      str(_pages[0].tables))

_small_column_rows = [
    ["Item", "Qty", "Note"],
    ["Widget A", "10", "restocked"],
    ["Widget B", "3", "clearance"],
    ["Gadget", "7", "seasonal"],
]
_pages = extract_pages(_make_pdf([_Table([
    [_Paragraph(cell, _sheet["BodyText"]) for cell in
     _small_column_rows[0]],
    *[[_Paragraph(row[0], _sheet["BodyText"]),
       _Paragraph(row[1], _sheet["BodyText"]),
       _Paragraph(row[2], _small_style)]
      for row in _small_column_rows[1:]],
], colWidths=[120, 60, 110])]), max_pages=10)
check("smaller-font column on the baseline stays put",
      _pages[0].tables == [_small_column_rows],
      str(_pages[0].tables))

_product_code_rows = [
    ["Item", "Sku", "Total"],
    ["Widget A2", "00123", "$45.00"],
    ["Widget B10", "00456", "$38.97"],
    ["Gadget X9", "00789", "$70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_product_code_rows, colWidths=[120, 80, 80])]),
    max_pages=10)
check("product codes at full size are not markers",
      _pages[0].tables == [_product_code_rows],
      str(_pages[0].tables))

print("== spelled-out dates in the final column ==")
_day_first_rows = [
    ["Event", "Qty", "Date"],
    ["Launch", "10", "12 Jan 2026"],
    ["Review", "3", "20 Feb 2026"],
    ["Audit", "7", "5 Mar 2026"],
    ["Close", "2", "28 Mar 2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_day_first_rows, colWidths=[110, 60, 110])]), max_pages=10)
check("day-first dates clipped by a narrow header keep the table",
      _pages[0].tables == [_day_first_rows], str(_pages[0].tables))

_month_first_rows = [
    ["Event", "Qty", "Date"],
    ["Launch", "10", "Jan 12, 2026"],
    ["Review", "3", "Feb 20, 2026"],
    ["Audit", "7", "Mar 5, 2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_month_first_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("month-first dates in the final column keep the table",
      _pages[0].tables == [_month_first_rows], str(_pages[0].tables))

_mixed_date_rows = [
    ["Event", "Qty", "Date"],
    ["Launch", "10", "2026-01-12"],
    ["Review", "3", "20 Feb 2026"],
    ["Audit", "7", "Mar 5, 2026"],
    ["Close", "2", "2026-03-28"],
]
_pages = extract_pages(_make_pdf([
    _Table(_mixed_date_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("one clipped date among mixed formats comes back whole",
      _pages[0].tables == [_mixed_date_rows], str(_pages[0].tables))

_empty_date_rows = [
    ["Event", "Qty", "Date"],
    ["Launch", "10", "12 Jan 2026"],
    ["Review", "3", ""],
    ["Audit", "7", "5 Mar 2026"],
    ["Close", "2", "28 Mar 2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_empty_date_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("final-column dates with one empty cell keep the table",
      _pages[0].tables == [_empty_date_rows], str(_pages[0].tables))

_percent_space_rows = [
    ["Region", "Qty", "Share"],
    ["North", "10", "12.5 %"],
    ["South", "3", "38.1 %"],
    ["East", "7", "40.0 %"],
]
_pages = extract_pages(_make_pdf([
    _Table(_percent_space_rows, colWidths=[110, 60, 90])]),
    max_pages=10)
check("percentages with a space in the final column keep the table",
      _pages[0].tables == [_percent_space_rows],
      str(_pages[0].tables))

_spaced_negative_rows = [
    ["Item", "Qty", "Net"],
    ["Alpha", "10", "- 1,234.56"],
    ["Beta", "3", "- 38.97"],
    ["Gamma", "7", "- 70.00"],
]
_pages = extract_pages(_make_pdf([
    _Table(_spaced_negative_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("spaced negatives in the final column keep the table",
      _pages[0].tables == [_spaced_negative_rows],
      str(_pages[0].tables))

_month_year_rows = [
    ["Item", "Qty", "Period"],
    ["Alpha", "10", "Jan 2026"],
    ["Beta", "3", "Feb 2026"],
    ["Gamma", "7", "Mar 2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_month_year_rows, colWidths=[110, 60, 90])]), max_pages=10)
check("month and year with no day is not repaired into a table",
      _pages[0].tables == [], str(_pages[0].tables))

_slash_date_rows = [
    ["Event", "Qty", "Date"],
    ["Launch", "10", "01/12/2026"],
    ["Review", "3", "02/20/2026"],
    ["Audit", "7", "03/05/2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_slash_date_rows, colWidths=[110, 60, 90])]), max_pages=10)
check("slash dates in the final column stay as written",
      _pages[0].tables == [_slash_date_rows], str(_pages[0].tables))

print("== ranges split or clipped by extraction ==")
_pct_range_rows = [
    ["Item", "Qty", "Share"],
    ["Alpha", "10", "10 - 15 %"],
    ["Beta", "3", "20 - 25 %"],
    ["Gamma", "7", "5 - 8 %"],
]
_pages = extract_pages(_make_pdf([
    _Table(_pct_range_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("percent ranges in the final column keep the table",
      _pages[0].tables == [_pct_range_rows], str(_pages[0].tables))

_money_range_rows = [
    ["Item", "Price", "Qty"],
    ["Alpha", "$100 - $200", "10"],
    ["Beta", "$300 - $450", "3"],
    ["Gamma", "$50 - $80", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_money_range_rows, colWidths=[110, 120, 60])]),
    max_pages=10)
check("money ranges split into two columns are rejoined",
      _pages[0].tables == [_money_range_rows],
      str(_pages[0].tables))

_iso_range_rows = [
    ["Event", "Period", "Qty"],
    ["Launch", "2026-01-12 - 2026-01-20", "10"],
    ["Review", "2026-02-03 - 2026-02-09", "3"],
    ["Audit", "2026-03-05 - 2026-03-11", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_iso_range_rows, colWidths=[100, 170, 50])]),
    max_pages=10)
check("ISO date ranges split into three columns are rejoined",
      _pages[0].tables == [_iso_range_rows], str(_pages[0].tables))

_date_range_rows = [
    ["Event", "Qty", "Period"],
    ["Launch", "10", "Jan 12, 2026 - Jan 20, 2026"],
    ["Review", "3", "Feb 3, 2026 - Feb 9, 2026"],
    ["Audit", "7", "Mar 5, 2026 - Mar 11, 2026"],
]
_pages = extract_pages(_make_pdf([
    _Table(_date_range_rows, colWidths=[90, 50, 200])]),
    max_pages=10)
check("full date ranges in the final column come back whole",
      _pages[0].tables == [_date_range_rows],
      str(_pages[0].tables))

_partial_range_rows = [
    ["Event", "Qty", "Period"],
    ["Launch", "10", "12 Jan - 20 Jan"],
    ["Review", "3", "3 Feb - 9 Feb"],
    ["Audit", "7", "5 Mar - 11 Mar"],
]
_pages = extract_pages(_make_pdf([
    _Table(_partial_range_rows, colWidths=[110, 60, 120])]),
    max_pages=10)
check("day and month ranges in the final column keep the table",
      _pages[0].tables == [_partial_range_rows],
      str(_pages[0].tables))

_empty_range_rows = [
    ["Item", "Qty", "Share"],
    ["Alpha", "10", "10 - 15 %"],
    ["Beta", "3", ""],
    ["Gamma", "7", "5 - 8 %"],
    ["Delta", "2", "30 - 40 %"],
]
_pages = extract_pages(_make_pdf([
    _Table(_empty_range_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("percent ranges with one empty cell keep the table",
      _pages[0].tables == [_empty_range_rows],
      str(_pages[0].tables))

_bounds_rows = [
    ["Item", "Low", "High"],
    ["Alpha", "100", "200"],
    ["Beta", "300", "450"],
    ["Gamma", "50", "80"],
]
_pages = extract_pages(_make_pdf([
    _Table(_bounds_rows, colWidths=[110, 80, 80])]), max_pages=10)
check("labelled bound columns are not merged into ranges",
      _pages[0].tables == [_bounds_rows], str(_pages[0].tables))

_negative_column_rows = [
    ["Item", "Amount", ""],
    ["Alpha", "100", "-200"],
    ["Beta", "300", "-450"],
    ["Gamma", "50", "-80"],
]
_pages = extract_pages(_make_pdf([
    _Table(_negative_column_rows, colWidths=[110, 80, 80])]),
    max_pages=10)
check("unlabelled negative column is not merged into a range",
      _pages[0].tables == [_negative_column_rows],
      str(_pages[0].tables))

_description_dash_rows = [
    ["Item", "Qty", "Note"],
    ["Alpha", "10", "restocked - March"],
    ["Beta", "3", "clearance - soon"],
    ["Gamma", "7", "seasonal - only"],
]
_pages = extract_pages(_make_pdf([
    _Table(_description_dash_rows, colWidths=[110, 60, 140])]),
    max_pages=10)
check("a dash in a description is not repaired as a range",
      _pages[0].tables == [[row[:2] + [row[2].split()[0]]
                             for row in _description_dash_rows]],
      str(_pages[0].tables))

from src.converter import PageResult as _PageResult  # noqa: E402
from src.converter import to_xlsx as _to_xlsx  # noqa: E402

_range_wb = load_workbook(io.BytesIO(_to_xlsx([
    _PageResult(page_number=1, tables=[_pct_range_rows])])))
_range_ws = _range_wb["Page 1"]
check("xlsx ranges stay text, two values not one number",
      _range_ws["C2"].value == "10 - 15 %"
      and _range_ws["C2"].data_type == "s")

print("== plus-minus values split by extraction ==")
_pm = "\u00b1"
_dec_pm_rows = [
    ["Item", "Mean", "Qty"],
    ["Alpha", f"10.5 {_pm} 0.3", "10"],
    ["Beta", f"20.1 {_pm} 1.2", "3"],
    ["Gamma", f"15.9 {_pm} 0.1", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_dec_pm_rows, colWidths=[110, 110, 60])]),
    max_pages=10)
check("decimal plus-minus split into two columns is rejoined",
      _pages[0].tables == [_dec_pm_rows], str(_pages[0].tables))

_plain_pm_rows = [
    ["Item", "Est", "Qty"],
    ["Alpha", f"100 {_pm} 5", "10"],
    ["Beta", f"200 {_pm} 8", "3"],
    ["Gamma", f"150 {_pm} 3", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_plain_pm_rows, colWidths=[110, 110, 60])]),
    max_pages=10)
check("plain plus-minus split into three columns is rejoined",
      _pages[0].tables == [_plain_pm_rows], str(_pages[0].tables))

_pct_pm_rows = [
    ["Item", "Share", "Qty"],
    ["Alpha", f"10 {_pm} 2 %", "10"],
    ["Beta", f"20 {_pm} 3 %", "3"],
    ["Gamma", f"15 {_pm} 1 %", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_pct_pm_rows, colWidths=[110, 110, 60])]),
    max_pages=10)
check("percent plus-minus with the sign at the end is rejoined",
      _pages[0].tables == [_pct_pm_rows], str(_pages[0].tables))

_code_pm_rows = [
    ["Item", "Price", "Qty"],
    ["Alpha", f"USD 100 {_pm} USD 5", "10"],
    ["Beta", f"USD 200 {_pm} USD 8", "3"],
    ["Gamma", f"USD 150 {_pm} USD 3", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_code_pm_rows, colWidths=[110, 150, 60])]),
    max_pages=10)
check("currency-code plus-minus split into four columns is rejoined",
      _pages[0].tables == [_code_pm_rows], str(_pages[0].tables))

_ascii_pm_rows = [
    ["Item", "Est", "Qty"],
    ["Alpha", "100 +/- 5", "10"],
    ["Beta", "200 +/- 8", "3"],
    ["Gamma", "150 +/- 3", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_ascii_pm_rows, colWidths=[110, 110, 60])]),
    max_pages=10)
check("ascii plus-minus split into three columns is rejoined",
      _pages[0].tables == [_ascii_pm_rows], str(_pages[0].tables))

_final_pm_rows = [
    ["Item", "Qty", "Est"],
    ["Alpha", "10", f"100 {_pm} 5"],
    ["Beta", "3", f"200 {_pm} 8"],
    ["Gamma", "7", f"150 {_pm} 3"],
]
_pages = extract_pages(_make_pdf([
    _Table(_final_pm_rows, colWidths=[110, 60, 50])]),
    max_pages=10)
check("plus-minus values in the final column keep the table",
      _pages[0].tables == [_final_pm_rows], str(_pages[0].tables))

_prefix_pm_rows = [
    ["Item", "Qty", "Err"],
    ["Alpha", "10", f"{_pm} 5 %"],
    ["Beta", "3", f"{_pm} 3 %"],
    ["Gamma", "7", f"{_pm} 1 %"],
]
_pages = extract_pages(_make_pdf([
    _Table(_prefix_pm_rows, colWidths=[110, 60, 40])]),
    max_pages=10)
check("a tolerance alone in the final column comes back whole",
      _pages[0].tables == [_prefix_pm_rows], str(_pages[0].tables))

_empty_pm_rows = [
    ["Item", "Est", "Qty"],
    ["Alpha", f"100 {_pm} 5", "10"],
    ["Beta", "", "3"],
    ["Gamma", f"150 {_pm} 3", "7"],
    ["Delta", f"200 {_pm} 8", "2"],
]
_pages = extract_pages(_make_pdf([
    _Table(_empty_pm_rows, colWidths=[110, 100, 60])]),
    max_pages=10)
check("plus-minus values with one empty cell keep the table",
      _pages[0].tables == [_empty_pm_rows], str(_pages[0].tables))

_mean_error_rows = [
    ["Item", "Mean", "Error"],
    ["Alpha", "100", "5"],
    ["Beta", "200", "8"],
    ["Gamma", "150", "3"],
]
_pages = extract_pages(_make_pdf([
    _Table(_mean_error_rows, colWidths=[110, 80, 80])]),
    max_pages=10)
check("labelled mean and error columns are not merged",
      _pages[0].tables == [_mean_error_rows], str(_pages[0].tables))

_tight_tol_rows = [
    ["Item", "Mean", ""],
    ["Alpha", "100", f"{_pm}5"],
    ["Beta", "200", f"{_pm}8"],
    ["Gamma", "150", f"{_pm}3"],
]
_pages = extract_pages(_make_pdf([
    _Table(_tight_tol_rows, colWidths=[110, 80, 80])]),
    max_pages=10)
check("unlabelled tight tolerance column is not merged",
      _pages[0].tables == [_tight_tol_rows], str(_pages[0].tables))

_pm_wb = load_workbook(io.BytesIO(_to_xlsx([
    _PageResult(page_number=1, tables=[_dec_pm_rows])])))
_pm_ws = _pm_wb["Page 1"]
check("xlsx plus-minus values stay text, two values not one number",
      _pm_ws["B2"].value == f"10.5 {_pm} 0.3"
      and _pm_ws["B2"].data_type == "s")

print("== clock times and time ranges ==")
_ampm_final_rows = [
    ["Item", "Qty", "At"],
    ["Alpha", "10", "9:30 AM"],
    ["Beta", "3", "11:45 AM"],
    ["Gamma", "7", "2:15 PM"],
]
_pages = extract_pages(_make_pdf([
    _Table(_ampm_final_rows, colWidths=[110, 60, 60])]),
    max_pages=10)
check("meridiem in the final column is not dropped",
      _pages[0].tables == [_ampm_final_rows], str(_pages[0].tables))

_range_middle_rows = [
    ["Item", "Window", "Qty"],
    ["Alpha", "9:30 AM - 11:00 AM", "10"],
    ["Beta", "1:00 PM - 2:30 PM", "3"],
    ["Gamma", "3:15 PM - 4:45 PM", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_range_middle_rows, colWidths=[90, 160, 50])]),
    max_pages=10)
check("time range split into three columns is rejoined",
      _pages[0].tables == [_range_middle_rows], str(_pages[0].tables))

_range_24h_rows = [
    ["Item", "Qty", "Window"],
    ["Alpha", "10", "09:30 - 11:00"],
    ["Beta", "3", "13:00 - 14:30"],
    ["Gamma", "7", "15:15 - 16:45"],
]
_pages = extract_pages(_make_pdf([
    _Table(_range_24h_rows, colWidths=[110, 60, 70])]),
    max_pages=10)
check("24-hour range in the final column keeps the table",
      _pages[0].tables == [_range_24h_rows], str(_pages[0].tables))

_start_end_rows = [
    ["Item", "Start", "End"],
    ["Alpha", "9:30 AM", "11:00 AM"],
    ["Beta", "1:00 PM", "2:30 PM"],
    ["Gamma", "3:15 PM", "4:45 PM"],
]
_pages = extract_pages(_make_pdf([
    _Table(_start_end_rows, colWidths=[110, 80, 80])]),
    max_pages=10)
check("labelled start and end columns keep whole times apart",
      _pages[0].tables == [_start_end_rows], str(_pages[0].tables))

_meridiem_labelled_rows = [
    ["Item", "Start", "AM/PM"],
    ["Alpha", "9:30", "AM"],
    ["Beta", "11:45", "AM"],
    ["Gamma", "2:15", "PM"],
]
_pages = extract_pages(_make_pdf([
    _Table(_meridiem_labelled_rows, colWidths=[110, 70, 60])]),
    max_pages=10)
check("meridiem column with its own header is not merged",
      _pages[0].tables == [_meridiem_labelled_rows],
      str(_pages[0].tables))

_time_wb = load_workbook(io.BytesIO(_to_xlsx([
    _PageResult(page_number=1, tables=[_range_middle_rows])])))
_time_ws = _time_wb["Page 1"]
check("xlsx time ranges stay text, two values not one time",
      _time_ws["B2"].value == "9:30 AM - 11:00 AM"
      and _time_ws["B2"].data_type == "s")

print("== typed XLSX cells and formula guard ==")
from datetime import date as _date  # noqa: E402

from src.converter import PageResult, to_csv, to_json, to_tsv, to_xlsx  # noqa: E402

_typed_pages = [PageResult(page_number=1, tables=[[
    ["Item", "2026", "Qty", "Total", "Share", "Date", "Code"],
    ["Widget A", "10", "3", "$1,234.56", "12.5%", "2026-09-01", "00123"],
    ["Refund", "(2)", "-1", "($45.00)", "-3%", "Sep 15, 2026", "09/01/2026"],
    ["Fee", "45-", "1,000", "€99.90", "12 %", "2026-13-01", "1234567890123456"],
    ["=SUM(D2:D4)", "+cmd", "@SUM(D2:D4)", "12,34,567.89", "1/2",
     "10-20", "1,2,3"],
]]), PageResult(page_number=2, text_lines=["=cmd line", "plain text"])]
_twb = load_workbook(io.BytesIO(to_xlsx(_typed_pages)))
_tws = _twb["Page 1"]
check("xlsx quantities and currency are typed numbers",
      _tws["B2"].value == 10 and _tws["C2"].value == 3
      and _tws["D2"].value == 1234.56
      and _tws["D2"].number_format == '"$"#,##0.00'
      and _tws["D4"].value == 99.90
      and _tws["D4"].number_format == '"€"0.00')
check("xlsx accounting and trailing-minus negatives are typed",
      _tws["B3"].value == -2 and _tws["D3"].value == -45.0
      and _tws["B4"].value == -45 and _tws["C4"].value == 1000)
check("xlsx percentages are typed fractions with percent format",
      _tws["E2"].value == 0.125 and _tws["E2"].number_format == "0.0%"
      and _tws["E3"].value == -0.03 and _tws["E4"].value == 0.12)
check("xlsx unambiguous dates are typed, ambiguous ones stay text",
      _tws["F2"].value == _date(2026, 9, 1) or str(_tws["F2"].value).startswith("2026-09-01"))
check("xlsx month-name date typed, slash and invalid dates stay text",
      str(_tws["F3"].value).startswith("2026-09-15")
      and _tws["G3"].value == "09/01/2026"
      and _tws["F4"].value == "2026-13-01")
check("xlsx identifiers and non-numbers stay text",
      _tws["G2"].value == "00123"
      and _tws["G4"].value == "1234567890123456"
      and _tws["E5"].value == "1/2" and _tws["F5"].value == "10-20"
      and _tws["G5"].value == "1,2,3")
check("xlsx header year stays a text label",
      _tws["B1"].value == "2026" and _tws["B1"].data_type == "s")
check("xlsx indian-grouped amount is typed",
      _tws["D5"].value == 1234567.89)
check("xlsx formula-like cells are inert text, not formulas",
      _tws["A5"].value == "=SUM(D2:D4)" and _tws["A5"].data_type == "s"
      and _tws["B5"].data_type == "s" and _tws["C5"].data_type == "s"
      and _twb["Page 2"]["A1"].value == "=cmd line"
      and _twb["Page 2"]["A1"].data_type == "s")
_csv_text = to_csv(_typed_pages).decode("utf-8")
check("csv formula-like cells are quoted, signed numbers untouched",
      "'=SUM(D2:D4)" in _csv_text and "'+cmd" in _csv_text
      and "'=cmd line" in _csv_text and ",-1," in _csv_text
      and "$1,234.56" in _csv_text)
_tsv_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Note", "Qty"],
    ["Widget, A", "two\twords", "10"],
    ["=SUM(C2:C3)", "line one\nline two", "-1"],
]])]
_tsv_text = to_tsv(_tsv_pages).decode("utf-8")
check("tsv keeps commas bare, quotes tabs and newlines, guards formulas",
      "Widget, A\t\"two\twords\"\t10" in _tsv_text
      and "'=SUM(C2:C3)\t\"line one\nline two\"\t-1" in _tsv_text)
check("json keeps extracted strings verbatim",
      json.loads(to_json(_typed_pages))["pages"][0]["tables"][0][1][3]
      == "$1,234.56")
_continued_pages = [
    PageResult(page_number=1, tables=[_long_rows]),
    PageResult(page_number=2, tables=[],
               text_lines=["Item Qty Total", "Item35 35 $35.00"],
               continued_from=1),
]
_cwb = load_workbook(io.BytesIO(to_xlsx(_continued_pages)))
check("xlsx continuation page points at the stitched sheet",
      _cwb["Page 1"].max_row == len(_long_rows)
      and "continued from page 1" in _cwb["Page 2"]["A1"].value)
check("tsv marks the continuation page, header once",
      to_tsv(_continued_pages).decode("utf-8").count("Item\tQty\tTotal") == 1
      and "# Page 2 (table continued from page 1)"
      in to_tsv(_continued_pages).decode("utf-8"))
check("csv and json mark the continuation page, header once",
      to_csv(_continued_pages).decode("utf-8").count("Item,Qty,Total") == 1
      and "# Page 2 (table continued from page 1)"
      in to_csv(_continued_pages).decode("utf-8")
      and json.loads(to_json(_continued_pages))["pages"][1]
      ["continued_from"] == 1)
_sample_pages = extract_pages(
    (Path(__file__).parent.parent / "examples"
     / "sample_invoice.pdf").read_bytes(), max_pages=10)
_swb = load_workbook(io.BytesIO(to_xlsx(_sample_pages)))
_totals = [_swb["Page 1"][f"D{r}"].value for r in (2, 3, 4)]
check("xlsx sample totals sum like a spreadsheet",
      all(isinstance(v, (int, float)) for v in _totals)
      and abs(sum(_totals) - 108.97) < 1e-9, str(_totals))
_code_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Total"],
    ["Widget A", "USD 1,234.56"],
    ["Refund", "(USD 5.00)"],
    ["Widget B", "38.97 EUR"],
    ["Gadget", "Rs. 70.00"],
    ["Gizmo", "₹9.99"],
    ["Mystery", "ABC 45"],
    ["Sku", "USD123"],
]])]
_cws = load_workbook(io.BytesIO(to_xlsx(_code_pages)))["Page 1"]
check("xlsx currency-code amounts are typed with the code shown",
      _cws["B2"].value == 1234.56
      and _cws["B2"].number_format == '"USD" #,##0.00'
      and _cws["B3"].value == -5.0
      and _cws["B4"].value == 38.97
      and _cws["B4"].number_format == '0.00 "EUR"'
      and _cws["B5"].value == 70.0 and _cws["B6"].value == 9.99)
check("xlsx unknown codes and product codes stay text",
      _cws["B7"].value == "ABC 45" and _cws["B8"].value == "USD123")
_marker_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Total", "Share", "Qty"],
    ["Widget A", "$45.00¹", "12.5%²", "7³"],
    ["Widget B", "USD 38.97*", "3.0%", "10⁶"],
]])]
_mws = load_workbook(io.BytesIO(to_xlsx(_marker_pages)))["Page 1"]
check("xlsx amounts with footnote markers type, marker shown",
      _mws["B2"].value == 45.0
      and _mws["B2"].number_format == '"$"0.00"¹"'
      and _mws["B3"].value == 38.97
      and _mws["B3"].number_format == '"USD" 0.00"*"'
      and _mws["C2"].value == 0.125
      and _mws["C2"].number_format == '0.0%"²"')
check("xlsx plain integers with markers stay text",
      _mws["D2"].value == "7³" and _mws["D3"].value == "10⁶")

from datetime import time as _clock_time  # noqa: E402

_clock_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Start", "At", "Note"],
    ["Alpha", "9:30 AM", "14:45", "9:30"],
    ["Beta", "12:00 PM", "9:30:15 AM", "3:1"],
    ["Gamma", "12:30 AM", "2:15 p.m.", "25:00"],
    ["Delta", "9:30 PM¹", "00:30", "13:00 PM"],
]])]
_cws2 = load_workbook(io.BytesIO(to_xlsx(_clock_pages)))["Page 1"]
check("xlsx meridiem and 24-hour times are typed times",
      _cws2["B2"].value == _clock_time(9, 30)
      and _cws2["B2"].number_format == "h:mm AM/PM"
      and _cws2["C2"].value == _clock_time(14, 45)
      and _cws2["C2"].number_format == "hh:mm"
      and _cws2["B3"].value == _clock_time(12, 0)
      and _cws2["B4"].value == _clock_time(0, 30)
      and _cws2["C4"].value == _clock_time(14, 15)
      and _cws2["C5"].value == _clock_time(0, 30))
check("xlsx times with seconds and markers type, marker shown",
      _cws2["C3"].value == _clock_time(9, 30, 15)
      and _cws2["C3"].number_format == "h:mm:ss AM/PM"
      and _cws2["B5"].value == _clock_time(21, 30)
      and _cws2["B5"].number_format == 'h:mm AM/PM"¹"')
check("xlsx bare, ratio, and invalid times stay text",
      _cws2["D2"].value == "9:30" and _cws2["D3"].value == "3:1"
      and _cws2["D4"].value == "25:00"
      and _cws2["D5"].value == "13:00 PM")

print("== measurements with units ==")
_kg_final_rows = [
    ["Item", "Qty", "Wt"],
    ["Alpha", "10", "12.5 kg"],
    ["Beta", "3", "8.0 kg"],
    ["Gamma", "7", "20.25 kg"],
]
_pages = extract_pages(_make_pdf([
    _Table(_kg_final_rows, colWidths=[110, 60, 45])]),
    max_pages=10)
check("unit in the final column is not clipped mid-unit",
      _pages[0].tables == [_kg_final_rows], str(_pages[0].tables))

_mixed_final_rows = [
    ["Item", "Qty", "Wt"],
    ["Alpha", "10", "12.5 kg"],
    ["Beta", "3", "27.5 lb"],
    ["Gamma", "7", "500 g"],
]
_pages = extract_pages(_make_pdf([
    _Table(_mixed_final_rows, colWidths=[110, 60, 45])]),
    max_pages=10)
check("unit wholly past the table edge is not dropped",
      _pages[0].tables == [_mixed_final_rows],
      str(_pages[0].tables))

_unit_column_rows = [
    ["Item", "Wt", ""],
    ["Alpha", "12.5", "kg"],
    ["Beta", "8.0", "kg"],
    ["Gamma", "20.25", "kg"],
]
_pages = extract_pages(_make_pdf([
    _Table(_unit_column_rows, colWidths=[110, 70, 50])]),
    max_pages=10)
check("unit aligned in a column of its own rejoins its value",
      _pages[0].tables == [[row[:2] if index == 0
                             else [row[0], row[1] + " " + row[2]]
                             for index, row in
                             enumerate(_unit_column_rows)]],
      str(_pages[0].tables))

_unit_labelled_rows = [
    ["Item", "Wt", "Unit"],
    ["Alpha", "12.5", "kg"],
    ["Beta", "8.0", "kg"],
    ["Gamma", "20.25", "kg"],
]
_pages = extract_pages(_make_pdf([
    _Table(_unit_labelled_rows, colWidths=[110, 70, 60])]),
    max_pages=10)
check("unit column with its own header is not merged",
      _pages[0].tables == [_unit_labelled_rows],
      str(_pages[0].tables))

_unit_range_rows = [
    ["Item", "Wt", "Qty"],
    ["Alpha", "10 kg - 15 kg", "10"],
    ["Beta", "8 kg - 12 kg", "3"],
    ["Gamma", "20 kg - 25 kg", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_unit_range_rows, colWidths=[90, 150, 50])]),
    max_pages=10)
check("range carrying both units is rejoined whole",
      _pages[0].tables == [_unit_range_rows],
      str(_pages[0].tables))

_unit_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Wt", "Use", "Note"],
    ["Alpha", "12.5 kg", "1,200 kWh", "12 blargs"],
    ["Beta", "8.0kg", "-5 °C", "10 m"],
    ["Gamma", "500 ml", "60 mph", "72 F"],
    ["Delta", "12.5 kg¹", "10 - 15 kg", "007 kg"],
]])]
_uws = load_workbook(io.BytesIO(to_xlsx(_unit_pages)))["Page 1"]
check("xlsx measurements are typed with the unit shown",
      _uws["B2"].value == 12.5
      and _uws["B2"].number_format == '0.0" kg"'
      and _uws["C2"].value == 1200
      and _uws["C2"].number_format == '#,##0" kWh"'
      and _uws["B3"].value == 8.0
      and _uws["B3"].number_format == '0.0"kg"'
      and _uws["C3"].value == -5
      and _uws["C3"].number_format == '0" °C"'
      and _uws["B4"].value == 500
      and _uws["C4"].value == 60)
check("xlsx measurement with a footnote marker types, marker shown",
      _uws["B5"].value == 12.5
      and _uws["B5"].number_format == '0.0" kg""¹"')
check("xlsx unknown units, bare letters, and ranges stay text",
      _uws["D2"].value == "12 blargs"
      and _uws["D3"].value == "10 m"
      and _uws["D4"].value == "72 F"
      and _uws["D5"].value == "007 kg"
      and _uws["C5"].value == "10 - 15 kg"
      and _uws["C5"].data_type == "s")

print("== dimensions ==")
_cm_final_rows = [
    ["Item", "Qty", "Size"],
    ["Alpha", "10", "10 x 20 cm"],
    ["Beta", "3", "8 x 12 cm"],
    ["Gamma", "7", "20 x 25 cm"],
]
_pages = extract_pages(_make_pdf([
    _Table(_cm_final_rows, colWidths=[110, 60, 70])]),
    max_pages=10)
check("dimension in the final column is not clipped",
      _pages[0].tables == [_cm_final_rows], str(_pages[0].tables))

_res_final_rows = [
    ["Item", "Qty", "Res"],
    ["Alpha", "10", "1920 x 1080"],
    ["Beta", "3", "1280 x 720"],
    ["Gamma", "7", "3840 x 2160"],
]
_pages = extract_pages(_make_pdf([
    _Table(_res_final_rows, colWidths=[110, 60, 80])]),
    max_pages=10)
check("plain resolution split into columns is rejoined",
      _pages[0].tables == [_res_final_rows],
      str(_pages[0].tables))

_token_column_rows = [
    ["Item", "Size", "", "", "", "Qty"],
    ["Alpha", "10", "x", "20", "cm", "10"],
    ["Beta", "8", "x", "12", "cm", "3"],
    ["Gamma", "20", "x", "25", "cm", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_token_column_rows,
           colWidths=[80, 40, 25, 40, 40, 50])]),
    max_pages=10)
check("dimension aligned token by token rejoins into one cell",
      _pages[0].tables == [[
          ["Item", "Size", "Qty"],
          ["Alpha", "10 x 20 cm", "10"],
          ["Beta", "8 x 12 cm", "3"],
          ["Gamma", "20 x 25 cm", "7"]]],
      str(_pages[0].tables))

_fraction_final_rows = [
    ["Item", "Qty", "Size"],
    ["Alpha", "10", "8 1/2 x 11 in"],
    ["Beta", "3", "5 1/2 x 8 1/2 in"],
    ["Gamma", "7", "11 x 17 in"],
]
_pages = extract_pages(_make_pdf([
    _Table(_fraction_final_rows, colWidths=[110, 60, 90])]),
    max_pages=10)
check("mixed-fraction dimension in the final column is whole",
      _pages[0].tables == [_fraction_final_rows],
      str(_pages[0].tables))

_labelled_rows = [
    ["Item", "Width", "Depth"],
    ["Alpha", "10", "20"],
    ["Beta", "8", "12"],
    ["Gamma", "20", "25"],
]
_pages = extract_pages(_make_pdf([
    _Table(_labelled_rows, colWidths=[110, 70, 70])]),
    max_pages=10)
check("labelled width and depth columns are not merged",
      _pages[0].tables == [_labelled_rows],
      str(_pages[0].tables))

_dim_pages = [PageResult(page_number=1, tables=[[
    ["Item", "Size", "Width", "Note"],
    ["Alpha", "10 x 20 cm", "1080 px", "small x large"],
    ["Beta", "1920 x 1080", "720 px", "10 x 20 blargs"],
]])]
_dws = load_workbook(io.BytesIO(to_xlsx(_dim_pages)))["Page 1"]
check("xlsx dimensions and word sizes stay text, pixels type",
      _dws["B2"].value == "10 x 20 cm"
      and _dws["B2"].data_type == "s"
      and _dws["B3"].value == "1920 x 1080"
      and _dws["C2"].value == 1080
      and _dws["C2"].number_format == '0" px"'
      and _dws["D2"].value == "small x large"
      and _dws["D3"].value == "10 x 20 blargs")

print("== phone numbers ==")
_paren_final_rows = [
    ["Name", "Qty", "Phone"],
    ["Alpha", "10", "(415) 555-0132"],
    ["Beta", "3", "(212) 555-0147"],
    ["Gamma", "7", "(312) 555-0198"],
]
_pages = extract_pages(_make_pdf([
    _Table(_paren_final_rows, colWidths=[110, 60, 70])]),
    max_pages=10)
check("parenthesised phone in the final column is not lost",
      _pages[0].tables == [_paren_final_rows],
      str(_pages[0].tables))

_spaced_middle_rows = [
    ["Name", "Phone", "Qty"],
    ["Alpha", "415 555 0132", "10"],
    ["Beta", "212 555 0147", "3"],
    ["Gamma", "312 555 0198", "7"],
]
_token_phone_rows = [
    ["Name", "Phone", "", "", "Qty"],
    ["Alpha", "415", "555", "0132", "10"],
    ["Beta", "212", "555", "0147", "3"],
    ["Gamma", "312", "555", "0198", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_token_phone_rows,
           colWidths=[80, 45, 45, 50, 50])]),
    max_pages=10)
check("phone aligned group by group rejoins into one cell",
      _pages[0].tables == [_spaced_middle_rows],
      str(_pages[0].tables))

_uk_final_rows = [
    ["Name", "Qty", "Phone"],
    ["Alpha", "10", "+44 20 7946 0958"],
    ["Beta", "3", "+44 20 7946 0301"],
    ["Gamma", "7", "+44 161 496 0123"],
]
_pages = extract_pages(_make_pdf([
    _Table(_uk_final_rows, colWidths=[110, 60, 80])]),
    max_pages=10)
check("international phone in the final column is whole",
      _pages[0].tables == [_uk_final_rows],
      str(_pages[0].tables))

_ext_final_rows = [
    ["Name", "Qty", "Phone"],
    ["Alpha", "10", "415-555-0132 ext. 123"],
    ["Beta", "3", "212-555-0147 ext. 45"],
    ["Gamma", "7", "312-555-0198 ext. 9"],
]
_pages = extract_pages(_make_pdf([
    _Table(_ext_final_rows, colWidths=[110, 60, 90])]),
    max_pages=10)
check("phone extension in the final column is rejoined",
      _pages[0].tables == [_ext_final_rows],
      str(_pages[0].tables))

_labelled_phone_rows = [
    ["Name", "Area", "Number"],
    ["Alpha", "415", "555-0132"],
    ["Beta", "212", "555-0147"],
    ["Gamma", "312", "555-0198"],
]
_pages = extract_pages(_make_pdf([
    _Table(_labelled_phone_rows, colWidths=[110, 70, 90])]),
    max_pages=10)
check("labelled area and number columns are not merged",
      _pages[0].tables == [_labelled_phone_rows],
      str(_pages[0].tables))

_phone_pages = [PageResult(page_number=1, tables=[[
    ["Name", "Phone", "Ref", "Note"],
    ["Alpha", "(415) 555-0132", "1234 5678 9012", "415 555"],
    ["Beta", "+44 20 7946 0958", "020 7946 0958", "555-0132"],
]])]
_pws = load_workbook(io.BytesIO(to_xlsx(_phone_pages)))["Page 1"]
check("xlsx phone numbers and references stay text",
      _pws["B2"].value == "(415) 555-0132"
      and _pws["B2"].data_type == "s"
      and _pws["B3"].value == "+44 20 7946 0958"
      and _pws["B3"].data_type == "s"
      and _pws["C2"].value == "1234 5678 9012"
      and _pws["C3"].value == "020 7946 0958"
      and _pws["D2"].value == "415 555"
      and _pws["D3"].value == "555-0132")

print("== coordinates ==")
_decimal_final_rows = [
    ["Name", "Qty", "Coords"],
    ["Alpha", "10", "40.7128, -74.0060"],
    ["Beta", "3", "34.0522, -118.2437"],
    ["Gamma", "7", "-33.8688, 151.2093"],
]
_pages = extract_pages(_make_pdf([
    _Table(_decimal_final_rows, colWidths=[110, 60, 90])]),
    max_pages=10)
check("decimal coordinates in the final column are not split",
      _pages[0].tables == [_decimal_final_rows],
      str(_pages[0].tables))

_hemi_middle_rows = [
    ["Name", "Coords", "Qty"],
    ["Alpha", "40.7128 N, 74.0060 W", "10"],
    ["Beta", "34.0522 N, 118.2437 W", "3"],
    ["Gamma", "33.8688 S, 151.2093 E", "7"],
]
_token_coord_rows = [
    ["Name", "Coords", "", "", "", "Qty"],
    ["Alpha", "40.7128", "N,", "74.0060", "W", "10"],
    ["Beta", "34.0522", "N,", "118.2437", "W", "3"],
    ["Gamma", "33.8688", "S,", "151.2093", "E", "7"],
]
_pages = extract_pages(_make_pdf([
    _Table(_token_coord_rows,
           colWidths=[70, 60, 35, 65, 30, 45])]),
    max_pages=10)
check("coordinates aligned token by token rejoin into one cell",
      _pages[0].tables == [_hemi_middle_rows],
      str(_pages[0].tables))

_hemi_final_rows = [
    ["Name", "Qty", "Coords"],
    ["Alpha", "10", "40.7128 N, 74.0060 W"],
    ["Beta", "3", "34.0522 N, 118.2437 W"],
    ["Gamma", "7", "33.8688 S, 151.2093 E"],
]
_pages = extract_pages(_make_pdf([
    _Table(_hemi_final_rows, colWidths=[110, 60, 110])]),
    max_pages=10)
check("hemisphere letter in the final column is not dropped",
      _pages[0].tables == [_hemi_final_rows],
      str(_pages[0].tables))

_dms_final_rows = [
    ["Name", "Qty", "Coords"],
    ["Alpha", "10", "40° 42' 46\" N, 74° 0' 22\" W"],
    ["Beta", "3", "34° 3' 8\" N, 118° 14' 37\" W"],
    ["Gamma", "7", "51° 30' 26\" N, 0° 7' 39\" W"],
]
_pages = extract_pages(_make_pdf([
    _Table(_dms_final_rows, colWidths=[110, 60, 150])]),
    max_pages=10)
check("degrees minutes seconds in the final column are whole",
      _pages[0].tables == [_dms_final_rows],
      str(_pages[0].tables))

_labelled_coord_rows = [
    ["Name", "Lat", "Lon"],
    ["Alpha", "40.7128", "-74.0060"],
    ["Beta", "34.0522", "-118.2437"],
    ["Gamma", "-33.8688", "151.2093"],
]
_pages = extract_pages(_make_pdf([
    _Table(_labelled_coord_rows, colWidths=[110, 80, 90])]),
    max_pages=10)
check("labelled latitude and longitude columns are not merged",
      _pages[0].tables == [_labelled_coord_rows],
      str(_pages[0].tables))

_coord_pages = [PageResult(page_number=1, tables=[[
    ["Name", "Coords", "Pair", "Note"],
    ["Alpha", "40.7128, -74.0060", "40, 74", "140.7128, -74.0060"],
    ["Beta", "40.7128 N, 74.0060 W", "40.7, -74.0",
     "-74.0060, 40.7128"],
]])]
_cws = load_workbook(io.BytesIO(to_xlsx(_coord_pages)))["Page 1"]
check("xlsx coordinate pairs and number pairs stay text",
      _cws["B2"].value == "40.7128, -74.0060"
      and _cws["B2"].data_type == "s"
      and _cws["B3"].value == "40.7128 N, 74.0060 W"
      and _cws["C2"].value == "40, 74"
      and _cws["C3"].value == "40.7, -74.0"
      and _cws["D2"].value == "140.7128, -74.0060"
      and _cws["D3"].value == "-74.0060, 40.7128")

print(f"\nALL {len(passed)} CHECKS PASSED")
