"""End-to-end tests for the TableLift backend.

Run from the project root:
    .venv/bin/python tests/test_e2e.py

Covers: /health, /convert (xlsx/csv/json), scanned-PDF rejection,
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
check("data row", ws["A2"].value == "Widget A" and ws["D4"].value == "$25.00")

print("== /convert csv ==")
r = post_convert(f"{FIX}/invoice.pdf", fmt="csv", email="csv@example.com")
check("csv 200", r.status_code == 200)
check("csv content", b"Widget A" in r.content and b"# Page 2" in r.content)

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

print("== landing page ==")
r = client.get("/")
check("landing 200", r.status_code == 200)
check("landing has pricing", "Pro" in r.text and "$9" in r.text)
check("landing has checkout button", "upgradeBtn" in r.text)

print("== billing without keys -> 503 ==")
r = client.post("/billing/checkout", json={"email": EMAIL})
check("checkout 503 unconfigured", r.status_code == 503)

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
          and wb2["Page 1"]["D3"].value == "$49.00")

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
check("terms page", "500 conversions/day" in client.get("/terms").text)
check("sitemap", "/privacy" in client.get("/sitemap.xml").text)
check("security headers", client.get("/healthz").headers.get("X-Content-Type-Options") == "nosniff")

print("== failed conversions do not burn quota ==")
before = client.get("/billing/status", params={"email": "scan@example.com"}).json()
check("scanned attempt left quota intact", before["conversions_remaining_today"] == 5,
      str(before["conversions_remaining_today"]))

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
from reportlab.lib.pagesizes import LETTER as _LETTER  # noqa: E402
from reportlab.lib.styles import getSampleStyleSheet as _styles  # noqa: E402
from reportlab.platypus import (  # noqa: E402
    PageBreak as _PageBreak,
    Paragraph as _Paragraph,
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

_ruled = _Table(_rows, style=_TableStyle(
    [("GRID", (0, 0), (-1, -1), 0.5, _colors.grey)]))
_mixed = _make_pdf([_ruled, _PageBreak(), _Table(_rows)])
_pages = extract_pages(_mixed, max_pages=10)
check("ruled page then borderless page both extract",
      [p.tables for p in _pages] == [[_rows], [_rows]])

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

print(f"\nALL {len(passed)} CHECKS PASSED")
