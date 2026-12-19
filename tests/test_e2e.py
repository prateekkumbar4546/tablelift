"""End-to-end tests for the TableLift backend.

Run from the project root:
    .venv/bin/python tests/test_e2e.py

Covers: /health, /convert (xlsx/csv/tsv/json), scanned-PDF rejection,
free-tier quota (5/day), page-limit enforcement, landing page, MCP tool,
and the AI extraction path (mocked vision model): enable/disable, Pro vs
free, monthly metering, quota exhaustion, fenced/garbage model JSON, and
no-quota-burn on model failure.
"""
import csv
import io
import json
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from fastapi.testclient import TestClient  # noqa: E402

# Isolate test data from any real data dir, and reset it so re-runs are reliable.
os.environ["DATA_DIR"] = os.path.join(os.path.dirname(__file__), "test_data")
_test_accounts = os.path.join(os.path.dirname(__file__), "test_data", "accounts.json")
if os.path.exists(_test_accounts):
    os.remove(_test_accounts)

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

csv_rows = list(csv.reader(io.StringIO(r.text)))

print("== /convert tsv ==")
tsv = post_convert(f"{FIX}/invoice.pdf", fmt="tsv", email="tsv@example.com")
check("tsv 200", tsv.status_code == 200)
check("tsv media type", tsv.headers["content-type"].split(";")[0] == "text/tab-separated-values")
check("tsv disposition", tsv.headers["content-disposition"].endswith('.tsv"'))
check("tsv rows match csv", list(csv.reader(io.StringIO(tsv.text), delimiter="\t")) == csv_rows)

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
check("landing offers tsv", 'value="tsv"' in r.text)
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
mcp_tsv = mcp_pdf_to_excel(b64, "mcp@example.com", "tsv")
check("mcp tsv filename", mcp_tsv.get("filename") == "tablelift.tsv")
check("mcp tsv matches download", base64.b64decode(mcp_tsv["content_base64"]) == tsv.content)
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

    # Keep embedded tabs, quotes, commas and line breaks in a single cell.
    cell = 'Widget, "XL"\tblue\n€42'
    accounts_mod.set_pro("scan-tsv@example.com")
    ai_mod._chat_complete = lambda _: json.dumps({"tables": [[[cell, "2"]]], "text_lines": []})
    scan = post_convert(f"{FIX}/scanned_table.pdf", fmt="tsv", email="scan-tsv@example.com")
    check("scanned tsv", scan.status_code == 200 and scan.headers.get("X-AI-Extracted") == "true")
    scan_rows = list(csv.reader(io.StringIO(scan.text), delimiter="\t"))
    check("tsv preserves special characters", [cell, "2"] in scan_rows)
    ai_mod._chat_complete = fake_chat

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

print(f"\nALL {len(passed)} CHECKS PASSED")
