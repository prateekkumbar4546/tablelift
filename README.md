# TableLift — PDF tables to clean Excel

Turn PDF tables into clean Excel workbooks. Upload a text-based PDF — an
invoice, a report, a bank statement — and get back a `.xlsx` with one sheet
per page, tables extracted automatically, headers highlighted, columns
auto-sized. CSV, TSV, and JSON output are also available.

TableLift is a small FastAPI service with a web upload form, plus a ChatGPT
plugin (MCP) that exposes the same conversion as a `pdf_to_excel` tool.
Scanned / image-only PDFs can be handled by an optional AI extraction path
when a vision model is configured; otherwise they are rejected with a clear
message instead of a silent bad result.

**Status:** v0.2.0, working locally, 70/70 end-to-end checks passing
(see [Test](#test) below). Not yet deployed — there is no hosted demo yet,
and `plugin/mcp.json` still points at a placeholder domain until the backend
has a public HTTPS URL.

**Working product name:** `tablelift` (kebab-case). Changeable — rename the
`name` in `plugin/plugin.json`, the FastMCP name in `src/pdf_tool.py`, and the
`title` in `src/main.py`.

## Quick start

```bash
git clone https://github.com/<owner>/tablelift.git
cd tablelift
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
cp .env.example .env   # optional for local dev; billing stays disabled until keys are set
.venv/bin/uvicorn src.main:app --reload --port 8000
```

Open http://localhost:8000 and upload a PDF, or convert from the terminal:

```bash
curl -F "file=@tests/fixtures/invoice.pdf" -F "email=you@example.com" \
  "http://localhost:8000/convert?output_format=xlsx" -o out.xlsx
```

Free tier: 5 conversions/day, up to 10 pages per file. Pro ($9/mo, via
Stripe on the website): 500 conversions/day, up to 200 pages per file.
See [Tiers](#tiers-enforced-identically-by-the-api-and-the-mcp-tool) below.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). License: MIT — see
[LICENSE](LICENSE). Please never commit secrets; keys live in `.env` only.

The ChatGPT plugin is free to use within the free tier; recurring
revenue comes from the **Pro subscription ($9/mo)**
billed on this site via Stripe. OpenAI's rules prohibit showing plans, upsells,
or checkout links *inside* ChatGPT — the plugin only ever delivers the free
conversion. Users subscribe on the website, then sign in inside ChatGPT.

## File tree

```
pdf-to-excel/
├── README.md                 # this file
├── requirements.txt
├── .env.example              # copy to .env; all secrets live here, never in code
├── .venv/                    # local virtualenv (not committed)
├── data/                     # runtime: accounts.json (usage/quota records)
├── src/
│   ├── main.py               # FastAPI: /health, /convert, landing page, /billing/*, mounts /mcp
│   ├── converter.py          # PDF -> tables -> xlsx/csv/tsv/json; scanned-PDF detection
│   ├── ai_extractor.py       # NEW: scanned-PDF pages -> vision model -> PageResults
│   ├── accounts.py           # email-based accounts; free/pro tiers + quota enforcement
│   ├── stripe_billing.py     # Stripe wiring (keys from env only)
│   ├── pdf_tool.py           # MCP `pdf_to_excel` tool (shared by stdio server + HTTP app)
│   ├── mcp_server.py         # stdio MCP server for local testing
│   └── templates/index.html  # landing page: hero, how-it-works, pricing, upload form
├── plugin/                   # ChatGPT plugin package (Agent Plugins spec)
│   ├── plugin.json           # name, problem-first description, extensions.com.openai
│   ├── skills/tablelift/SKILL.md   # agent workflow; contains the no-upsell rules
│   └── mcp.json              # MCP server URL (placeholder until you have a domain)
└── tests/
    ├── make_test_pdf.py      # generates tests/fixtures/*.pdf
    ├── fixtures/             # invoice.pdf (2pp, 2 tables), blank.pdf (no text)
    └── test_e2e.py           # 70 end-to-end checks
```

## Run locally

```bash
cd ~/workspace/projects/pdf-to-excel
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
cp .env.example .env   # optional for local dev; billing stays disabled until keys are set
.venv/bin/uvicorn src.main:app --reload --port 8000
```

Open http://localhost:8000 — landing page with an upload form.
`POST /convert` with multipart `file` + `email` field (or `X-Account-Email`
header), `?output_format=xlsx|csv|tsv|json`.

Use `output_format=tsv` for a UTF-8, tab-separated download. It keeps the
same rows and page/table markers as CSV. Fields containing tabs, quotes,
or line breaks are quoted. The MCP tool accepts `output_format="tsv"` too.

## Test

```bash
.venv/bin/python tests/make_test_pdf.py   # (re)generate fixtures
.venv/bin/python tests/test_e2e.py        # 70 checks: health, convert xlsx/csv/tsv/json,
                                          # scanned-PDF 422, 5/day quota -> 429 on 6th,
                                          # landing page, billing 503 without keys, MCP tool,
                                          # AI extraction path (mocked vision model)
```

## Tiers (enforced identically by the API and the MCP tool)

|                | Free | Pro ($9/mo) |
|---|---|---|
| Conversions/day | 5 | 500 |
| Max pages/file  | 10 | 200 |
| Formats | xlsx, csv, tsv, json | xlsx, csv, tsv, json |
| AI extraction (scanned PDFs) | — | 200 pages/month included |

## AI extraction for scanned PDFs (v0.2.0)

Text-based PDFs take the free deterministic path. When a PDF has no
extractable text, the backend falls back to AI extraction **iff**
`AI_API_KEY` and `AI_MODEL` are set — otherwise the old 422 rejection stands.

How it works: each page is rendered to PNG (PyMuPDF) and sent to a
vision-capable model through any OpenAI-compatible chat-completions endpoint
(OpenRouter, Together, …). The model returns strict JSON tables, which flow
through the same xlsx/csv/tsv/json writers as the text path. Responses carry
`X-AI-Extracted: true`; the MCP tool returns `ai_extracted: true`.

Metering (all env-configurable, no code changes to reprice):
- Included monthly AI pages: `AI_PRO_MONTHLY_PAGES` (default 200),
  `AI_FREE_MONTHLY_PAGES` (default 0 — free tier gets no AI pages).
- Overage: `AI_OVERAGE_MODE=block` (default) refuses pages past the allowance
  with 402; `meter` allows them and counts them at `AI_OVERAGE_USD_PER_PAGE`
  (default $0.02) — visible in `/billing/status` as `ai_overage_usd_accrued`.
- Failed model calls never burn quota: usage is recorded only after a
  successful extraction.
- Per-file hard cap: `AI_MAX_PAGES_PER_FILE` (default 25) — vision calls are
  the expensive part.

Cost reality check: ~$0.01/page at current hosted vision pricing (~3k tokens
in, ~1.5k out). At the default metering, 200 included pages cost ~$2 of the
$9 Pro subscription; overage at $0.02/page keeps ~50% margin.

Remaining TODOs before this earns real money:
- Stripe **usage-based billing** for metered overage (currently counted, not
  charged — wire `stripe_billing.py` to report `ai_overage` monthly).
- **PyMuPDF is AGPL-licensed.** Fine while you comply (offer the source), but
  for a commercial SaaS consider swapping the renderer (e.g. a commercial
  PDF library) before scale.
- Real auth (Clerk/Auth0) still pending — same v1 caveat as the base product.

## How the ChatGPT plugin works

1. `src/pdf_tool.py` defines the `pdf_to_excel` MCP tool (base64 PDF in,
   file out, quota enforced per email).
2. `src/main.py` mounts it at `/mcp` over streamable HTTP — that's the URL the
   plugin calls in production: `https://YOUR-DOMAIN.example/mcp`.
3. `plugin/` is the Agent Plugins package: `plugin.json` (kebab-case name,
   problem-first description), `skills/tablelift/SKILL.md` (the agent
   workflow), `mcp.json` (server URL).

## Test in ChatGPT developer mode (before submission)

1. Deploy the backend to your public HTTPS domain (see below).
2. In ChatGPT: Settings → Security and login → enable **Developer mode**.
3. Plugins page → **+** → register your MCP server URL (`https://your-domain/mcp`).
4. Copy the issued `plugin_asdk_app...` technical ID into the plugin manifest
   as required by the docs; install via a personal marketplace
   (`~/.agents/plugins/marketplace.json`) or repo marketplace.
5. In chat, upload a PDF and ask "convert this PDF to Excel" — the skill
   should fire and return the workbook.

## Domain verification

When you register the production MCP URL, the OpenAI portal issues a
challenge token. Paste it into `.env` as `OPENAI_APPS_CHALLENGE_TOKEN` — the
backend serves it at `/.well-known/openai-apps-challenge`.

## Submission checklist (platform.openai.com/apps-manage)

- [ ] Backend live on public HTTPS domain; `/health` returns ok
- [ ] `plugin/mcp.json` URL updated from placeholder to `https://your-domain/mcp`
- [ ] `OPENAI_APPS_CHALLENGE_TOKEN` set; `/.well-known/openai-apps-challenge` serves it
- [ ] Listing assets ready: icon, screenshots, problem-first description, starter
      prompts, test credentials (a demo email), privacy-policy + terms URLs,
      support contact email
- [ ] Submitter has **Apps Management: Write** permission + verified identity
- [ ] Submit → track review → fix issues → publish when approved (approval ≠
      auto-publish; you choose when it goes live)
- [ ] Stripe webhook endpoint created in the Stripe dashboard pointing at
      `https://your-domain/billing/webhook`; `STRIPE_WEBHOOK_SECRET` set

## Deployment

Docker, Render (`render.yaml`), Fly.io (`fly.toml`), and Procfile configs are
included; see [DEPLOYMENT.md](DEPLOYMENT.md) for the env checklist, smoke
test, and single-instance/persistent-disk constraint.

## Deployment requirements

1. **OpenAI developer account** with **Apps Management: Write** permission
   (for submitting the plugin at platform.openai.com/apps-manage).
2. **Public HTTPS hosting / domain** for the backend (any host that runs
   Python: Railway, Render, Fly.io, a VPS…). Update `BASE_URL` and
   `plugin/mcp.json` to it.
3. **Stripe account keys**: `STRIPE_SECRET_KEY`, `STRIPE_PUBLISHABLE_KEY`,
   `STRIPE_PRICE_ID` (create a $9/mo recurring price), `STRIPE_WEBHOOK_SECRET`.
   Paste into `.env` on the server — never into code or chat.

## Known v1 limits

- Scanned/image-only PDFs need the AI path: it works when `AI_API_KEY` +
  `AI_MODEL` are configured (Pro accounts, 200 pages/month included by
  default); otherwise they get the clear rejection message.
- Auth: `AUTH_MODE=token` requires an HMAC-signed, email-bound account token
  (`src/auth.py`) for `/convert` and `/billing/status`; the default `off` mode
  is email-claim and for local development only. Operator-issued tokens until
  magic-link email delivery is wired up — see DEPLOYMENT.md.
- Usage records live in `data/accounts.json` (single-file JSON). Fine for v1
  volume; move to Postgres when it matters.
