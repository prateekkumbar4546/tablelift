# Deploying TableLift

One instance, one persistent disk. Account/usage records live in
`$DATA_DIR/accounts.json`, so the service must run as a **single instance
with a persistent volume** until storage moves to Postgres. Do not scale
to multiple instances on the JSON store.

## Option A: Render (simplest)
1. New → Blueprint → connect this repo (`render.yaml` is picked up).
2. Starter instance + 1 GB disk are declared in the blueprint.
3. Fill the `sync: false` env vars in the dashboard (see checklist below).
4. Add the custom domain; Render provisions HTTPS. Set `BASE_URL` to it.

## Option B: Fly.io (cheapest always-on)
```bash
fly launch --no-deploy   # uses fly.toml; pick a unique app name
fly volumes create data --size 1 --region iad
fly secrets set AUTH_SECRET=... STRIPE_SECRET_KEY=... # etc.
fly deploy
fly certs add your-domain.example
```
`auto_stop_machines = "off"` is deliberate: quota state and the MCP
endpoint should never cold-start or split across machines.

## Option C: any Docker host / VPS
```bash
docker build -t tablelift .
docker run -d -p 8000:8000 -v tablelift-data:/data --env-file .env tablelift
```
Put HTTPS in front (Caddy/Traefik/platform TLS). `Procfile` covers
Heroku-style platforms; attach a persistent volume for `DATA_DIR` there too.

## Environment checklist
| Variable | Required | Notes |
|---|---|---|
| `BASE_URL` | yes | Public HTTPS origin, no trailing slash |
| `DATA_DIR` | yes | Persistent volume path (`/data` in the provided configs) |
| `AUTH_MODE` | yes (prod) | `token` in production; `off` is local-dev only |
| `AUTH_SECRET` | token mode | Long random string; rotating it invalidates issued tokens |
| `STRIPE_SECRET_KEY` | billing | Live key only on the production service |
| `STRIPE_PRICE_ID` | billing | Recurring $9/month price |
| `STRIPE_WEBHOOK_SECRET` | billing | From the webhook endpoint `https://your-domain/billing/webhook` |
| `AI_API_KEY` / `AI_MODEL` | scanned PDFs | Any OpenAI-compatible vision endpoint; feature is off without both |
| `OPENAI_APPS_CHALLENGE_TOKEN` | plugin | Served at `/.well-known/openai-apps-challenge` |
| `FREE_MONTHLY_PAGES`, `PRO_MONTHLY_PAGES` | optional | Page allowances (defaults 50 and 1,000) |
| `MAX_UPLOAD_MB`, `RATE_LIMIT_*` | optional | Guardrail tuning |
| `ANALYTICS_ENABLED` | optional | `0` disables privacy-safe JSON event logs |

## Account tokens (AUTH_MODE=token)
Tokens are HMAC-signed, email-bound, and expire after 365 days:
```bash
AUTH_SECRET=... python -m src.auth mint user@example.com
```
Clients send `Authorization: Bearer <token>` with `/convert` and
`/billing/status`. Until magic-link email delivery is wired to an email
provider, the operator issues tokens (for example after a verified Stripe
checkout). The MCP tool path still identifies accounts by email; treat
plugin traffic as free-tier unless an OAuth flow is added.

## Pre-launch smoke test
1. `GET /healthz` → `{"ok": true}`; `GET /readyz` → storage writable,
   billing/AI/auth flags as expected.
2. Convert `tests/fixtures/invoice.pdf` on the live domain; check the
   workbook, `X-Pages`/`X-Tables` headers, and that a scanned PDF does
   not consume quota.
3. Stripe test-mode checkout end to end: webhook provisions Pro,
   `/billing/status` shows `plan: pro`, cancellation downgrades.
4. Rate limit: rapid-fire `/convert` returns 429 with `Retry-After`.
5. `plugin/mcp.json` points at `https://your-domain/mcp`; domain
   challenge endpoint serves the token.

## Known limits to fix before scale
- JSON file store → Postgres (concurrency, backups, multi-instance).
- Magic-link/OAuth sign-in instead of operator-issued tokens.
- Stripe usage-based billing for AI overage (currently counted, blocked
  by default past the included allowance).
- PyMuPDF is AGPL: comply by offering source, or swap the renderer
  before closed-source scale.
