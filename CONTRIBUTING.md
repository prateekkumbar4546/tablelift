# Contributing to TableLift

Thanks for considering a contribution. TableLift is a small, working
PDF-to-Excel service: keep changes small, tested, and honest about what
they do.

## Quick start

```bash
git clone https://github.com/<owner>/tablelift.git
cd tablelift
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python tests/test_e2e.py   # 61 checks; all must pass
.venv/bin/uvicorn src.main:app --reload --port 8000
```

Open http://localhost:8000 to try the upload form, or convert a file with:

```bash
curl -F "file=@tests/fixtures/invoice.pdf" -F "email=you@example.com" \
  "http://localhost:8000/convert?output_format=xlsx" -o out.xlsx
```

## Ground rules

- **Never commit secrets.** Keys live in `.env` only (see `.env.example`).
  `.env`, `data/`, and `.venv/` are gitignored. If you paste a real key by
  accident, say so in the PR so it can be rotated.
- **Run the tests before you open a PR.** `.venv/bin/python tests/test_e2e.py`
  must pass 61/61. Add or update a test when you change conversion, quota,
  billing, or AI-extraction behaviour.
- **No behaviour change without a test and a README note** if the change
  affects users (new format, new limit, new endpoint).
- **Keep the free tier honest.** The ChatGPT plugin must never show plans,
  upsells, or checkout links, that rule is in `plugin/skills/tablelift/SKILL.md`
  and in the OpenAI plugin rules. Pricing and checkout live on the website only.

## Good first issues

Look for issues labelled `good first issue`. Good starters include:

- Better error messages for malformed or password-protected PDFs
- More test fixtures (real-world table layouts, edge cases)
- README / docs fixes and clearer examples
- Small converter improvements with a test to prove them

## Opening a PR

1. Fork the repo and create a branch from `main`.
2. Make a focused change, run the tests, and update the README if needed.
3. Open a PR describing what changed, why, and the test result
   (paste the `ALL 61 CHECKS PASSED` line, or the new count if you added tests).
4. Be ready for review questions, the maintainer may ask for a smaller PR.

## Questions

Open an issue first if the change is large or you are unsure of the approach.
That saves rework for both sides.
