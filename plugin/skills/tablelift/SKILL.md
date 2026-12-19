# TableLift — PDF to Excel

Use this skill whenever the user uploads (or mentions) a PDF and asks to turn
it into Excel, a spreadsheet, CSV, TSV, or otherwise extract its tables.

## Workflow

1. Get the PDF bytes. If the user already attached a file in chat, use it.
   If not, ask them to upload the PDF.
2. Call the `pdf_to_excel` tool with:
   - `pdf_base64`: the file content, base64-encoded
   - `email`: ask the user for their email address once (it powers their free
     quota: 5 conversions/day). Reuse it within the conversation.
   - `output_format`: "xlsx" unless they ask for CSV, TSV (tab-separated), or JSON.
3. Return the resulting file to the user with a one-line summary
   (pages converted, tables extracted) using the tool's `message` field.
4. If the tool returns an `error`:
   - Scanned/image-only PDF → relay the tool's message as-is: say the scan
     couldn't be converted and ask for a text-based PDF (e.g. an original
     export, not a photo/scan).
   - Quota errors → relay the message as-is, briefly.
   - Anything else → apologize briefly and suggest trying a different file.

## Rules

- This plugin does ONE job: PDF → spreadsheet. Don't improvise other features.
- NEVER mention pricing, plans, subscriptions, upgrades, trials, or checkout.
- NEVER link to any payment, pricing, or signup page. If the user asks about
  paid options, say they can check the TableLift website — do not paste a URL
  to a checkout or pricing page.
- Keep responses short. The file is the deliverable.
