# React + Vite

This template provides a minimal setup to get React working in Vite with HMR and some ESLint rules.

Currently, two official plugins are available:

- [@vitejs/plugin-react](https://github.com/vitejs/vite-plugin-react/blob/main/packages/plugin-react) uses [Oxc](https://oxc.rs)
- [@vitejs/plugin-react-swc](https://github.com/vitejs/vite-plugin-react/blob/main/packages/plugin-react-swc) uses [SWC](https://swc.rs/)

## React Compiler

The React Compiler is not enabled on this template because of its impact on dev & build performances. To add it, see [this documentation](https://react.dev/learn/react-compiler/installation).

## Expanding the ESLint configuration

If you are developing a production application, we recommend using TypeScript with type-aware lint rules enabled. Check out the [TS template](https://github.com/vitejs/vite/tree/main/packages/create-vite/template-react-ts) for information on how to integrate TypeScript and [`typescript-eslint`](https://typescript-eslint.io) in your project.

## Run Invoice Extraction Locally

Install backend dependencies, then add your OpenAI API key to `backend/.env`.
Never put this key in a `VITE_*` variable or frontend file. The checked-in-safe
`backend/.env.example` contains the same empty placeholder.

```bash
cd backend
python3 -m venv venv  # only needed if the virtualenv does not already exist
source venv/bin/activate
pip install -r requirements.txt
# Edit backend/.env and set OPENAI_API_KEY to your actual key.
uvicorn main:app --reload --host 127.0.0.1 --port 8000
```

In another terminal, start Vite:

```bash
cd frontend
npm install
npm run dev
```

The frontend defaults to `http://127.0.0.1:8000` for the API. Set
`VITE_API_URL` before starting Vite to use another backend URL. The backend sends the original PDF, JPG, JPEG, or PNG file to the OpenAI
Responses API and returns structured extraction plus arithmetic validation
checks. PDFs are passed as `input_file` data; images are passed as `input_image`
data. PDF processing uses `detail: auto`. Missing and unreadable values are
represented separately from explicit zero values.

The backend uses the Responses API with GPT-6 Luna by default; override it with
`OPENAI_VISION_MODEL` in the process environment or `backend/.env` when needed.
At startup the backend loads `backend/.env` regardless of the current working
directory; variables already set in the process environment take precedence.
Restart the backend after changing configuration. API usage reports the model
returned by the provider; GPT-6 Luna pricing is applied only when that reported
model is exactly `gpt-6-luna`. The official GPT-6 Luna model page lists
image input and Structured Outputs support. The official vision guide does not
list detail support for GPT-6 Luna, so requests use `detail: "auto"` rather than
assuming `high` or `original` support.

## OpenAI API Errors

Provider errors are returned with the HTTP status, error type, error code,
provider message, and request ID when available. The UI displays these
diagnostics alongside an action specific to quota, rate limits, spend limits,
API-key authentication, or model access. The backend logs the same diagnostic
metadata, but never logs the API key or invoice contents. Billing and quota
errors are not retried automatically.

## API Usage and Cost Estimates

Successful invoice responses include provider-reported input, output, total,
and cached token counts, the provider-reported model, processing duration, and
an estimated USD cost. Pricing defaults are centralized in the backend and
can be overridden before startup:

```bash
export OPENAI_INPUT_PRICE_PER_MILLION_TOKENS_USD='0.10'
export OPENAI_OUTPUT_PRICE_PER_MILLION_TOKENS_USD='0.50'
export OPENAI_CACHED_INPUT_PRICE_PER_MILLION_TOKENS_USD='0.01'
```

Cached input is subtracted from regular input before applying its lower rate.
If required usage or cached-token breakdown fields are missing, their values
and the estimated cost are returned as unavailable rather than inferred.
GPT-6 Luna pricing is applied only when the provider reports exactly
`gpt-6-luna`; another or missing model ID yields no cost estimate.

## Local Excel Register (Fallback)

The legacy three-sheet register remains available by setting
`INVOICE_REGISTER_PATH` to an existing `.xlsx` file. There is no hard-coded
personal workbook path. If `PURCHASE_IMPORTS_PATH` is unset, the configured
three-sheet register is the upload and download target.

The register opens and updates the file directly through the local filesystem.
For a OneDrive-synced folder, keep OneDrive running and wait until the workbook
is downloaded and fully synced before uploading. The workbook must already
contain exactly `Invoice summary`, `Items detail`, and `tax details`, with the
expected column headers. A missing file, unavailable folder, invalid workbook,
or missing/unexpected headers causes an actionable error; the service will not
create a replacement workbook or initialize empty worksheets. Uploads append
to existing records, use the same configured workbook after backend restarts,
and retain duplicate detection and file locking. Writes are saved atomically.

After extraction, an invoice is automatically appended to all three sheets
when no arithmetic check failed and both invoice number and seller GSTIN are
readable. `not_verifiable` arithmetic checks are allowed and recorded as such.
Missing or unreadable non-identity fields are left blank. If the required
identity fields are missing, the invoice is not registered. Duplicate
detection uses seller GSTIN plus invoice number, normalized by Unicode
normalization, case folding, and removal of whitespace.

A file lock serializes concurrent backend writes, and workbook updates are
saved through an atomic file replacement so a failed save cannot leave only
some worksheet rows updated. Download the latest master workbook with
`GET /download-invoice-register`; the frontend also provides a download button.
The same file is used across uploads and backend restarts.

The existing extraction fields map to these columns:

- **Invoice summary:** Invoice Number, Invoice Date, Due Date, Seller Name,
  Seller Address, Seller GSTIN, Seller State, Buyer Name, Buyer Address, Buyer
  GSTIN, Buyer State, Taxable Amount (Subtotal), CGST Amount, SGST Amount, IGST
  Amount, Total Tax, Rounding, Grand Total, Amount in Words, IRN,
  Acknowledgement Number, Acknowledgement Date, Extraction Timestamp (UTC),
  Validation Status.
- **Items detail:** Invoice Number, Seller GSTIN, Item Description, HSN/SAC,
  Quantity, Unit, Rate, Taxable Value, GST Rate, GST Amount.
- **tax details:** Invoice Number, Seller GSTIN, Taxable Amount (Subtotal),
  CGST Rate, CGST Amount, SGST Rate, SGST Amount, IGST Rate, IGST Amount, Total
  Tax, Rounding, Grand Total.

The line-item schema distinguishes the invoice's printed `Rate`, discount
percentages, `N.Rate`, GST percentage, and printed `Amount`. The purchase
workbook's `Rate` column is populated from printed `N.Rate`, while its `MRP`
column receives the invoice's printed `Rate` value per the client's mapping.
`ItemCode` and `Brand` come from their corresponding explicit line-item fields,
while `HSN` continues to receive HSN/SAC. Product and supplier aliases are
optional configuration applied only when writing Sheet1; they never alter the
raw extraction returned by the API. `Rec_Dt` defaults to the server's receipt
date, independent of invoice date, and can be overridden with the Received
date control in the upload form. An explicitly identified handwritten MRP is
kept in a separate extraction field and is not mapped to the workbook.
Printed amount is checked against quantity multiplied by N.Rate; the workbook's
Tax_Amt formula remains authoritative. Handwritten annotations are excluded
from printed field values. The schema does not infer a separate item-level
CGST/SGST/IGST amount; those workbook cells continue to use existing component
rates and formulas.

## Local OneDrive Sync

Workbook access uses the configured local path only. OneDrive's desktop sync
client is responsible for making that file available and syncing saved
changes. If the workbook has not finished syncing, is unavailable, or does not
have the expected worksheet headers, registration fails and leaves the
workbook unchanged. Wait for OneDrive to finish syncing before retrying.

## Client Purchase Import Workbook

To route validated invoice uploads and the workbook download to the client's
existing purchase-import workbook, set `PURCHASE_IMPORTS_PATH` in
`backend/.env` to that file's path, for example:

```env
PURCHASE_IMPORTS_PATH=~/Library/CloudStorage/OneDrive-Personal/purchase_imports_file.xlsx
```

When this setting is non-empty and `DEMO_MODE=false`, the upload flow writes
only to the configured workbook instead of the legacy three-sheet register.
The writer requires both `Sheet1` and `Sheet2`, validates the exact 46 headers
in `Sheet1`, appends one row per extracted item, extends the specified
formulas, and does not change `Sheet2`. Duplicate detection uses normalized
supplier GSTIN and invoice number. It does not create a missing workbook; keep
the configured path on persistent storage.

Optional workbook-only aliases can be configured in `backend/.env` as JSON.
The following values represent the client reference labels discussed for the
MEGHA MOTORS invoice; leave the variables empty if those aliases are not
approved for the target workbook:

```env
PURCHASE_ITEM_REFERENCE_MAP={"MEI 300610":{"item_code":"MEI CB 300610","brand":"WABCO"},"6519004E002C":{"brand":"WABCO"}}
PURCHASE_SUPPLIER_LABEL_MAP={"MEGHA MOTORS":"MEGHA MOTORS (PURCHASE)"}
```

Keys are matched case-insensitively with whitespace normalized. Item aliases
are looked up using the extracted printed item code. They only affect
`ItemCode`, `Brand`, and `Customer` values written to the workbook. They do
not rewrite the API extraction or serve as evidence that the alias appears on
the invoice.

The current extraction schema does not contain challan, order, or several
other purchase-import fields. Those cells remain blank; the AI schema does not
infer those fields.
Automated tests use a temporary workbook with the specified headers and
representative formulas/styles. Verify the client's existing workbook
structure before configuring it for real uploads.

## Public Demo Deployment (Vercel + Render)

The public demo intentionally does not use a workbook. Set `DEMO_MODE=true`
for the Render service: validated extraction results are returned to the
visitor, but no configured workbook is accessed. The upload is held only
while its request is processed and is not
written to an application-managed invoice archive. The invoice content is sent
to OpenAI for extraction, so OpenAI's applicable data-handling and retention
policies still apply.

### Deploy the backend to Render

1. In Render, create a Blueprint from this repository and use the root
   `render.yaml`, or create a Python web service with **Root Directory**
   `backend`.
2. Set the required secret `OPENAI_API_KEY` in Render's environment settings.
   Do not add it to this repository, Vercel, or any `VITE_*` setting.
3. Configure `CORS_ALLOWED_ORIGINS` to the exact HTTPS Vercel origin:
   `https://invoice-ai-extractor-phi.vercel.app`. Multiple exact origins can
   be comma-separated. Do not use `*`.
4. Keep `DEMO_MODE=true`. The checked-in Render blueprint marks the API key
   and CORS origin as values to supply in Render and sets the default model,
   20 MiB upload cap, and five uploads per client IP per minute.
5. Deploy and verify `https://<your-render-service>.onrender.com/` returns
   `demo_mode: true`.

### Deploy the frontend to Vercel

1. Import the same repository into Vercel and set **Root Directory** to
   `frontend`.
2. Set the Vercel environment variable `VITE_API_URL` to the Render service
   origin, without a trailing path (for example
   `https://your-invoice-api.onrender.com`).
3. Deploy or redeploy the frontend, then add its exact production origin to
   Render's `CORS_ALLOWED_ORIGINS` and redeploy/restart the backend. Set
   additional preview origins explicitly if preview deployments need API
   access.
4. Open the Vercel site, confirm it reports the public demo mode, and process
   only invoices you are authorized to share with the configured provider.

### Deployment environment

| Variable | Required value / default | Purpose |
| --- | --- | --- |
| `OPENAI_API_KEY` | Required secret; set only in Render | Backend OpenAI authentication |
| `DEMO_MODE` | `true` in Render; `false` locally | Disables all workbook operations in public demo |
| `OPENAI_VISION_MODEL` | `gpt-6-luna` | Extraction model |
| `CORS_ALLOWED_ORIGINS` | Exact frontend origin(s) | Restricts browser API access to configured frontend origins |
| `MAX_UPLOAD_BYTES` | `20971520` (20 MiB) | Maximum invoice file size |
| `DEMO_RATE_LIMIT_PER_MINUTE` | `5` | Per-client demo upload limit |
| `VITE_API_URL` | Render API origin | Public frontend API endpoint; contains no secret |

`MAX_UPLOAD_BYTES` and `DEMO_RATE_LIMIT_PER_MINUTE` must be positive integers.
The backend rejects unsupported formats and oversized files. The current demo
rate limiter is in-memory, per backend process, and resets on restart; it is
not a distributed abuse-prevention or cost-control system. Confirm how the
hosting proxy supplies client addresses and use a shared rate-limit service
before scaling to multiple backend instances. Public visitors can incur
OpenAI usage costs, so set provider-side spending limits and monitor usage.

The demo API is intentionally unauthenticated. The register download route is
disabled in demo mode. Local development defaults to `DEMO_MODE=false`; set
`PURCHASE_IMPORTS_PATH` for the purchase workbook or set
`INVOICE_REGISTER_PATH` for the legacy three-sheet register. The app does not
claim that OneDrive cloud synchronization has completed.

### Deployment safety

An earlier version of `backend/.env.example` contained a credential-like
value; it has been removed and replaced with placeholders. Treat any real key
that may have been represented by that value as exposed: revoke/rotate it
before public deployment. Check the provider's usage and audit logs as
appropriate. The corrected example contains an empty `OPENAI_API_KEY=` only.

Run the checks locally before deployment:

```bash
cd backend
python -m unittest discover -s tests -v
cd ../frontend
npm run lint
npm run build
```
