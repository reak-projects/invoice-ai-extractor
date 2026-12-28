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

The permanent master register is the existing OneDrive-synced local file at
`/Users/regencypatel/Library/CloudStorage/OneDrive-Personal/Invoices.xlsx`.
`INVOICE_REGISTER_PATH` defaults to this exact path; the export above makes the
configuration explicit when starting FastAPI. It can be overridden with
another existing `.xlsx` file path if needed.

The register opens and updates this file directly through the local filesystem.
It does not use Microsoft Graph or OAuth. Keep OneDrive running and wait until
the workbook is downloaded and fully synced before uploading. It must already
contain exactly `Invoice summary`, `Items detail`, and `tax details`, with the
expected column headers. A missing file, unavailable folder, invalid workbook,
or missing/unexpected headers causes an actionable error; the service will not
create a replacement workbook or initialize empty worksheets. Uploads append
to the existing records, use the same workbook after backend restarts, and
retain duplicate detection and file locking. Writes are saved atomically.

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

The current extraction schema does not provide invoice type, currency, or
item-level GST rate/amount. Those values are not inferred; the corresponding
item-level GST cells remain blank.

## OneDrive local sync

The invoice upload and master workbook download routes use the configured local
path only. OneDrive's desktop sync client is responsible for making that file
available and syncing the saved changes; no Microsoft sign-in, OAuth token, or
Graph request is made during invoice processing. If the workbook has not
finished syncing, is unavailable, or does not have the expected worksheet
headers, registration fails and leaves the workbook unchanged. Wait for
OneDrive to finish syncing before retrying.

## Public Demo Deployment (Vercel + Render)

The public demo intentionally does not use a workbook. Set `DEMO_MODE=true`
for the Render service: validated extraction results are returned to the
visitor, but neither the local register nor any OneDrive/Graph operation is
accessed. The upload is held only while its request is processed and is not
written to an application-managed invoice archive. The invoice content is sent
to OpenAI for extraction, so OpenAI's applicable data-handling and retention
policies still apply.

### Deploy the backend to Render

1. In Render, create a Blueprint from this repository and use the root
   `render.yaml`, or create a Python web service with **Root Directory**
   `backend`.
2. Set the required secret `OPENAI_API_KEY` in Render's environment settings.
   Do not add it to this repository, Vercel, or any `VITE_*` setting.
3. Configure `CORS_ALLOWED_ORIGINS` to the exact HTTPS Vercel origin, for
   example `https://your-invoice-demo.vercel.app`. Multiple exact origins can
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
| `DEMO_MODE` | `true` in Render; `false` locally | Disables all workbook and OneDrive operations in public demo |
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

The demo API is intentionally unauthenticated. The register download route and
all `/onedrive/*` routes are disabled in demo mode. Local development defaults
to `DEMO_MODE=false` and continues to use the configured personal local
workbook path. The app does not claim that OneDrive cloud synchronization has
completed.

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
