# data-reconciliation

## Deploy full stack on Render

Create a Render Web Service from this repository with:

- Root Directory: `.`
- Build Command: `npm ci && npm run build`
- Start Command: `npm start`

Render provides `PORT`. NestJS serves the frontend from `public/` and handles
the reconciliation API on the same domain. The scheduled job remains inactive
until its source API and reconciliation settings are configured.

`GET /reconciliation/codes` returns Directus item IDs and config names used to
populate the payment-channel selector. The `code` value is the Directus item ID.

## Run with Docker Compose

Create a project-root `.env` and set `MONGODB_DATABASE` if needed. The Compose
file starts MongoDB and overrides `MONGODB_URI` with
`mongodb://mongo:27017`; MongoDB data persists in the `mongodb_data` volume.
The `.env` file is passed to the app container at runtime and excluded from the
image.

Start the app with `docker compose up --build -d`, then open
`http://localhost:1111` when `.env` has `PORT=1111`. The `PORT` value controls
both the host and container port. View logs with `docker compose logs -f app`
and stop the app with `docker compose down`. Use `docker compose down -v` only
if you also want to delete the MongoDB data volume.

## MongoDB logs

Set `MONGODB_URI` to enable MongoDB logging. Optionally set
`MONGODB_DATABASE`; the default database is `data-reconciliation`. Configure
the connection string as an environment variable or in the project-root `.env`
file; `.env` is loaded at startup. Existing process environment values take
precedence. Do not commit credentials.

The app writes user actions to `user_logs` and system events to `system_logs`.
The temporary `userKey` is the request IP (not an authenticated identity).
Logs expire after 10 days. When `MONGODB_URI` is unset, the app continues
without MongoDB persistence and writes a startup warning.
Legacy entries in the `uploaded_files` collection remain available through
the list endpoint below; new uploads and B2 downloads are no longer supported.

`GET /reconciliation/list-uploaded-files` lists legacy files for the current
user. Use `page` (default `1`) and `limit` (default `10`, maximum `100`) query
parameters for pagination.

## Reconcile Excel files

Each workbook must contain exactly one worksheet. The API reads the first
worksheet regardless of its name and processes its rows in a streaming pass.

Status handling uses the Directus `partner_refund_mode` repeater JSON. Each
entry can contain comma-separated `key`, `value`, and `mode` fields. Each key
is a partner status column; values are matched exactly, case-insensitively. The
available modes are:

- `IGNORE`: discard matching rows completely; they do not appear in output
  sheets or reconciliation totals.
- `REMOVE_ONLY` (also the default when no mode is configured): include matching
  rows in the `Hoàn tiền` sheet and exclude them from normal reconciliation.
- `PAIR`: include a refund in that sheet and remove its original transaction
  from both files only when a one-to-one match exists on both sides. If no pair
  is found, the refund is omitted from the sheet and the same-key partner
  transaction is excluded. AFC rows are only excluded when a one-to-one pair is
  found.

An `IGNORE` rule takes precedence when a row matches both ignore and refund
rules. A row matching both `PAIR` and `REMOVE_ONLY` rules is rejected as an
ambiguous configuration. Entries without a key or value do not create rules.
In `PAIR` mode, `TongHopGiaiTrinh` also reports the count and total value of
paired refunds as `Thu bù - Hoàn tiền`.
Detail sheets are only included when they contain transaction rows;
`TongHopGiaiTrinh` is always included.

The reconciliation UI lists published items from the Directus `reconciliation`
collection. The user selects an item by `name`; the backend loads `file_1` as
the partner workbook, `file_2` as the AFC workbook, and `config` as the
reconciliation configuration. The backend streams each asset directly into
ExcelJS's streaming reader and writes the result workbook to a temporary file,
then streams the result into the Directus folder configured by
`DIRECTUS_RECONCILIATION_OUTPUT_FOLDER_ID` (default
`0a27042c-0aa4-46eb-adc3-51e37abd2ab7`).
Temporary files are removed after the output is uploaded or the validation
expires.

`GET /reconciliation/records` lists published reconciliation items for the UI.
`POST /reconciliation/readfile/validate` accepts `reconciliationId` and resolves
the two input files and config from that item. The previous folder/file
selection endpoints and `GET /reconciliation/codes` remain available for legacy
callers.
To inspect a Directus reconciliation item, call
`GET /reconciliation/directus-config-test/:id`. This read-only
test endpoint reads the raw item from the `reconciliation` collection. For
example, use the ID from `/admin/content/reconciliation/01a25e06-8c3e-709a-8d0c-05bc5045d9fe`.
The code list reads `config` from `reconciliation`; this value is the ID of the
matching `reconciliation_config` item (for example, `KIOSK_TTT`). Do not use
the `reconciliation` item's own ID for the config lookup.
The configuration is read directly from flat fields such as `partner_key`,
`partner_price`, `partner_time`, `afc_key`, `afc_price`, and `afc_time`;
required fields are validated before processing. Optional cut-key settings
come from the related `partner_cut_key` and `afc_cut_key` records; each related
record provides a delimiter (`key`) and one or more zero-based segment indexes
(`index`). When unset, keys are compared as-is.
The index accepts one zero-based segment index or a comma-separated list such
as `1,3`; selected segments are trimmed and concatenated in the listed order.
Labels, sheet names, and explanation text in exported workbooks are configured
in `src/reconciliation/helpers/excel-output-setup.json`.

The legacy validation flow accepts `partnerFileId`, `afcFileId`, and `code`.
Reconciliation processes all rows without filtering by date. A successful
response contains
`{ success: true, status: "validated", validationId, message }`.
Pass the one-time ID as JSON `{ "validationId": "..." }` to
`POST /reconciliation/readfile/async` to receive `202 Accepted` with a `jobId`.
Poll `GET /reconciliation/readfile/async/:jobId`; on completion its response
includes a `downloadUrl`. The link streams the Directus asset through
`GET /reconciliation/directus-files/:id/download`. The synchronous
`POST /reconciliation/readfile` endpoint has been removed; the UI now uses the
background endpoint only.

The file workflow requires `DIRECTUS_URL` and `DIRECTUS_TOKEN` regardless of
`LOG_STORAGE_PROVIDER`; the token stays on the backend. Configure
`DIRECTUS_RECONCILIATION_OUTPUT_FOLDER_ID` if you want to override the default.
The token needs permission to read `reconciliation` fields `id`, `name`,
`status`, `config`, `file_1`, and `file_2`; read the referenced files/assets;
read mapping fields in `reconciliation_config`; and create files in the output
folder. Legacy folder/file selection callers still need permission to read
folders and files/assets in the input folder, configured by
`DIRECTUS_RECONCILIATION_INPUT_FOLDER_ID` (default
`83b0dc52-46d7-4c96-8a87-a306b73f274f`).
Validation IDs and job status are in process memory;
requests and status polling must reach the same server instance. Validation
IDs expire after 10 minutes and completed job status is retained for 30 minutes.

## Log storage

Set `LOG_STORAGE_PROVIDER=mongo` (default) to write application action and
system-event logs to MongoDB. `LOG_STORAGE_PROVIDER=directus` is accepted but
Directus `log_action` writes are disabled; the application logs a warning and
skips those audit events. MongoDB continues to store legacy B2-upload metadata.
Selectable codes come from the Directus `reconciliation` collection; column
configuration is read from `reconciliation_config` by item ID.

## Scheduled reconciliation

The application checks for source files every 10 minutes. The job starts by
default; set `RECONCILIATION_CRON_ENABLED=false` to disable its timer without
removing `CronJobService` from the module. The service also exposes `stop()` to
stop the timer programmatically. Configure these environment variables to use
the job:

- `RECONCILIATION_SOURCE_URL`: HTTPS GET endpoint returning JSON with
  `partnerFileUrl` and `afcFileUrl`, both HTTPS URLs to `.xlsx` files.
- `RECONCILIATION_CODE`: a Directus item ID returned as `code` by
  `GET /reconciliation/codes` (for example, `KIOSK_TTT`).
- `RECONCILIATION_OUTPUT_DIR`: output directory; defaults to `output/`.

When `RECONCILIATION_SOURCE_URL` is empty, the scheduled job skips that run.
Downloaded files are limited to 20 MB each, and generated workbooks are saved
with a timestamped filename in the output directory.