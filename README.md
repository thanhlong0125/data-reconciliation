# data-reconciliation

## Deploy full stack on Render

Create a Render Web Service from this repository with:

- Root Directory: `.`
- Build Command: `npm ci && npm run build`
- Start Command: `npm start`

Render provides `PORT`. NestJS serves the frontend from `public/` and handles
the reconciliation API on the same domain. The scheduled job remains inactive
until its source API and reconciliation settings are configured.

`GET /reconciliation/codes` returns the available reconciliation codes and
names used to populate the payment-channel selector.

## Run with Docker Compose

Create a project-root `.env` containing `B2_BUCKET_NAME`, `B2_ENDPOINT`,
`B2_KEY_ID`, and `B2_APPLICATION_KEY`. The Compose file starts MongoDB and
overrides `MONGODB_URI` with `mongodb://mongo:27017`; `MONGODB_DATABASE` is read
from `.env`. MongoDB data persists in the `mongodb_data` volume. The `.env` file
is passed to the app container at runtime and excluded from the image.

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
Successful B2 uploads are also recorded in the persistent `uploaded_files`
collection with `name`, `links`, and `status` fields, plus file metadata.
`links` contains the B2 object URL; private buckets still require authorization
to open the URL.

## Upload input files

`POST /reconciliation/upload` accepts one multipart file per request and uploads
it to Backblaze B2:

- `file`: an `.xlsx` workbook with exactly one worksheet, up to 70 MB.
- `type`: `partner` or `afc`.

Set `B2_BUCKET_NAME`, `B2_ENDPOINT`, `B2_KEY_ID`, and `B2_APPLICATION_KEY` in
`.env` or the process environment. `B2_REGION` is optional when it can be
derived from a standard Backblaze S3 endpoint. The API response includes the
B2 object `key` and MongoDB `id`. Download the uploaded workbook with
`GET /reconciliation/download/:id`; the API streams it from B2. The upload uses
an in-memory buffer and does not write the input workbook to the local
`uploads/` directory.

`GET /reconciliation/list-uploaded-files` lists the current user's uploaded
files. Use `page` (default `1`) and `limit` (default `10`, maximum `100`) query
parameters for pagination. The response includes `data`, `page`, `limit`,
`total`, and `totalPages`.

During reconciliation, Excel date/time values are normalized to
`Asia/Ho_Chi_Minh` (UTC+7) before the date-range filter is applied.

## Reconcile Excel files

`POST /reconciliation/readfile` accepts multipart form data with:

- `partnerFile`: the partner `.xlsx` workbook.
- `afcFile`: the AFC `.xlsx` workbook.
- `code`: a configured reconciliation code.
- `fromDate` and `toDate`: optional inclusive date bounds in `YYYY-MM-DD`
  format. When either bound is missing or invalid, the API includes all data
  through the current date in `Asia/Ho_Chi_Minh`.

Each workbook must contain exactly one worksheet named `data` or `sheet1`
(case-insensitive). The API validates the worksheet and reads its rows in the
same streaming pass, avoiding a separate full-workbook parse.

Refund handling is configured on the partner reconciliation config with
`refundHandling: { key: 'Loại GD', active: true, mode: 'REMOVE_ONLY' | 'PAIR' }`.
`key` is optional and names the partner column containing refund status; when
omitted, no refund rows are detected. `REMOVE_ONLY`, or `active: false` with a
configured key, keeps detected refunds in the `Hoàn tiền` sheet and excludes
them from normal reconciliation. In `PAIR` mode, a refund is kept in that
sheet and its original transaction is removed from both files only when a
one-to-one match exists on both sides. If no pair is found, the refund is
omitted from the sheet and the same-key partner transaction is excluded. AFC
rows are only excluded when a one-to-one pair is found. Configurations that
used `partner.refund` must move that column name to
`partner.refundHandling.key` and include the new `refundHandling` object.
In `PAIR` mode, `TongHopGiaiTrinh` also reports the count and total value of
paired refunds as `Thu bù - Hoàn tiền`.

First, `POST /reconciliation/readfile/validate` accepts the same multipart
fields as `/readfile` and validates both workbooks. A successful response
contains `{ success: true, status: "validated", validationId, message }`.
Pass the one-time ID as JSON `{ "validationId": "..." }` to either
`POST /reconciliation/readfile` (waits and returns the workbook) or
`POST /reconciliation/readfile/async` (returns `202 Accepted` with
`{ success: true, status: "processing", jobId, message }` and continues
workbook generation, B2 upload, and MongoDB metadata persistence in the
background). Poll `GET /reconciliation/readfile/async/:jobId` until the status
is `completed`; the response then includes a `downloadUrl` that streams the
workbook from B2. A failed background job returns `status: "failed"` and an
error message.
Validation IDs expire after 10 minutes and are held in process memory, so both
requests and status polling must reach the same server instance. Completed job
status is retained for 30 minutes. The original synchronous
`POST /reconciliation/readfile` endpoint remains available.

## Log storage

Set `LOG_STORAGE_PROVIDER=mongo` (default) or `LOG_STORAGE_PROVIDER=directus`
to select where application action and system-event logs are written. MongoDB
continues to store reconciliation configuration and uploaded-file metadata in
either mode.

Directus mode requires `DIRECTUS_URL` and a static `DIRECTUS_TOKEN`. Create a
`log_action` collection with `log_type`, `user_key`, `action`, `event`,
`details` (JSON), and `created_at` fields. The backend token needs permission
to create log items; the generic `DirectusService` read/create/update/delete
helpers also require the corresponding collection permissions.

## Scheduled reconciliation

The application checks for source files every 10 minutes. The job starts by
default; set `RECONCILIATION_CRON_ENABLED=false` to disable its timer without
removing `CronJobService` from the module. The service also exposes `stop()` to
stop the timer programmatically. Configure these environment variables to use
the job:

- `RECONCILIATION_SOURCE_URL`: HTTPS GET endpoint returning JSON with
  `partnerFileUrl` and `afcFileUrl`, both HTTPS URLs to `.xlsx` files.
- `RECONCILIATION_CODE`: one code returned by `GET /reconciliation/codes`.
- `RECONCILIATION_FROM_DATE` and `RECONCILIATION_TO_DATE`: fixed dates in
  `YYYY-MM-DD` format.
- `RECONCILIATION_OUTPUT_DIR`: output directory; defaults to `output/`.

When `RECONCILIATION_SOURCE_URL` is empty, the scheduled job skips that run.
Downloaded files are limited to 20 MB each, and generated workbooks are saved
with a timestamped filename in the output directory.