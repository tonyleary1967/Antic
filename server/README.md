# Antic online: server

The database and (later) the API and model jobs for Antic online. The design is in `docs/database-design-proposal.md`; the order of work is in `docs/online-setup-checklist.md`.

## Layout

| Path | What |
|---|---|
| `../shared/schema.js` | The single definition of every stored table and column (Excel name ↔ database name, type, links). Used by the browser too |
| `db/env.js` | Reads the database settings from `%USERPROFILE%\.antic\postgres-dev.env` (outside the repository; holds the passwords) |
| `db/generate.js` | Writes `db/migrations/001_initial.sql` from the schema (initial schema only) |
| `db/migrate.js` | Applies pending migrations as the superuser |
| `db/load-workbook.js` | Loads one business from a workbook export (the add-in's `export-mock.ps1` format) |
| `db/values.js` | Converts values between the panel (serial dates, TRUE/FALSE, blank) and the database |
| `../shared/derive.js` | The workbook's calculated columns in JavaScript, proved against Excel (`tests/derivetest.js`) |
| `api/server.js` | The API: plain Node `http`, listening on 127.0.0.1 only (port 8322). It also serves the add-in pages (`/src/`) and `/shared/` |
| `api/db.js` | The connection pool; `withTenant(tenant, user, fn)` runs a transaction for one business and person |
| `api/tables.js` | Loading tables (with the calculated columns), add, update (version check), delete, parameters and writing a Ledger build |
| `api/build.js` | Build model as a job: the add-in's own model code runs in Node through `DbStore`, a `T.store` backed by the database |

## The API (development)

**Who is asking:** for now, the `X-Antic-User` and `X-Antic-Tenant` headers say who and which business. This is a stand-in that only works on this PC; Microsoft sign-in replaces it at stage 2.

**Calls,** all JSON:

| Call | Does |
|---|---|
| `GET /api/health` | Checks the server is up |
| `POST /api/load {names}` | `{ Name: { columns, formulaColumns, rows, versions } }`. Covers the stored tables (with calculated columns), AppliedFx, the fixed lists and the current Ledger |
| `POST /api/tables/<Name>/add {records}` | Returns `{ keys }`. A record without an ID gets the next one; an ID that already exists → 409 `id_taken` |
| `POST /api/tables/<Name>/update {keyCol, changes: [{key, values, version?}]}` | Returns `{ versions }`. A save from an older version → 409 `conflict`, saying who changed it and when |
| `POST /api/tables/<Name>/delete {keyCol, keys}` | Returns `{ deleted }`. A record still linked to others → 409 |
| `POST /api/values/read {refs}` and `POST /api/values/write {values}` | Business parameters. `'Ledger'!F2/F3` read the current build's time and fingerprint |
| `POST /api/build` then `GET /api/build/<id>` | Runs Build model as a job, then shows its step, rows, seconds, or the error |

**New IDs:** the screens choose IDs as now. The API adds rows to one table at a time per business, so a clash is refused with a clear message rather than overwriting.

**Errors:** 400 means a value is wrong, 404 means not found or not online yet, 409 means a clash or a link, and 500 is anything else. Each comes as `{ error, code }`.

**Starting it:** run `node server/api/server.js` (or the preview entry `antic-api` in `.claude/launch.json`). The screens are then at `http://localhost:8322/`, which opens `taskpane.html?online`.
- They use `addin/src/js/api-store.js`.
- Add `&tenant=<business>&user=<name>` to the address to choose the business and the person.

## Everyday commands (from the repository folder)

```powershell
cd server; npm install; cd ..
node server/db/migrate.js --status
node server/db/migrate.js
node server/db/load-workbook.js --file addin/dev/demo-data.js --global TACHETER_DEMO --tenant demo --name "Demo greeting cards" --replace
node tests/run-all.js
```

## Rules

- **Only inputs are stored.** Calculated columns (the Excel formulas) are worked out in `shared/derive.js` (to come) and never stored.
- **Every business table has `tenant_id`, protected by row-level security.** The app logs in as `antic_app`, which can't bypass it. Each request sets `app.tenant_id` and `app.user_id` with `set_config(..., true)` inside its transaction.
- **Each table carries `created_at/by`, `updated_at/by` and `row_version`, all set by a trigger.** Every insert, update and delete is written to `app.audit_log`, except the Ledger rows.
- **Links are composite (tenant_id, id) foreign keys, checked at commit (deferred),** so related rows can be saved in any order within one transaction.
- **Schema changes go in a new numbered migration** (`db/migrations/002_….sql`). Don't edit a migration that has been applied. Update `shared/schema.js` to match.
- **Development uses demo data only.** Tache's real data is loaded only after the parity tests pass on it, and never into a database on a shared machine.
