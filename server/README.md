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
