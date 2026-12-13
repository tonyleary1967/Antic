# Antic online: database design proposal (2026-12-13)

## Status

**Decided 2026-12-13:** the user chose all the recommended answers in section 9.

**Steps 1 and 2 built 2026-12-13** (section 8):
- **Schema:** `shared/schema.js`, generated once from the template and the panel's table lists, then adjusted by hand: FXRates gets a stored ID; term parameter and case values use type `value` (jsonb, so a number stays a number); ElementSources' Q1/CostQ1 come from the first SourcePrices break.
- **First migration:** `server/db/generate.js` writes `001_initial.sql`, and `server/db/migrate.js` applied it to `antic_dev`. It has 36 business tables, plus parameters, memberships, the Ledger builds and rows, tenants, people and the audit log, with 42 deferred links.
- **The demo loaded** by `server/db/load-workbook.js`: 3,352 rows and 22 parameters, with 51 price breaks made from Q1–Q3. No problems were reported.
- **Tests:** `tests/dbtest.js` (19 checks) proves:
  - the separation between businesses;
  - row_version, who-changed-it and the change history;
  - links checked at commit;
  - the Sale/Return and scenario checks;
  - blank values kept as blank;
  - number-typed parameters;
  - no direct access to people.

**One change from section 3c:** numbers are stored as `numeric` without a fixed number of decimals, so values match Excel exactly; a fixed 4 decimals would round unit costs.

**Step 3 built 2026-12-13:**
- **The code:** `shared/derive.js` works out all 72 calculated columns, the AppliedFx rates, and the Q1/CostQ1 that come from price breaks. It follows Excel's habits: lookups match text without regard to capitals and take the first match; an empty lookup result counts as both blank and 0; errors are NaN and carry through.
- **The test:** `tests/derivetest.js` compares every calculated cell with Excel's own value. **All 76,286 cells match.**
- **Where Excel's values come from:**
  - `tools/make-parity-workbook.ps1` copies the demo into a folder outside OneDrive, adds the template's missing columns and DefaultTerms, writes every current template formula, and lets Excel recalculate.
  - `-Extras` adds a variant (pack of 6), a USD product, import duty (a supplier's own term and a supplier-type default), a product with no source (#N/A), and orders with % fees, £/unit licences, a list price, overrides and returns.
  - `tools/export-mock.ps1` then exports it to `addin/dev/parity-data.js`, which isn't in git.
- **The older exports aren't used:** `demo-data.js` and `mock-data.js` predate the currency and duty formulas.
- **Rebuilding the export:**
  1. Dump `T.TEMPLATE` to JSON, with its tables (columns n/f/input) and names.
  2. Run `make-parity-workbook.ps1 -Source 'demo\Tacheter Demo.xlsm' -Out <scratch>\parity-demo.xlsm -TemplateJson <file> -Extras`.
  3. Run `export-mock.ps1 -Source <scratch>\parity-demo.xlsm -Out 'addin\dev\parity-data.js' -Global TACHETER_PARITY`.
- **A bug found along the way:** old Q2/Q3 columns holding 0 and £0 were becoming a "0 units at £0" first price break. `T.oldBreaks` (stock.js) now counts Q2/Q3 only when they have a quantity. That's an add-in fix too, for sources that have no SourcePrices yet.

**Step 4 built 2026-12-13:** the API. It's plain Node with no framework, in `server/api/` (see `server/README.md`).
- **Loading:** `loadTables` returns the stored columns plus the calculated ones (from `derive.js`) and each row's version.
- **Saving:** add, update and delete work as the panel's `T.store` does. An update carrying an older version is refused, saying who changed the row and when.
- **Parameters:** read and write.
- **Build model:** a server job. The add-in's own `readModelInputs` and `buildLedger` run unchanged through `DbStore`. The rows are written with `json_populate_recordset`, and the current build and the one before are kept. The demo builds 104,508 rows in 8.5 s.
- **Sign-in:** a stand-in for this PC only, using headers.
- **Tests:** `tests/apitest.js` makes 29 checks on a throwaway business called `apitest`.

**One change from §3a:** the screens keep choosing new IDs, because they link new rows to them straight away. The API adds rows to one table at a time per business and refuses an ID that already exists, with a "reload and try again" message, so nothing is overwritten. A record sent without an ID gets the next one.

**Step 5 built 2026-12-13:** the screens run on the local API. This completes the local build's first pass (§8).
- **The online store:** `addin/src/js/api-store.js` (`T.ApiStore`) is a `T.store` that calls the API.
  - It keeps each row's version from the last load and sends it with each save.
  - Excel-only calls do nothing, and reading the Excel selection explains it only works in Excel.
  - `T.createStore` picks it for `taskpane.html?online`. The API serves that page at `http://localhost:8322/`.
- **Sign-in (stand-in):** `?tenant=` (default `demo`) and `?user=` (default `dev@localhost`). `T.signInOnline` (access.js) signs that person in as System admin with no PIN. The Users tab explains that people will sign in with Microsoft. Roles work: the presets are created on first use, as in Excel.
- **Reports → Build model:** runs `store.serverBuild` (the server job), then reads the Ledger back. The links to Excel sheets are hidden online.
- **Checked in the browser:**
  - Every screen opens online.
  - An order edit saves.
  - A colleague's save in between is caught: "O2707 was changed by colleague@example at … Reload to see their change".
  - Build model gives 104,508 rows in 7.6 s, "Up to date".
  - Budget 26-27 revenue is £2,121,699, and Forecast is £2.19m in Analysis. Both match the demo's figures, and the balance-sheet check passes.
  - The `?demo` sample preview is unchanged.
- **Not online yet:**
  - adding and inviting people (that comes with Microsoft sign-in);
  - "Send to sheet" and the Excel report sheets (they belong to Excel);
  - reading the selection on Import.

  The Analysis screen loads the whole Ledger (about 100k rows) into the browser. That's fine locally, and moving reports to the server is a later step.
- **Demo data note:** some Euro orders can't be saved until a list price is entered. That's the add-in's existing rule for cross-currency orders; the demo predates it.

## 1. What has to move

An inventory of the add-in (template.js, the panel-created tables and the Ledger):

| Group | Tables | Notes |
|---|---|---|
| Trading | Entities, EntityTypes, Products, ProductElements, Elements, ElementSources, ElementTypes, Orders | Most of the Excel formulas are here (5 in Products, 8 in ProductElements, 6 in ElementSources, 27 in Orders) |
| Terms | CommercialTerms, TermParameters, EntityContracts, TermTypes, DefaultTerms | |
| Stock | StockPurchases, OpeningStock, SourcePrices, StockRules, StockAdjustments | Already panel-made, with no formulas |
| Costs and funding | Accounts, AccountGroups, Overheads, Employees, Funding | Payroll is sensitive |
| Money | FXRates (input), AppliedFx (formula) | |
| Modelling | 49 named parameters (`_PlanStart`, `VatRate`, `SP_Adjust`…), Cases, CaseValues | 22 of the names are only drop-down lists (`_CustomerIDs` and so on), which a database doesn't need |
| Output | Ledger (29 columns, about 104,000 rows per build on the demo), ReportDefs, Dashboards | |
| Admin | Roles, RolePermissions, Users, ImportMaps, Imports, ImportChanges, Feedback | |
| Fixed lists | TxStatus, Sections, Relationships, EntityStatus, AppliesTo, ParamUnits, OrderTypes, RevStatus, TxTypes, FeeBasis, Scenarios, Frequencies, FundingTypes, Fx | |

That's about 43 tables. They're already normalised, with stored IDs and links by ID (the 2026-11-27 decisions). The move is mostly mechanical. The real work is the calculated columns (section 4).

## 2. Principles

1. **The screens keep working unchanged.** They read and write through `T.store`. A new `ApiStore` gives them the same rows, with the same column names ("Order Date", "Customer ID") and the same calculated columns, so the screens and `buildLedger` need no rewrite.
2. **One definition of the schema.** A new file, `shared/schema.js`, lists every table and column: its database name, Excel name, type, required or not, and links. The SQL migrations, the name mapping in the API, the import of workbook data and a check against the Excel template are all generated from it. Nothing is written by hand in two places.
3. **Only inputs are stored.** Calculated columns are worked out in shared JavaScript (section 4), as the Ledger already is. They're never stored, so they can't go stale.
4. **Every business's data is separate.** Every row carries `tenant_id`, and PostgreSQL row-level security only shows rows for the business the request is for. The app's login can't get round it (already set up: `antic_app` is NOBYPASSRLS).
5. **No ORM or heavy framework.** Plain SQL migrations and the small `pg` driver keep it readable and portable, in the same spirit as the add-in.

## 3. Tables, keys and types

### 3a. Keys: keep the existing IDs (recommended)
- **Primary key = (tenant_id, existing ID)**, for example `('tache', 'C021')`. The IDs Antic already uses (C021, P014, CT005, SA0003…) stay the keys.
- Everything that refers to them keeps working: links between tables, case references (`Term|CT005|Fee %`), import Source Refs, saved report filters, the Ledger's SourceID, and Undo's ImportChanges.
- **New IDs are given out by the API, not the screen.** Today a screen works out "the next C number" itself. That breaks once two people add customers at the same moment, so the API will hand out the next number from a per-business counter. The screens ask for an ID instead of working it out.
- The alternative is new hidden numeric keys plus the old IDs as codes. That's more conventional, but every link, case reference and saved filter would have to be translated. It isn't worth it.

### 3b. Names
- Database tables and columns use snake_case (`orders.order_date`, `orders.customer_id`).
- `schema.js` maps them to the Excel names, so the screens see "Order Date" as now.

### 3c. Types

| Excel | Database | Notes |
|---|---|---|
| Date (serial) | `date` | The API converts to and from Excel serials, which the screens use now |
| Money, cost, price | `numeric(18,4)` | Exact. No floating-point drift |
| Percent | `numeric(9,6)` as a fraction | 0.25 = 25%, as in Excel |
| TRUE/FALSE with blank meaning "use the terms" | `boolean`, null allowed | **Null is kept as null.** Blank Returns Enabled, Unit Fee and Discount mean "from the customer's terms", so it must never be turned into FALSE or 0 |
| Drop-down from another table | foreign key | For example `orders.customer_id` → `entities` |
| Fixed list (Scenarios, TxTypes, Relationships…) | `text` with a check | These lists are part of the model's rules |
| JSON text (report definitions, dashboard items, import maps, an import's Before) | `jsonb` | |

### 3d. Lists that businesses edit (recommended: per business, seeded)
- **Per business, and editable:** EntityTypes, ElementTypes (with Stocked and AccountID), TermTypes, RevStatus, AccountGroups and Accounts. These are seeded from the template when a business is created, as Workbook set-up does now.
- **Fixed in code:** Relationships, AppliesTo, Scenarios, TxTypes, FeeBasis, Frequencies, FundingTypes, ParamUnits, Sections, TxStatus and EntityStatus.

### 3e. Parameters
- **The 27 real parameters** (`_PlanStart`, `Plan_End`, `VatRate`, the NI bands, `SP_Adjust`, `StockLossPct`…) go in one `parameters` table: business, name, then a number, date or text value.
- The API returns them through the same `readValues` the screens call now.
- The 22 `_…IDs` list names aren't stored; they're just queries.

### 3f. Users and sign-in
- **Platform tables (not per business):**
  - `tenants`: the businesses;
  - `people`: a Microsoft account, by its Entra tenant ID and object ID;
  - `memberships`: a person, a business and a role.
- **Per business:** Roles and RolePermissions, unchanged (the Area and Level checks stay).
- **The PIN goes:** Microsoft sign-in replaces it. The `tacheter|` PIN hash stays only in the Excel add-in.
- **Payroll:** the API, not just the screen, refuses employee rows to anyone without Payroll access.

### 3g. The Ledger
- **Two tables:**
  - `ledger_builds`: business, build time, input fingerprint, who ran it, how long it took;
  - `ledger_rows`: the 29 columns plus `build_id`.
- **Writing a build:** it's written with PostgreSQL's bulk COPY (100,000 rows in a few seconds) in one transaction. Readers keep seeing the old build until the new one is complete.
- **Indexes:** on (tenant, build, scenario, version, case, period), which the reports filter on.
- **How many builds to keep (recommended: the current one and the one before).** That allows a future "what changed since the last build" report. Older builds are deleted automatically.

## 4. Calculated columns: the main piece of work

Every Excel formula becomes a JavaScript function in `shared/derive.js`. It's used by the API when rows are read, and by the browser preview, so both show the same figures.

| Table | Calculated columns | Difficulty |
|---|---|---|
| Accounts, Entities, CommercialTerms, TermParameters, EntityContracts, Overheads, ProductElements (names) | Lookups of a name or type by ID | Easy |
| Entities | Currency, PaymentDays (from the contract terms) | Easy: `T.termResolver` already does this |
| ElementSources | CostQ1GBP, DutyPct, DutyUnit, LandedQ1GBP | Medium: `T.landedCost` already exists |
| ProductElements | SourceID (the most expensive landed source), UnitCost, LineCost, LeadTime, PayDays | Medium |
| Products | BaseCost, SSP, LeadTime, PayTerms, Elements (variants: own rows plus the parent's × PackQty) | Medium: `T.effectiveLines` already exists |
| AppliedFx | The rate per currency | Easy |
| Orders | 27 columns: Rate, SP Full, SP Disc, Order Value, Returns, Cost, fees, Gross Profit, and the delivery, shipment, settlement and purchase dates and months | Medium. Mostly arithmetic, but the order of evaluation matters (products first) |
| Employees | AdjSalary, MonthlySalary, NI, Pension, Benefits, MonthlyCost | Easy: the model already works these out itself |

**How it's proved right:** `addin/dev/demo-data.js` was exported from Excel with every calculated value in it. A new test set (`tests/derivetest.js`) works out each calculated column from the inputs alone and compares it with Excel's own value, row by row and column by column, to the penny. The same check runs on a copy of Tache's workbook before their data moves.

## 5. Audit, editing conflicts and deletes
- **Every table gets:** `created_at`, `created_by`, `updated_at`, `updated_by` and `row_version`.
- **Change history (recommended):** one `audit_log` table, filled by a database trigger. It records who changed which row, when, and the before and after values. That answers "who changed this order?", which the workbook can't do.
- **Two people editing the same record:** a save quotes the `row_version` it started from. If someone else saved first, the screen says so instead of overwriting their change.
- **Deletes:** rows are deleted as now. The audit log keeps the deleted row, and import Undo works as it does today.

## 6. Moving data in
- **The loader:** `server/db/load-workbook.js` reads the add-in's own export format (the `demo-data.js` shape, made by `tools/export-mock.ps1`) and loads one business's tables.
- **Development:** the demo workbook into `antic_dev`.
- **Later:** a copy of Tache's workbook, once the parity tests pass on it.
- **Each table is checked on load:** missing links, unknown list values and duplicate IDs are listed rather than loaded quietly.

## 7. Columns to review before the move

These look out of use. They're kept unless you agree to drop them:

| Column | Why it looks unused | Proposed |
|---|---|---|
| ElementSources Q2, CostQ2, Q3, CostQ3 | Price breaks moved to SourcePrices on 2026-12-08. Q1/CostQ1 are kept in Excel only as a mirror for the cost formulas | Drop Q1–Q3 and CostQ1–Q3; online, the first price break is read from `source_prices` |
| Products OpeningStock | Opening stock is held per element in the OpeningStock table since 2026-12-08. The column is only carried along by the Products screen | Drop |

These look old but are still used, so they stay: Orders "Order Freq", "Repeats" (repeat orders in the Ledger) and "Entry Status".

## 8. Build order (stage 1, local)
1. `shared/schema.js`, the migration generator and the first migration, run against `antic_dev` (tables, keys, row-level security, audit trigger).
2. `load-workbook.js`, and the demo loaded.
3. `shared/derive.js` with `tests/derivetest.js` passing against Excel's values.
4. The API (plain Node): sign-in stub, `GET`/`POST`/`PATCH`/`DELETE` per table, ID allocation, Build model as a job writing `ledger_rows`.
5. `ApiStore`, with the screens running in the browser on the local API (`taskpane.html?online`), and Build model giving the same figures as the add-in on the demo.

Each step is committed and pushed, and the tests in `tests/` keep passing throughout.

## 9. Choices for the user
1. **Keys:** keep the existing IDs (C021, P014…) as the keys within each business (recommended) / new hidden numeric keys.
2. **Calculated columns:** worked out in shared JavaScript when read, proved against Excel's values (recommended) / database views in SQL (a third copy of the rules).
3. **Lists businesses edit** (types, statuses, accounts): one set per business, seeded from the template (recommended) / one shared set for everyone.
4. **Ledger history:** keep the current build and the one before (recommended) / only the current build.
5. **Change history** (who changed what, when, before and after): yes (recommended) / not now.
6. **People in several businesses** (for example you, working with Tache and later others under one Microsoft account): yes (recommended) / one business per account.
7. **Old columns** (section 7): drop them online (recommended) / keep them.
