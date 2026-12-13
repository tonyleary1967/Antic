# Antic Excel add-in

The add-in is the web-based data entry for Tacheter. It's a panel inside Excel that reads and writes the tables in the Antic workbook (V11 or later) through Office.js. It works the same in Excel for Windows, Excel for Mac and Excel on the web.

There's no build step. The add-in is plain HTML, CSS and JavaScript, so you can edit the files directly.

```
addin/
  manifest.xml          tells Excel where the add-in lives (the ribbon button and panel address)
  src/taskpane.html     the panel
  src/styles.css
  src/js/util.js        dates (UK), numbers, small DOM helpers
  src/js/model.js       parameter list, ID formats
  src/js/store.js       data layer: Excel (Office.js) or sample data
  src/js/app.js         start-up, menu, navigation
  src/js/records.js     list-and-form builder used by the overheads, payroll and funding screens
  src/js/screens/       one file per screen
  assets/               icons
  dev/mock-data.js      sample data exported from V11 (browser preview only)
```

## Screens
| Screen | Status |
|---|---|
| Business parameters | Done: plan dates, adjustments, NI, cash-flow delays, factoring, currency and VAT |
| Customers and suppliers | Done: search, add, edit, delete when unused, and adding or removing contract terms |
| Commercial terms | Done: search by name or type, add, edit, duplicate as a variant, delete when unused, and parameters with units |
| Products | Done: products with their elements (bill of materials) and a live cost and price, plus the element library with supplier sources and cost breaks |
| Orders | Done, following `docs/order-entry-redesign.md`: filter by scenario and version, add, edit, duplicate (e.g. for a new version), delete, with a live order summary and dates |
| Overheads | Operating costs by account (scenario, version, frequency, dates, VAT, payment days) with a live total, plus tabs for the chart of accounts and the account groups (which set the P&L section) |
| Payroll | Employees with salary, bonus, pension and benefits, for all scenarios or one, with the monthly cost (salary after the pay review, employer NI, pension) |
| Funding | Equity, loans (interest and repayment months) and grants, by scenario |
| Reports | **Build model** writes the Ledger table (see `docs/ledger-rules.md`) and shows the headline figures for a scenario and version: revenue, gross and net profit, closing and lowest bank, funding needed, plus a balance sheet check. It says when the Ledger is out of date. It also writes the P&L, Income & expenditure, Cash flow and Balance sheet sheets (`src/js/report-sheets.js`): live formulas with scenario and version pickers, monthly, yearly and plan totals, and a comparison column. |

The last three use a shared list-and-form builder, `src/js/records.js`: each screen describes its table and fields, and the builder does the list, filters, form, validation, save, duplicate and delete.

## Try it in a browser (sample data, nothing saved to Excel)
1. Run the small local web server:
   ```bash
   powershell -ExecutionPolicy Bypass -File tools/serve.ps1
   ```
2. Open http://localhost:8321/src/taskpane.html.

The badge in the top right says **Sample data**. Changes are kept in memory only, until you reload the page.

To refresh the sample data from the workbook, run `tools/export-mock.ps1`.

## Run it inside Excel
Excel loads add-ins only over **HTTPS**, so the `addin` folder has to be served from an https:// address. There are two ways.

### Option A: hosted online (in use: GitHub Pages)
There are two sites, a **live** one that the businesses use and a **test** one that only your own Excel installs. Their addresses are in `tools/hosting.json`, and the full guide is `docs/hosting.md`. The code is public, but no business data is in it: the data stays in the workbook, and the sample data in `dev/` is never uploaded.

To publish a change to the screens:
1. Run `& tools\build-publish.ps1 -Channel test`, upload everything inside `publish\test\site` to the `antic-test` repository (Add file → Upload files → commit), and try it in Excel as **Antic (test)**.
2. Then run `& tools\build-publish.ps1 -Channel live` and upload `publish\live\site` to the live repository. The new version is live a minute or two later.

Each run also writes that site's manifest to `publish\<channel>\manifest.xml` (and inside the site, for admins to deploy from `<address>/manifest.xml`) and to `addin\manifest-<channel>.xml`. You only need to install a manifest again if the address changes.

If Excel doesn't pick up a changed manifest (no Antic button, or the old address still used): close Excel, delete or rename `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` (Excel's add-in cache, rebuilt on start), reopen, then choose Home → Add-ins → Developer Add-ins → Antic once. After that the button stays on the Home tab.

Installing the hosted manifest in Excel:
   - **Excel on the web:** Insert → Add-ins → Upload My Add-in → choose `manifest.xml`.
   - **Excel for Windows (this PC):** from the shared-folder catalog `%USERPROFILE%\TacheterCatalog` (`manifest.xml` is live, `manifest-test.xml` is test): Home → Add-ins → More Add-ins → Shared Folder.
   - **Excel for Windows (another PC):**
     1. Put `manifest.xml` in a network-shared folder.
     2. File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs → add the share and tick *Show in Menu*.
     3. Insert → My Add-ins → Shared Folder.
   - **Excel for Mac:** copy `manifest.xml` to `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/` (create the `wef` folder if it isn't there), then restart Excel. Antic then appears under Insert → My Add-ins.
   - **Several users:** a Microsoft 365 admin can deploy the manifest to everyone from the admin centre (Integrated apps).

### Option B: local test server on one PC
This needs Node.js. It also installs a trusted local HTTPS certificate on the PC, which is a security change you approve when it's installed.
```bash
npx office-addin-dev-certs install
```
```bash
npx http-server addin -S -C %USERPROFILE%\.office-addin-dev-certs\localhost.crt -K %USERPROFILE%\.office-addin-dev-certs\localhost.key -p 3000
```
Then install `manifest.xml` as in Option A, leaving the addresses as `https://localhost:3000`.

### Using it
1. Open `TACHE TOOL V11.xlsm`.
2. On the Home tab, click **Antic**.

The badge says **Live** when the panel is connected to the workbook. Everything you save goes straight into the tables, so Excel's own Undo and Save work as normal.

## How saving works
- **New rows** are written to the input columns only. Formula columns keep their formulas, so the workbook calculates everything else.
- **IDs come from the next free number** for the prefix: C### customers, V### suppliers, ET#### contract links.
- **Entities can be deleted only when unused:** a customer or supplier that has orders or element sources can't be deleted.
- **One payment, currency and returns term per entity:** adding a second term of one of those types replaces the existing one.
- **Terms are shared:** a term's values apply to every customer and supplier linked to it. For different values, **Duplicate** the term and link the copy. A term's type is fixed while it's in use, and it can be deleted only when unused.
- **Required parameters:** Payment terms must have "Days to pay" and Currency terms must have "Currency", because the Entities table reads them by name. Percentages are typed as percentages (50) and stored as fractions (0.5).
- IDs: CT### terms, TP#### term parameters.
- **Products:** the cost and price shown while editing mirror the workbook formulas. Each element is costed at its most expensive active source (break 1 unit cost, converted to GBP with AppliedFx), the base cost is the sum of the lines, and the selling price is base cost ÷ (1 − margin), before the sell price adjustment. A product used by orders can't be deleted, and nor can an element used by products. IDs: P### products, PE### product elements, E### elements, ES### sources.
- **Overheads:** amounts are net of VAT and per occurrence (a negative amount is a refund or credit). Frequency is Lump sum, Monthly, Quarterly or Annual from the start date until the end date (blank = plan end). Blank payment days use the supplier's payment days, or the creditor delay. An account used by overheads can't be deleted, nor a group that has accounts. IDs: OH#### overheads, A### accounts, G## groups.
- **Payroll:** Scenario "All" applies the employee to every scenario; a single scenario is for planned hires or leavers. Amounts are per year. IDs: EM###.
- **Funding:** IDs: F###. A loan needs its repayment months.
- **Orders:** only the input columns are written; the workbook calculates values and dates. The summary and dates on screen mirror those formulas, before the scenario adjustments (SP_Adjust, CP_Adjust). The scenario comes from the status (RevStatus: Ordered = Forecast, Firm = Actual, Budget = Budget, and so on). Choosing a customer fills in the currency, returns and unit fee from their contract terms. Percentages are typed as percentages and stored as fractions. IDs: O###.
