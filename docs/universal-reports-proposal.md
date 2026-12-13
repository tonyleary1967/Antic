# Universal reports and parameter cases (proposal, 28 November 2026)

The financial reports (P&L, I&E, cash flow, balance sheet) have fixed layouts. The universal reports are generic. Any measure the model produces can be filtered and broken down by any field, over any date window, and shown as text, a chart, both, or a dashboard. **Parameter cases** let the same report compare different parameter settings.

Decided 28/11/2026:
- Reports appear both in the panel (live) and as workbook sheets ("Send to sheet", with native Excel charts).
- Parameter sets are saved as cases, and all of them are modelled at once.

## 1. The Ledger gets more detail
Each Ledger row also records:
- **Case:** "Base", or the case name
- **Customer, CustomerType:** from orders
- **Product, Quantity:** from orders. Quantity is on the Sales row only, so units aren't counted twice.
- **Supplier:** from overheads and element sources
- **Status:** the order status: Ordered, Firm, LTF and so on

The financial report sheets get a **Case** picker (default Base). The workbook names LSUM and LBAL take the case as an extra argument.

## 2. Parameter cases
- **Two new tables:**
  - `Cases` (CaseID, Name, Description, Active)
  - `CaseValues` (CaseID, Parameter, Value). Each row overrides one Dashboard parameter, for example `SP_Adjust = 5%`. Parameters not listed keep their Dashboard value.
- **A Cases screen** in the panel, to add, copy and edit cases. You pick parameters from the same list as Business parameters.
- **Build model** runs the Base case and every active case, writing them all to the Ledger. The Reports screen shows how many cases were built.

Only parameters the model reads in the panel can vary by case: price, cost, overheads, marketing, debtor and creditor delays, factoring, VAT, and plan dates. The **pay review** parameter is applied in the Employees sheet formulas, so its cases would have to be modelled in the panel too. I'd move that calculation into the model for cases.

## 3. Report definitions
A report is a saved definition, stored in the workbook (`ReportDefs`: ReportID, Name, Kind, Definition as JSON text), so it travels with the file and works on the Mac.

| Part | Choices |
|---|---|
| **Measures** (one or more) | Revenue, Returns, Net revenue, Cost of sales, Gross profit, Gross margin %, Payroll, Overheads, Finance, Net profit, Net margin %, Cash in, Cash out, Net cash flow, Closing bank, Lowest bank, Funding needed, Units sold, Average selling price, Orders (count) |
| **Filters** | Case, Scenario, Version, Customer, Customer type, Product, Supplier, Status, Section, Account group |
| **Break down by** (0, 1 or 2 fields) | Any filter field, or Period |
| **Window** | From / to (or "whole plan", "this year", "next 12 months"), shown as **one total** or **per month, quarter or year** |
| **Compare** | None, or another case, scenario or version, showing values and differences (amount and %) |
| **Show as** | **Text summary**, **Chart** (bar, stacked bar, line, area, pie), **Chart + table**, **KPI tiles** |

A **dashboard** is a named page of several reports laid out in a grid. Each one is shown as its own kind: tiles, charts, a text summary.

## 4. Where reports appear
- **In the panel:** a **Reports** area with Saved reports, a **New report** builder with a live preview, and **Dashboards**. Charts are drawn in the panel with no external libraries, so it works offline and the same on Windows and Mac. An **Open large** button shows a report or dashboard in a bigger Office dialog window.
- **In the workbook:** **Send to sheet** writes the report's figures to a sheet named after the report, plus a native Excel chart for chart kinds. The values are refreshed on each Build model. The figures are values, not formulas, because they're computed from the definition. The financial sheets stay as formulas.

The text summary is generated from the figures, for example:
> Forecast revenue for Jan–Dec 2027 is £1.24m, 8% above Budget. Gross margin is 47% (Budget 49%). Key Accounts are 62% of revenue. The lowest bank balance is −£84k in Aug 2027.

## 5. Order of work
1. **Ledger detail and the Case column.** The financial sheets get a Case picker. *(foundation)* **Done 28/11/2026.**
2. **Cases:** the tables, the Cases screen, and Build model for every case. **Done 28/11/2026.** The pay review was moved into the model, so it can vary by case. A case's VAT rate applies to sales and product cost; overheads keep their own VAT rates.
3. **Report engine:** definition in, figures out (measures × breakdown × periods × comparison). Checked against the financial sheets. **Done 28/11/2026** (`addin/src/js/analysis.js`). The figures match the verified P&L, cash flow and balance sheet totals for every scenario and version. Bank measures (closing, lowest, funding needed) are whole-business, so they appear on total lines only.
4. **Report builder in the panel:** text summary and table first, then charts (bar, line, pie) and KPI tiles. **Done 28/11/2026:** the Analysis screen has the builder plus key-figure tiles (with sparklines and the change against the comparison), a summary, charts and tables. Charts are SVG drawn in the panel (`charts.js`): bar, stacked, line, area and pie. Automatic picks a chart type from the report shape, and bank figures get their own line chart. Drawing is shared through `report-view.js` (`T.renderReport`), ready for dashboards.
5. **Saved reports and dashboards.** **Done 28/11/2026.** Reports are saved from Analysis (Save as report, Save, Delete) in the ReportDefs table, and dashboards in the Dashboards table, both on the Saved reports sheet. A report's period is a preset (whole plan, a calendar year, or chosen months), so saved reports follow the plan dates. The Dashboards screen views and edits dashboards (reports, order, normal or full width), and Open in Analysis opens a report from a dashboard.
6. **Send to sheet,** with Excel charts. **Built 28/11/2026** (`report-to-sheet.js`). It writes a sheet named "R - <report>" with the title and coverage, key figures, summary, figure tables and native Excel charts (each placed beside its data block). A1 holds a marker, so only sheets Tacheter made are ever replaced. A saved report remembers its sheet (`def.sheet`) and Build model refreshes it.

## Ready-made reports (added 28/11/2026)
Dashboards → **Add ready-made reports** adds the following, skipping any whose name already exists, plus an **Overview** dashboard:
- Headline figures (Forecast vs Budget)
- Cash and funding need
- Monthly profit trend
- Revenue and margin by customer type
- Product profitability
- Overheads by group
- Key figures by case

Breaking down by Case or Scenario sets that filter aside, and each row gets its own bank figures (T.standardReports and T.addStandardReports in saved-reports.js).

## Questions for later
- Whether cases should also be able to change **data**, such as an extra customer or an order with a different quantity, rather than just parameters. That's possible later through versions.
