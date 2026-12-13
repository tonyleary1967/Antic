# Reporting proposal (28 November 2026)

## What the brief asks for
At least these reports:
- Profit and loss
- Full income and expenditure
- Cashflow
- Projected balance sheet
- Consolidated cashflow

The Budget is the base case. Forecasts, actuals and simulated scenarios are compared against it.

## What V11 has today
- **Inputs with entry screens:** parameters, customers and suppliers, terms, products and orders.
- **Inputs with no entry screen yet:**
  - Overheads (`OOCRaw`, coded to the chart of accounts `CoA` / `AcctGroup`)
  - Payroll (`Employees` → `Payroll`, with NI and pension)
  - New capital (`NewCapitalRaw`)
- **Report sheets:** `Sales_LTF/Budget/Actual`, `COGS_LTF` and `OOC_LTF/Budget/Actual/Forecast` are monthly grid templates.
  - Their rows are filled by VBA ("Data Prep", the `LGetCost` function) using `INDIRECT`.
  - They're incomplete, and they depend on macros.
- **Not there at all:** P&L, cash flow and balance sheet.
- **Orders that repeat:** Order Freq and Repeats are stored, but nothing yet spreads a repeating order over the months.

## Proposed design: one monthly ledger, with every report built from it

```
Orders ─┐
Overheads ─┤  "Build model"  ┌─ P&L (monthly, by P&L group)
Payroll ─┤  ─────────────▶  Ledger table  ─┼─ Income & expenditure (line detail)
Capital ─┤  (add-in, JS)   (one row per  ├─ Cash flow (by cash date)
Parameters ─┘           item per month)   └─ Balance sheet (running balances)
```

1. **Ledger table** (new `Ledger` sheet). It has one row per amount per month, with these columns:
   - Scenario, Version, Source (Order / Overhead / Payroll / Capital), SourceID
   - Account (CoA code), P&L group, Line
   - Period (month)
   - Amount (accrual basis)
   - Cash period (when it's paid or received)
   - VAT
2. **Building the ledger:**
   - The add-in's **Build model** button reads the input tables and the parameters, and writes the Ledger. It uses the same rules the order screen already uses: prices, fees, returns, lead times, debtor and creditor days, the adjust parameters and factoring.
   - It expands repeating orders and spreads monthly or annual overheads over the plan months.
3. **Reports:** each report is an ordinary Excel sheet of `SUMIFS` formulas over the Ledger.
   - It has Scenario and Version pickers at the top.
   - Columns show the months, with year totals and a **vs Budget** variance.
   - The reports need no macros and no `INDIRECT`, so they work the same on Windows and Mac. PivotTables and charts can use the Ledger directly.
4. **Panel:** a **Reports** tile with these parts:
   - Build model (shows when the Ledger was last built, and flags it as out of date after an edit)
   - Scenario and Version pickers
   - Headline figures: revenue, gross profit, net profit, lowest bank balance and funding needed
   - Links that jump to each report sheet

### Why build the ledger in the add-in rather than in formulas
- Expanding repeating orders and spreading costs over months in pure formulas means large array formulas. They're slow and hard to check, and that's how the existing `INDIRECT`/VBA sheets ended up.
- The rules are already in JavaScript for the order and product screens. One implementation can be tested against the workbook.
- The cost: after changing data or parameters, you click **Build model** (one click, a few seconds). The panel shows when the ledger is out of date.

### Alternatives considered
- **All formulas (live recalculation):** no button to press, but much harder to build and maintain, and slower as the order count grows.
- **Reports only in the panel:** nothing written to Excel, but the brief has Excel do the analysis and reporting, and you'd lose PivotTables, printing and copying out.

## Order of work
1. **Entry screens for overheads, payroll and capital.** The P&L and cash flow need them. They use the existing tables, with the same pattern as the other screens.
2. **Ledger and Build model:** orders first, then overheads, payroll and capital. Each one is checked against hand calculations.
3. **P&L and Income & expenditure sheets.**
4. **Cash flow:** VAT, factoring, debtor and creditor timing, and capital.
5. **Balance sheet:** bank, debtors, creditors, stock, VAT, capital and retained profit, plus the opening balances.
6. **Consolidated cash flow, scenario comparison against the Budget, and the Reports panel.**
7. **Decided 2026-11-28:** the old `Sales_*` / `COGS_*` / `OOC_*` sheets are ignored. They only scheduled and summarised figures over time, and the new reports are built from scratch. They can be removed from V11 later; V10 keeps them.

## Inputs for overheads, payroll and capital (step 1)

### What's in the test workbook
- **Overheads:** these use the same pattern V10 used for orders.
  - `OOCRaw` holds the inputs and `OOC` copies them row by row. `OOCRaw24` is an unused old copy.
  - There are 204 rows: 200 are Actual lump sums for Jan–Aug 2026, coded "Various", and 4 are Budget or blank, recurring monthly or annually.
  - Costs are stored as negative numbers. The account code (`NC`) holds the account **name**, not its ID.
- **Chart of accounts:** `CoA` has 33 accounts in 28 groups, `AcctGroup`, with row-number IDs.
  - 9 accounts have no group: bad debt, bank charges, interest paid, meals, the two Novuna fees, office supplies, PayPal fees and consultancy fees. Their costs would fall out of the P&L.
  - Nothing says which part of the P&L a group belongs to: cost of sales, overheads or finance.
- **Payroll:** `Employees` holds role, name, start and base salary. `Payroll` calculates the monthly cost, NI and pension, but its first columns point at fixed cells (`=T5`).
  - There's no end date, and no scenario.
  - Two people have no salary.
- **New capital:** one row, Monthly from Apr to Dec 2026, Amount 100,000, with no investor name.
- **Parameters:** `Plan_End` and `OPENING_BANK` still point at the old Commentary sheet, which holds plan end 31/12/2026 and opening bank 22.45. The Dashboard says 31/12/2027 and 50,000.

### Proposed changes
These follow the same rules as the V11 data model: stored IDs, links by ID, one table per input, and positive amounts.
- **Accounts:**
  - `CoA` keeps its 33 accounts with stored IDs (A001…) and links to its group by ID.
  - `AcctGroup` gets a stored ID and a **Section** column: Cost of sales, Overheads, Payroll, Finance or Other income. This sets where each group appears in the P&L.
  - The 9 accounts with no group are given one. My suggestions:
    - bad debt → BadDebt WO
    - bank charges, PayPal and both Novuna fees → BNK_CHG
    - interest → INT_EXP
    - meals and office supplies → GENERAL_ADMIN
    - consultancy → PROF_FEES
- **Overheads:** one `Overheads` table replaces OOCRaw, OOC and OOCRaw24. Its columns:
  - OverheadID (OH0001)
  - Scenario, Version
  - AccountID
  - Supplier (an Entities supplier, optional)
  - Description
  - Frequency (Lump sum / Monthly / Quarterly / Annual)
  - Start date, End date
  - Amount (net, positive)
  - VAT rate, Currency
  - Pay days (blank means the supplier's payment days, or `_CreditorDelay`)

  Calculated columns: account name, group and section. The 204 existing rows are converted, with their signs flipped.
- **Payroll:** one `Employees` table. Its columns:
  - EmployeeID (EM001)
  - Name, Role
  - Start, End
  - Annual salary, Bonus
  - Employer pension %
  - Healthcare and Other benefit (per year)
  - Scenario ("All", or one scenario for planned hires and leavers)

  Monthly cost, employer NI and pension are calculated in the Ledger from the NI parameters and `Pay_Adjust`.
- **Funding:** one `Funding` table replaces NewCapitalRaw and NewCapital. Its columns:
  - FundingID (F001)
  - Scenario, Version
  - Source (investor or lender)
  - Type (Equity / Loan / Grant)
  - Frequency (Lump sum / Monthly), Start, End
  - Amount
  - For loans: interest % and repayment months
- **Parameters:** `Plan_End` and `OPENING_BANK` point at the Dashboard. Commentary is no longer used.

## Decisions needed
- The approach (above).
- Monthly periods across the plan (Plan Start to Plan End). Quarter and year totals come from them.
- **Opening balance sheet at Plan Start:** bank (the Opening Bank parameter exists), debtors, creditors, stock, share capital and retained earnings. Are these to be entered, or can they start at zero apart from the bank?
- **VAT:** are returns quarterly, and is the VAT cash timing needed in the cash flow?
- **Corporation tax:** include it in the P&L and balance sheet, and at what rate?
- **Stock:** for now, cost is taken when an order ships and there's no stock holding. Should OpeningStock on products be used?
- **LTF status:** it still has no scenario.
