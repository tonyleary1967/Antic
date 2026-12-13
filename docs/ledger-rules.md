# Ledger rules (first version, 28 November 2026)

**Reports → Build model** in the panel writes the **Ledger** table on the Ledger sheet. The table holds every amount the model produces, month by month. The report sheets are `SUMIFS` formulas over it. The code is in `addin/src/js/ledger.js`.

## Columns
| Column | Meaning |
|---|---|
| Scenario, Version | Rows with no version apply to every version of that scenario |
| Source, SourceID | Order, Overhead, Payroll, Funding, Marketing or VAT, plus the ID of the record (`O001/3` is the third repeat of order O001) |
| Section, Line, Account | Where the amount goes in the reports. The P&L sections are Revenue, Cost of sales, Payroll, Overheads, Finance and Other income. Funding and VAT are cash only. |
| Period, Amount, VAT | The month the P&L effect falls in, the amount (income +, cost −) and the VAT on it (output +, input −) |
| CashPeriod, Cash | The month the money moves, and the amount (in +, out −) |
| Balance | Which balance sheet line holds the gap between the P&L and the cash: Debtors, Creditors, Bank (paid at once), VAT, Loans, Equity or Stock (since 08/12/2026) |
| Case | "Base", or a parameter case (see docs/universal-reports-proposal.md). The report sheets show one case at a time (C8). |
| Customer, CustomerType, Product, Quantity, Status | From the order. Quantity is on the Sales row only (negative for a return). |
| Supplier | The overhead's supplier, or for product cost the element source's supplier |
| Term | The contract term that caused the row (04/12/2026): live returns, fees, trade discounts, settlement discounts and rebates. Blank for everything else. Analysis can break down by it ("Contract term") |
| Family, Options | SKU variants (04/12/2026): the product's family (its parent's name, or its own) and a variant's options, `Size=Large; Finish=Gold foil`. Analysis turns each option into a field to break down by. A variant's product cost is its own elements plus its parent's (times the pack size), see docs/sku-variants.md |
| Element, Saving | Stock (08/12/2026). **Element:** the element a stock row or a "From stock" cost row is for (and a bought-for-order row when it covers one element). **Saving:** on a purchase row (stock, or bought for an order), what buying at the price break reached saved against the first break, in the row's currency |
| Currency | The currency the row's amounts are in (03/12/2026). Nothing is converted in the Ledger: reports convert at the FX rates (`T.convertLedger`, and LSUM/LBAL's last argument on the report sheets) |

The balance sheet in every month is:
- **Bank** = opening bank + cash to date
- **Debtors** = what's been invoiced to customers less what they've paid
- **Creditors** = what's owed to suppliers less what's been paid
- **VAT owed** = VAT accrued less VAT paid to HMRC
- **Loans** = loans received less loans repaid

It always balances against opening bank + share capital + retained profit. The Reports screen checks this every month.

## Rules
- **Adjustment parameters** apply to Budget and Forecast, never to Actual:
  - Sell price adjust: sales, returns, and %-based fees and licences (not when the price is overridden)
  - Cost price adjust: product cost
  - Overheads adjust: all overheads
  - Marketing adjust: the ADVERTISING_PROMOTION group and marketing spend
- **Orders:** the scenario comes from the status (RevStatus). LTF (latest thinking forecast) counts as Forecast. Repeating orders (Monthly or Quarterly, with Repeats) move every date on by 1 or 3 months for each repeat.
  - **Sales** are invoiced when the order ships, with VAT at the VAT rate.
  - **Without factoring,** the customer pays on their settlement date.
  - **With factoring,** the business receives the first share when the order ships and the second share when the customer pays. The rest is a **factoring fee** under Finance.
    - **Which factoring applies (04/12/2026):** the customer's Factoring term (Advance %, Fee %: the second share is 1 − advance − fee), through the usual contract → type default → business default order. An advance and fee of 0 means not factored. Without a term, the Dashboard's Factored on delivery and Factored on settlement apply to everyone.
    - Factoring is cash timing, so it applies to every scenario.
  - **Deposits (04/12/2026):** a Deposit term (Deposit %, Days from order, which can be negative) moves that share of the invoice, with its VAT, to the order date plus the days. It applies to every scenario, like the payment term. Until the order ships, the deposit shows as negative debtors (money received in advance). Factoring and settlement discounts apply only to the rest. A supplier's Deposit term does the same for product purchases from them.
  - **Contract terms are live (03/12/2026).** `T.termResolver` (model.js) finds the term of each kind in force on the order date (each repeat uses its own date). The first match wins: the customer's or supplier's own contract (EntityContracts, with optional Start and End dates), then the default for their type, then the default for all customers or all suppliers (DefaultTerms).
  - **Customer pays** on their payment term: the shipment date plus the days to pay, or the end of the shipment month plus the days when the term counts from the end of the month, plus the debtor delay. Without any payment term, the workbook's Customer Settlement Date is used, as before.
  - **Returns and unit fees:** an order with its own values (Returns Enabled TRUE or FALSE, or a Unit Fee) uses them, as the workbook works them out. A blank order takes the customer's Returns and Fee terms, for Budget and Forecast only: returns = order value × max returns %, credited when the window (days after shipment) closes; fee = units × amount per unit, or order value × share of sales. Actual orders take only what's on them.
  - **Several fees (12/12/2026):** every Fee term valid on the order date applies, each its own Customer fees row tagged with its Term. The first level with any fee supplies them all (the customer's contract, else their type's defaults, else the all-customer defaults). A fee with a Products list (SKUs or names) applies only to orders of those products. An order's own Unit Fee replaces all of them.
  - **Trade discount (04/12/2026):** an order with no discount of its own (Discount blank, and no overridden sell price) takes the customer's Discount term, for Budget and Forecast only. Sales are booked at the list value and the discount is its own Revenue line, **Trade discounts**, with its VAT. Returns, % fees, % licences, settlement discounts and rebates are worked out on the value after the discount.
  - **Settlement discount:** for Budget and Forecast orders that aren't factored. The take-up share of each invoice is paid the term's days after shipment (or on the normal date, if that's sooner), less the discount; the rest is paid on the payment term. The discount is a **Finance** cost, "Settlement discounts", with its VAT (as a credit note).
  - **Customer rebate:** a % of net sales (invoiced less returns) for Budget and Forecast orders. Periods (monthly, quarterly or yearly) are counted from the plan start. Each period's total is worked out per customer, term, scenario, version and currency. If it's below the threshold, or not positive, nothing is due. Otherwise the rebate is accrued in each month of the period as the **Rebates** Revenue line, with its VAT, and paid the term's days (default 30) after the period ends.
  - **Returns** are credited when the return window closes, and are taken off what the customer pays.
  - **Customer unit fees** are taken off what the customer pays.
  - **Licence fees** as a % are worked out on the order value less returns (including returns from the terms).
  - **Product cost** is taken when the order ships (no stock is held). Since 03/12/2026 it's booked per supplier: each of the product's elements is costed at its chosen source's break 1 cost, in that source's currency. The elements from one supplier make one row. Each is paid on that supplier's payment term in force on the order date (with end of month if the term says so) plus the creditor delay, counted from the purchase invoice date, with input VAT. Before, the whole cost was paid on the shortest supplier's days. A product with no costed elements falls back to the order's Order Cost and purchase settlement date.
  - **Royalties (04/12/2026):** a Royalty term in a licensor's (supplier's) own contract applies to Budget and Forecast orders for the products in its Products list (SKUs or names; without the list, every product), unless the order has a licence fee of its own. It's a % of net sales (after the trade discount, less returns) or an amount per unit, in the order's currency. It's collected per licensor, term and period like a rebate (default quarterly, no threshold, paid 30 days after the period ends), booked as **Royalties** under Cost of sales against the licensor, with no VAT. A licensor can have several royalty terms; a product matched by two licensors pays both.
  - **Marketing contributions:** a customer's Marketing contribution term is a % of their Budget and Forecast net sales, collected by period and booked as **Marketing contributions** under Overheads (no VAT, not changed by Marketing adjust), paid to them after each period.
  - **Late payment (Interest term):** "Days late" is added to every payment date of that customer or supplier, in every scenario: customer settlement, supplier product cost and overheads (unless the overhead has its own pay days). With an "Interest rate" (a year), Budget and Forecast invoices that aren't factored carry interest for the days late on what's paid on the late date: **Late payment interest** under Finance, income from customers and a cost to suppliers (product purchases only), received or paid with the payment. Older Interest terms with only "Days to start" change nothing.
  - **Supplier settlement discount and rebate** (Budget and Forecast, product cost only): the take-up share of each supplier's cost is paid early, less the discount, which is **Finance** income, "Settlement discounts received". A supplier rebate is a % of the purchases from that supplier, worked out per period like a customer rebate, and booked as **Supplier rebates** under Cost of sales (a reduction), received after the period ends. Overheads don't take these terms yet.
  - **Cases can change terms:** a case value with Parameter `Term|<TermID>|<parameter name>` replaces that parameter of the term while the case is built, for every customer or supplier on the term.
  - **Currencies:** an order's sales, returns, fees and licence are in the order's currency. Overheads, payroll and funding are in their own currency. Blank means the reporting currency. VAT returns and marketing spend are worked out per currency. The opening bank is in the reporting currency.
  - **Licence fees** are paid the creditor delay after shipment. No VAT is applied to fees and licences yet.
  - **Import duty** (07/12/2026, every scenario):
    - **Which term:** the supplier's Import duty term on the order date (contract, then the default for its type, then the default for all suppliers).
    - **The line:** an *Import duty* line under Cost of sales, against the supplier, Account "Customs", in GBP, with no VAT.
    - **Amount:** Duty % × the supplier's element cost in GBP (scaled by the cost adjustment) + Charge per unit × the element units bought.
    - **Paid:** on the purchase date + Days to pay.
    - **The supplier's own line:** Product cost stays at the net cost, so its payment, deposit, settlement and rebate terms apply to the net cost only.
    - **Which source:** the source an element uses comes from the workbook (ProductElements[SourceID], the highest ElementSources[LandedQ1GBP]).
  - **Stock (08/12/2026, docs/stock-proposal.md):**
    - **Price breaks:** whatever is bought for an order is costed at the price break its quantity reaches (the element units bought), not always the first break.
    - **Stock is held per element, in lots.** Opening stock (OpeningStock) comes first, then stock purchases (StockPurchases) in delivery-date order.
      - A lot's cost is its landed cost in GBP: unit cost (its own, or the break its quantity reaches) × rate × the cost adjustment (plans), plus import duty.
      - Opening stock uses its own unit cost, or the element's worst-case landed cost at the plan start. It isn't scaled by the cost adjustment.
    - **Which stock each order uses:** orders take stock in shipment-date order (FIFO) from the lots delivered by their shipment date. Each scenario and version has its own stock: opening stock, plus that scenario's purchases (or All), from that version or with a blank version.
      - **From stock:** cost of sales is "Product cost", Account "From stock", in GBP against the lot's supplier, with Balance Stock. No cash moves.
      - **Shortfall:** whatever stock doesn't cover is bought for the order, as above.
      - **Not from stock:** returns, and orders with Fulfil "Order".
    - **A stock purchase** (in each scenario it belongs to) books two rows. Section Stock isn't in the P&L, so the purchase has no P&L effect until the stock is sold.
      - **Owed to the supplier:** Section **Stock**, line **Stock purchases**, Amount −cost with input VAT, Balance Creditors, from the delivery date. It's paid on the supplier's terms counted from delivery: deposit (from the order date), payment term, end of month, creditor delay, late days, settlement discount and late interest (plans). It also counts towards their rebate.
      - **Into stock:** +cost, Balance Stock.
    - **Import duty on a stock purchase:** paid to customs (Section Stock, line Import duty, Creditors), and the same amount goes into stock.
    - **Opening stock:** a Stock row (line Opening stock, +value at the plan start) in every scenario. It's an opening balance shown with equity, not profit.
    - **Balance sheet:** Stock (at cost) under assets. Opening stock appears with equity. The check is Bank + Debtors + Stock − Creditors − VAT − Loans = Opening bank + Opening stock + Share capital + Retained profit.
    - **Cash flow:** a "Paid for stock" section.
    - **Replenishment rules (StockRules, step 3; Budget and Forecast only, never Actual):**
      - **Scope:** a rule belongs to an element, or to a product. A product's rule applies to each of its elements, × the quantity per product. An element's own rule comes first.
      - **How purchases are planned:** each element is worked through time in its scenario and version pool. On the 1st of every month of the plan, the rule is reviewed, and orders take stock in shipment-date order.
        - **Minimum level:** if the stock expected when a purchase could arrive (now + lead time, after the orders before then) is below the minimum, buy back up to it.
        - **Cover:** if that expected stock is below the sales of the n months after arrival × (1 + buffer), buy the difference.
        - **Monthly repeat:** buy the quantity every month.
      - **Size of each planned purchase:** at least the source's minimum order (its first break), in whole units. It's costed at the break its quantity reaches, from the source the rule's Supplier picks (@worst, @cheap at that quantity, @fast, or a named source).
      - **Shortfalls:** an order whose Supply is "Stock", or blank with a rule whose Fallback is Replenish, gets a planned purchase that arrives on its shipment date. It's ordered lead time before then, or at the plan start if that's too late, in which case it arrives after the shipment and its note says so.
      - **In the Ledger:** planned purchases are booked like stored purchases, with Status **Planned**. `T.buildLedger` returns them as `planned`, and the Stock screen's Planned view lists them with "Firm up", which copies one into StockPurchases.
      - **A scenario with rules but no orders** (for example Forecast) still gets its reviews, with a blank version.
    - **Limitation:** an order with a blank Version uses its own stock pool, so in a scenario that mixes versioned orders and orders without a version, the opening stock is counted in both.
- **Overheads:** each occurrence is a cost, in its account's group and section, converted to GBP with AppliedFx and with VAT at its VAT rate. Each is paid after its own pay days, or the supplier's payment term in force on its date (including end of month), or the creditor delay. Lump sums occur once; the others repeat every 1, 3 or 12 months until the end date or the plan end.
- **Marketing spend %** is a share of each month's revenue, paid in the month.
- **Payroll:** each employee costs salary, employer NI, employer pension, and bonus and benefits ÷ 12 in every month they're employed within the plan. It's paid in the month (in practice PAYE is paid the following month). "All" employees appear in every scenario.
- **Funding:**
  - **Equity** is cash in, shown on the balance sheet as share capital.
  - **Grants** are other income, received in cash.
  - **Loans** are cash in, then repaid in equal monthly amounts from the following month. Interest is charged monthly on the outstanding balance, under Finance.
- **VAT:** calendar quarters. The net VAT for each quarter is paid (or refunded) 1 month and 7 days after the quarter ends, separately for each scenario and version.

## Report sheets
Each Build model also (re)writes four sheets: **P&L**, **Income & expenditure** (every account), **Cash flow** and **Balance sheet**.
- **Pickers:** each sheet has yellow cells at the top: Scenario (C4), Version (C5), and a comparison scenario and version (C6:C7). Changing one recalculates the sheet straight away. Your choices are kept when the sheets are rebuilt.
- **Columns:** each month of the plan, then a total for each calendar year, the plan total, the comparison scenario's plan total, and the variance. The balance sheet shows month-end values, with year-end and plan-end columns.
- **Formulas:** every figure is a formula over the Ledger, through two workbook names:
  - `LSUM(values, dates, case, scenario, version, section, line, account, from, to)`: blank section, line or account means all.
  - `LBAL(values, dates, case, scenario, version, balance, to)`: the rows of one balance sheet line.
- **Lines:** the sheets list the lines found in the Ledger, so a new account group appears after the next build.
- **Checked 28/11/2026:** the sheets were written into a copy of the workbook and calculated by Excel. Revenue, gross profit, net profit, closing bank, debtors, creditors, VAT and loans matched the panel's own sums for every scenario and version, and the balance sheet check was zero in every month.

## Not yet included
- Opening balances other than the bank and stock
- Corporation tax
- Returns going back into stock
- Order multiples (packs) on stock purchases
- VAT on fees and licences
- PAYE timing
- Bad debts
