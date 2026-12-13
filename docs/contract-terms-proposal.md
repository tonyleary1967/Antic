# Contract terms: proposal (03/12/2026)

Goal: any commercial term, for a customer or a supplier, has the right effect on revenue, cost, dates and cash, and a new kind of term is set up as data rather than written into formulas. This is item 2 of the plan in CLAUDE.md.

## 1. How terms work today

| Term | What it does now | Problem |
|---|---|---|
| **Payment** (days to pay) | `Entities[PaymentDays]` (TERMVALUE) moves the customer's settlement date. Supplier days come from `ProductElements[PayDays]`, and a product pays on the *shortest* of its elements' days. | No "end of month" terms (for example 30 days EOM). Suppliers are paid per product rather than per supplier and element cost. |
| **Currency** | Fills in the order's currency. | **The money is never converted.** An order "in USD" is valued at the GBP product price, and `FXRate2GBP` isn't used. |
| **Returns** (max %, window) | **Copied** onto the order when it's entered. | Changing the term later doesn't change existing orders, and imported orders don't get it. |
| **Fee** (per unit or %) | Copied onto the order, like Returns. | Same as Returns. |
| **Interest** (late payment) | Nothing. | Has no effect. |
| **Penalty**, **Period** | Nothing. | Have no effect. |
| **Factoring** | A business-wide parameter on the Dashboard. | Real factoring is per customer (or per facility). |
| **Discount**, **Licence** | Typed on each order only. | Customer discounts and royalties are really contract terms. |
| **Debtor / creditor delay** | Added to every customer's or supplier's days. | Fine as a "what if"; it stays. |

Two more gaps:
- No VAT on fees and licences.
- Terms can't change over time. A new contract from 1 April can only be shown by editing the old one, which also rewrites the past.

## 2. The proposal

### 2.1 Term kinds: a fixed catalogue of behaviours
Each term type becomes a **kind** with a fixed list of parameters and a defined effect. Users still create their own terms ("Payment - 60 days EOM", "Boots rebate 2.5%"), but each term is built from a kind, so the model always knows what it means. The catalogue is kept in one place (`T.TERM_KINDS`).

| Kind | For | Parameters | Effect on the model |
|---|---|---|---|
| Payment | customer, supplier | days; counted from invoice or from end of month | Cash date of every invoice |
| Deposit | customer, supplier | % of order; days before or after order date | Part of the cash moves to the order date; the rest on the payment term |
| Trade discount | customer | % off list price | Revenue (the order's own discount still overrides) |
| Settlement discount | customer, supplier | % off; if paid within N days; % of invoices that take it | Earlier cash for those invoices; the discount is a finance cost (customer) or income (supplier) |
| Rebate | customer, supplier | % of sales or purchases; paid monthly, quarterly or yearly; optional threshold | Accrued each month against revenue (or cost); cash at each settlement |
| Returns (sale or return) | customer | max %; window in days; % of stock value recovered | Revenue credit when the window closes; recovered stock reduces cost |
| Unit / listing fee | customer | £ per unit or % of sales | Cost of sales; taken off what the customer pays; with VAT |
| Marketing contribution | customer | % of sales; paid how often | Overheads (marketing); cash out at each settlement |
| Factoring | customer | % advanced on invoice; fee % | Per-customer cash split and fee (the Dashboard values become the default) |
| Late payment | customer, supplier | expected days late; interest % a year (optional) | Moves cash later; optional interest as income (customer) or cost (supplier) |
| Currency | customer, supplier | currency | Invoices in that currency, converted to GBP at the FX rate (see decision 1) |
| Royalty / licence | supplier (licensor) | % of net sales or £ per unit; which products; paid how often | Cost of sales; cash to the licensor at each settlement |

Penalty and Period have no clear meaning yet. They would be dropped unless you can tell me what they're for.

### 2.2 Which term applies to an order
For each kind, the first match wins:

1. **The order itself**: an override typed on the order (discount, returns, fees, as now).
2. **The customer's own contract** (EntityContracts), valid on the order date.
3. **The customer type's default**, for example all "Key Account" customers. (New.)
4. **The business default** (the standard terms).

Contracts gain **Start** and **End** dates. A new contract from 1 April then applies to orders from 1 April, and earlier orders keep the old one.

### 2.3 Live, not copied
The order screen still *shows* the terms it will use, but it no longer copies them into the order. Budget and Forecast orders always use the current terms, so changing a contract updates the plan. Actuals keep what QuickBooks says.

### 2.4 Where the calculation happens
- **Build model works it out:** the Ledger build (`ledger.js`) works out every term's effect, rather than Excel columns on the Orders sheet. The Orders sheet keeps simple columns for checking (value, cost, dates).
- **Cases can vary terms:** a parameter case can then also change a term, such as "Boots rebate rises to 4%" or "all customers 15 days later".
- **New Ledger lines:** Rebates, Settlement discounts, Marketing contributions and Royalties. Every line still balances against Debtors, Creditors and the bank, so the balance sheet check stays at zero.
- **Panel reports:** the Analysis screen gets a **"Term"** dimension, so you can see what each term costs.

### 2.5 Checking it
- **Worked examples:** each kind gets a small test case (one order, known answer), run with Node, covering revenue, cost, VAT, the cash dates and the balance sheet check.
- **Figures that should stay the same:** on the demo data, Build model before and after must agree except where the new rules deliberately differ (currency, returns timing). Each difference is explained.
- **Docs:** `docs/ledger-rules.md` is updated.

### 2.6 Existing workbooks
- **Repair adds the new pieces:** Workbook set-up adds the new columns (contract Start and End, term kind) and the new kinds' standard terms.
- **Orders keep their copied values:** the Returns and Fee values already copied onto orders are kept as order overrides, so nothing changes unless you clear them. Orders can be "reset to the customer's terms" in bulk.

## 3. Currency (user's decision, 03/12/2026)
**Rule:** everything is stored in the currency it was entered in. The Currency term only sets the default currency shown on the order, and the user can choose another. Amounts are converted only when a report is shown, into the reporting currency the user picks.

What this means for the build:
- **Orders:** the order's prices, fees and values are in the order's currency. Nothing on the order is converted.
- **Overheads, payroll and funding:** these already have their own currency, which stays as entered.
- **Ledger:**
  - Each Ledger row gets a **Currency** column, and its amounts stay in that currency.
  - The Ledger is still built per scenario, version and case. It doesn't convert anything.
- **Reports:**
  - The panel's reports and the report sheets get a **Reporting currency** picker. It defaults to the Business parameter (which finally has an effect).
  - Every row is converted with the FX rates table at report time. All rows use the same set of rates, so the balance sheet still balances.
  - Dated rates and FX gains and losses come later, if wanted.
- **Conversion:** FX rates are held against GBP, and other pairs go through GBP (for example, USD to EUR = USD→GBP × GBP→EUR).
- **The same rule for every entry (user, 03/12/2026):**
  - **Customers and suppliers:** each gets a default currency when it's added. It's held as the Currency term in their contract.
  - **Products:** each gets a default currency when it's added.
  - **Element sources:** the currency comes from the supplier's contract. It can be overridden for that source, and the costs are stored in it.
  - **Entry screens:** each shows the default currency first; the user can pick another. The entry is stored in the chosen currency.
  - **Conversion:** only in reports, where all amounts must share one currency.
- **What follows for costs:** the cost of an order is booked per element source, in that source's currency, against its supplier, and paid on that supplier's payment term. This replaces today's single product cost paid on the shortest days.
- **Where a conversion can't be avoided:** a product's suggested price comes from its element costs, which may be in several currencies. Working it out needs today's rates. That's a calculated suggestion, not a stored entry.
- **Product prices (user's choice):** convert, then store. An order whose currency differs from the product's shows the product price converted at the current rate. The user can change it, and the order stores that price, in its own currency, as an entered value. Imports do the same.

## 3a. Build order
1. **Currency everywhere.** Built on 03/12/2026 (details in CLAUDE.md) and confirmed in Excel the same day.
   - **New columns:** Products, Employees and Funding get a Currency column, defaulting to the reporting currency.
   - **Entry screens:**
     - Customers and suppliers: a currency choice, held as their Currency term.
     - Element sources: the currency defaults from the supplier.
   - **Product cost:** BaseCost and the price are worked out in the product's own currency.
   - **Orders:** an order in another currency stores its converted price.
   - **Ledger:** gets a Currency column and books cost per element source and supplier.
   - **Reports:** a reporting-currency picker in Analysis and on the report sheets.
   - **Existing workbooks:** Repair updates the changed formulas.
2. **The term kinds engine and term resolution.** Built on 03/12/2026 (details in CLAUDE.md) and confirmed in Excel on 04/12/2026.
   - the order, then the contract (dated), then the customer type, then the default
   - live terms
   - the payment, returns and fee kinds first
   - **What was built:**
     - `T.TERM_KINDS` (model.js) describes each kind's parameters and effect. The Commercial terms screen offers them.
     - Payment gains "Counted from" (Invoice date or End of month).
     - EntityContracts gains Start and End.
     - DefaultTerms (Relationship, TypeID, TermID, Start, End) holds type and business defaults, edited from Commercial terms → Default terms.
     - `T.termResolver` resolves a term; the Ledger, the Orders screen and overheads use it.
     - Orders keep their returns and fee blank (= live). Old copied values stay as overrides until "Use contract terms" clears them.
   - **Not done:** cases can't vary terms yet, and there's no "Term" dimension in Analysis yet. Both are planned with step 3.
3. **Discounts and rebates.** Built on 04/12/2026 and confirmed in Excel the same day.
   - **New kinds:** Discount (trade discount, customers), Settlement discount (discount %, paid within N days, take-up %) and Rebate (%, paid yearly, quarterly or monthly, optional threshold, days after the period end). Their term types are added to older workbooks automatically.
   - **Orders:** the Discount field has "From the customer’s terms / Set for this order", like Returns. Blank = the terms. "Use contract terms" also clears a 0% discount where the customer has a Discount term.
   - **Ledger:** new lines Trade discounts and Rebates (Revenue), Settlement discounts and Settlement discounts received (Finance), and Supplier rebates (Cost of sales). Details in `docs/ledger-rules.md`.
   - **Cases vary terms:** Parameter cases can change any number in a term the model uses (stored as `Term|<TermID>|<parameter>`).
   - **Term dimension:** the Ledger has a Term column, and Analysis can break down or filter by "Contract term". A new measure, "Discounts and rebates".
   - **Not done:** settlement discounts and rebates for overheads; tiered (stepped) rebates.
4. **Factoring and deposits.** Built on 04/12/2026 and confirmed in Excel the same day.
   - **Deposit** (customers and suppliers): Deposit %, Days from order (negative = before). That share of the invoice, with VAT, is paid on the order date plus the days, and the rest on the payment term. It applies to every scenario.
   - **Factoring** (customers): Advance %, Fee %. The advance is paid on invoice, the balance (1 − advance − fee) when the customer pays, and the fee is a Finance cost. It replaces the Dashboard factoring for that customer; 0 and 0 means not factored. The Dashboard values stay as the default for customers with no term. It applies to every scenario.
   - The Orders screen shows both under the customer's name. Cases can change their numbers.
5. **Royalties, marketing contributions and late payment.** Built on 04/12/2026 and confirmed in Excel the same day. Item 2 (contract terms) is complete.
   - **Royalty** (licensors, in their own contract only, not defaults): Royalty % or Amount per unit, Products (optional list of SKUs or names), Paid, Days after period end. It applies to plan orders with no licence fee of their own and is booked as Royalties (Cost of sales) per licensor and period.
   - **Marketing contribution** (customers): Contribution %, Paid, Days after period end. Booked as Marketing contributions (Overheads) per period.
   - **Late payment** uses the existing Interest type: Days late (every scenario, all payment dates) and an optional Interest rate a year (plan invoices that aren't factored; Finance income or cost).
   - With this step every kind in section 2.1 is built. Penalty and Period still do nothing.

Each step is tested with Node and in the browser, then uploaded for Excel testing before the next.

## 4. Other decisions
These questions weren't answered. Unless the user says otherwise, the build uses the recommended choice:
1. **Which kinds first:** the ones in the workbook now (payment with end-of-month, returns, fees), then discounts and rebates, factoring and deposits, royalties and marketing.
2. **Effective dates on contracts:** yes (recommended).
3. **Live terms for plans, as in 2.3:** yes (recommended).
