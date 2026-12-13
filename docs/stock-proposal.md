# Stock management (proposal, 08/12/2026)

## Why
Today no stock is held. Each order's product cost is bought for that order: it's booked when the order ships, and each supplier is paid on its terms from the delivery date. The cash flow therefore misses money spent ahead of sales, such as the Christmas build, and the balance sheet has no stock. The Ledger rules list "Stock holding" as not yet included.

## What exists already (the starting point)
- **Products** are built from **elements** (ProductElements, quantity per product). Variants use their parent's elements times PackQty, plus their own.
- **Element sources** (ElementSources) give each element's suppliers: LeadTime, Currency and three price breaks (Q1/CostQ1, Q2/CostQ2, Q3/CostQ3). The model uses only break 1. Landed cost adds the supplier's import duty.
- **An element's source** is the most expensive active one (the worst case, on landed cost). A product's LeadTime is its slowest element, and an order's delivery date is the order date plus that lead time.
- **Products** has an input column **OpeningStock**, which nothing uses yet.
- **Supplier terms already handled:** Payment (with end of month), Deposit, Settlement discount, Rebate, Late payment and Import duty.

## The user's requirements (summarised)
1. **A Stock screen.**
   - Explicit stock purchases of whole products or single elements.
   - **Choosing the supplier:** by default the worst-case source, or overridden by supplier, shortest lead time, price and so on.
   - **Automatic replenishment:** to a minimum level, or to a buffer over budgeted/forecast sales, or a monthly repeat purchase.
   - **Order sizes:** a minimum order quantity (MOQ).
   - **Cash:** stock purchase cash follows lead time and the supplier's terms (deposits, duty and so on).
   - **Balance sheet:** stock is a current asset, at cost.
2. **Allocating stock to a sale.**
   - Each order is either **order-specific** (today's method) or **from stock**.
   - **From stock**, the units are costed at what was paid for them.
   - **When stock runs short,** the user chooses: buy the shortfall for this order (today's cost), or replenish under the stock rules (default supplier, MOQ, minimum level) and allocate from that.
3. **Reports.** Stock efficiency, capital tied up, and the benefit of buying in volume. That last one needs the price breaks used properly.

## Proposed design

### 1. Where stock is held: elements (recommended)
Stock is counted per **element**, because elements are what suppliers sell. Envelopes and packaging are shared by many products, and variants share their parent's elements.
- **"Buy a product for stock"** is a shortcut. It creates one purchase line per element, in the product's quantities (a variant uses its own elements plus its parent's).
- **Product stock** is shown as **"can make"**: the smallest, across the product's elements, of the element stock ÷ the quantity per product.
- **A product bought finished** (one supplier delivers the whole item) is simply a product with one element, so it fits the same model.

### 2. New tables (Stock sheet, created by the panel like the Cases tables)
- **StockPurchases** (one row per purchase line):
  - PurchaseID
  - Scenario ("All" or one) and Version
  - Status (Planned / Ordered / Received)
  - OrderDate
  - ElementID and SourceID (the supplier and lead time come from the source)
  - Qty
  - UnitCost (blank = the source's price break for this Qty)
  - Currency
  - DeliveryDate (blank = OrderDate + the source's LeadTime)
  - Note and Ref
- **StockRules** (one row per element, or per product as a shortcut for its elements):
  - **Method:**
    - None
    - Minimum level (re-order when projected stock falls below Min, up to Min + MOQ steps)
    - Cover (keep stock ≥ the next *n* months of Budget/Forecast use, + a buffer %)
    - Monthly repeat (a fixed Qty each month)
  - **Supplier choice:** Worst case / Cheapest landed / Shortest lead time / Fixed source
  - **Fallback:** what an order does when stock runs short, either "Buy the shortfall for the order" or "Replenish"
- **ElementSources** gets two inputs:
  - **MOQ** (minimum order quantity)
  - **Order multiple** (for example, packs of 500)
- **Opening stock:** per element, as a quantity and a unit cost at the plan start. The existing Products OpeningStock is offered for conversion: each product's quantity becomes its elements' quantities.

### 3. Orders
- **A new input column, "Fulfil":**
  - blank = the product's rule (from stock if it has stock rules, otherwise order-specific)
  - "Stock"
  - "Order-specific"
- **From stock:** the units are taken from the element lots on hand at the shipment date, in **FIFO** order (oldest first). Each lot keeps the cost actually paid, landed with duty, so the cost of sales is that cost.
- **When stock is short,** the rule's fallback decides:
  - **Order-specific:** the shortfall is bought for the order, as today.
  - **Replenish:** a replenishment purchase is planned early enough to arrive by the shipment date, sized by the MOQ and multiple. If it can't arrive in time, the shipment waits for it, and the screen says so.
- **The Orders screen** shows the stock available at the shipment date for each element, and lets the user pick the fallback for the order.

### 4. Build model
- **Planned purchases:** the stock rules are worked out at each build, per scenario and version, month by month (like live terms). Planned purchases aren't stored rows. The Stock screen lists them, and **"Firm up"** copies one into StockPurchases (Status Ordered), where it can be edited.
- **Ledger:**
  - **A purchase into stock:**
    - Stock asset (a new Balance line, "Stock") and supplier creditor, at the landed cost.
    - The supplier is paid on its terms (deposit, payment, end of month, late days, settlement discount and rebate), counted from the delivery date.
    - Import duty is paid to customs as now, but it becomes part of the stock cost, not an expense at that moment.
  - **A sale from stock:** "Product cost" (Cost of sales) at the FIFO lot cost, with Stock reduced. No cash moves at the sale.
  - **New Ledger columns:**
    - Element
    - Lot (the PurchaseID)
- **Balance sheet:** a **Stock** line under current assets.
  - Opening stock is an opening balance: assets = opening bank + opening stock, matched by an opening equity line.
  - The balance check still has to come to zero every month.

### 5. Price breaks (part of "the benefit of volume")
- **Any number of breaks (the user's decision, 08/12/2026).** Each source has at least one and up to any number of **Qty + Cost** pairs, instead of the fixed Q1–Q3.
  - **The table:** a new junction table **SourcePrices** (PriceID, SourceID, MinQty, Cost), in the source's currency.
  - **Moving existing data:** the existing Q1–Q3 values are copied into it once.
  - **The old columns:** ElementSources' Q1/CostQ1 become calculated (the smallest-quantity break, which is the worst case), so CostQ1GBP, the landed cost, the source pick and BaseCost keep working. Q2/Q3 are retired.
  - **Entry:** the Products screen edits the breaks as a list under each source, with "+ Add break".
- **Stock purchases** use the break their quantity reaches: the highest MinQty that is ≤ Qty.
- **Order-specific purchases:** to be decided (see the questions). Today they always use Q1, the worst case.
- **A report compares** each purchase with buying the same units at Q1: the "volume saving".

### 6. Reports (Analysis and a Stock dashboard)
- **Measures:**
  - Stock value (month-end, at cost)
  - Stock purchases
  - Cost of sales from stock and order-specific
  - Volume saving
  - Shortfalls (units bought order-specific because stock ran out)
- **Ratios:**
  - Stock days or cover (stock value ÷ average daily cost of sales)
  - Stock turn
  - Capital tied up (stock value + deposits paid − supplier creditors)
  - Slow-moving stock (no use in *n* months)
  - Excess stock at plan end
- **Dimensions:**
  - Element
  - Supplier
  - Product family
  - Lot
- **Comparing approaches:** a scenario or case can compare stock-held with order-specific (for example, a case that switches the stock rules off) to show the cash cost against the saving.

## Build order (each step tested in Node, Excel through COM and the browser, then confirmed by the user)
1. **Tables and entry:** the Stock sheet tables, MOQ and multiple on sources, the Stock screen (purchases, source choice, price-break cost, delivery date), opening stock, and the projected stock position per element.
2. **Model:**
   - Purchases and opening stock into the Ledger (Stock balance line, terms, duty in the stock cost).
   - FIFO allocation of orders with Fulfil, and the "buy the shortfall" fallback.
   - Stock on the balance sheet.
3. **Replenishment:** the rules, planned purchases at Build model, the "Replenish" fallback, "Firm up", and Orders screen availability.
4. **Reports:** the measures, ratios and Stock dashboard, plus the price-break review.

## Status
- **Step 1 built 08/12/2026:** tables, price breaks and the Stock screen. Tested in Node (`stocktest.js`, 40 examples) and the browser, and confirmed by the user in Excel on 08/12/2026. The demo figures are unchanged.
  - **The tables** (`js/stock.js`, `T.ensureStockTables`) are on the Stock sheet, created by the panel:
    - StockPurchases at B5
    - OpeningStock at Q5
    - SourcePrices at X5
  - **Change from the design: Q1/CostQ1 stay as input columns**, kept by the panel as a copy of the first three breaks (`T.mirrorBreaks`). The workbook's cost formulas are unchanged. Turning them into formulas would have meant converting input columns in live workbooks. A source without SourcePrices rows falls back to its Q1–Q3 (`T.priceBreaks`), and `ensureStockTables` copies them in once.
  - **Price breaks are kept in step by** the Products screen, product import (with undo) and Workbook set-up.
  - **MOQ is the first break's quantity** (no separate column). There's no order multiple yet.
  - **The Stock screen** (`screens/stock.js`) has three views:
    - Position (by scenario, version and date; "can make")
    - Purchases (element or product; source rule @worst/@cheap/@fast or a chosen source; price break by quantity; landed cost)
    - Opening stock (with copying from the products' old OpeningStock)
  - **records.js** gains `ensure`, `virtual` fields, `finalize` and `addRecord`, and draws long selects (more than 8 options, no groups) with `T.pickList`.

- **Step 2 built 08/12/2026** (the Ledger, balance sheet and Orders Fulfil). Confirmed by the user in Excel on 08/12/2026.
  - **Tests:** 45 Node examples in `stockledgertest.js`, the earlier test sets, the demo figures (unchanged: the demo's sources have one break each), and a browser Build model with stock on the demo.
  - **Fulfil** is a new Orders input column (template `$extraColumns`; the Orders screen adds it). The screen calls it "Supply", with two choices: blank (from stock first, then buy the rest) or "Order" (bought for this order). "Stock" is read like blank until step 3 adds the Replenish fallback.
  - **Ledger rules:** see docs/ledger-rules.md, "Stock". New Balance value **Stock**, new Section **Stock** (not in the P&L), and `T.isOpeningStock`. `T.ledgerBalances` returns Stock and OpeningStock.
  - **Report sheets:** the balance sheet gets "Stock (at cost)" and "Opening stock" (only when the Ledger has them), and Retained profit leaves out opening stock. The cash flow gets "Paid for stock".
  - **Reports screen:** a "Closing stock" tile.

- **Step 3 built 08/12/2026** (replenishment). Confirmed by the user in Excel on 08/12/2026.
  - **Tests:** 34 Node examples in `stockruletest.js`, plus the step 2 and earlier tests, with the demo figures unchanged without rules. In the browser, a demo rule, the plan, Firm up and Build model all worked.
  - **StockRules** is on the Stock sheet at AC5.
  - **The rule logic is in ledger.js:** per-element timelines with monthly reviews, then shortfall replenishment.
  - **Stock screen tabs:** Position, Purchases, Rules, Planned (works the plan out with `T.readModelInputs` + `T.buildLedger`, plus Firm up) and Opening stock.
  - **Orders Supply** gains "From stock, replenishing if short" (Fulfil = Stock).
  - **On the demo,** a minimum-level rule of 20,000 for the best seller's elements buys at the 20,000+ break and cuts Budget cost of sales by about £52k. That's the volume benefit.

- **Step 4 built 08/12/2026** (reports). Confirmed in Excel on 08/12/2026.
  - **Ledger columns:** **Element** and **Saving**, added to older Ledger tables by `ensureColumns`.
    - Stock rows and "From stock" rows carry the element and the element units (Quantity).
    - Rows bought for an order carry the element units bought, and the element when there's only one.
    - Saving is set on purchase rows: (the first-break unit cost − the unit cost paid) × units × the cost adjustment. `convertLedger` converts it.
  - **Analysis:** two new measure types, plus the Stock group and the "Element" dimension.
    - `level` is a value at the period end that can be broken down.
    - `derived` is worked out from other measures with `f(values, period)`.
    - Stock measures: stockValue, stockBought, costFromStock, costBought, unitsFromStock, unitsBought, shareFromStock, volumeSaving, stockDays, stockTurn, capitalTied (stock less what's still owed for stock purchases, plus deposits paid) and slowStock (elements neither used nor delivered in the last 3 months).
    - `T.isLevelMeasure` gives levels an "End" column and their own chart axis.
  - **Cases:** `T.STOCK_CASE_PARAMS` "Stock|Rules" and "Stock|Purchases" (0 = off in Budget and Forecast).
  - **Ready-made reports:** five stock reports and a **Stock** dashboard ("Add ready-made reports").
  - **Fixed along the way:** the ready-made reports and the Analysis default used "No version", so they showed £0 where every order has a version. They now use each scenario's main version (`T.mainVersions`), and the headline report's comparison with Budget uses Budget's own version (`compare.also`). Reports saved before this fix keep their old settings.
  - **Tests:** `stockreporttest.js` (Node), plus the browser (demo Stock dashboard and the "No stock buying" case). The demo figures are unchanged.
  - **Known:** rounding each Ledger row to pence can leave an element with a few pence (±) of stock after everything is used.

## User's decisions (08/12/2026)
- **Stock is held per element.** Buying a product for stock creates its element lines, and product stock is shown as "can make".
- **FIFO lots.** Each lot keeps its landed cost.
- **Replenishment is planned at each Build model.** "Firm up" stores a planned purchase in StockPurchases.
- **Price breaks:**
  - Any number of Qty + Cost breaks per source, in the SourcePrices table.
  - Both stock purchases and order-specific purchases use the break their quantity reaches. For an order-specific purchase, that's the order quantity × the quantity per product.
  - The product's BaseCost and selling price stay on the first break (the worst case), so prices don't move with order size.
