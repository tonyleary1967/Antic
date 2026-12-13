# Stock adjustments and stock-takes (proposal, 09/12/2026)

## Why
Today the model's stock is "book stock": opening stock plus purchases, less what orders take (FIFO). Real stock drifts away from that: breakage, damage, theft, miscounts, samples given away, obsolete lines thrown out, goods found. A stock-take is how a business finds the gap and corrects its records.

In Antic, a stock-take and adjustments would:
- reset the model to what is really on the shelf on a date, so replenishment, cash and margin in Forecast start from the truth;
- put the cost of the lost stock in the P&L where it belongs (shrinkage), instead of hiding it inside cost of sales;
- let Budget and Forecast carry a **planned** loss rate, so the plans aren't too optimistic.

## What exists already
- Stock is held per element in FIFO lots (opening stock, then purchases by delivery date), separately for each scenario and version.
- Orders take from the lots on hand at their shipment date. A monthly review per rule plans purchases.
- The Stock sheet holds StockPurchases (B5), OpeningStock (Q5), SourcePrices (X5) and StockRules (AC5).

## Proposed design

### 1. One new table: StockAdjustments (Stock sheet, AP5)
| Column | Meaning |
|---|---|
| AdjustmentID | SA0001… |
| Date | The count or event date. The count is the stock at the **close** of that day (that day's shipments are out, that day's deliveries are in). |
| Kind | **Count** (a stock-take line) or **Adjust** (a known event) |
| ElementID | The element counted or adjusted |
| CountedQty | Count only: the quantity actually on the shelf |
| Qty | Adjust only: + found / − lost |
| Reason | Stock-take, Damaged, Lost or stolen, Obsolete (write-off), Samples and promotion, Found, Other |
| Scenario | Which pools it corrects (see question 1) |
| Version | Blank = every version |
| UnitCost, Currency | Optional, for gains only (blank = the cost rule in section 3) |
| BookQty | Count only: what the model said when the count was saved (for the record; never used in the sums) |
| CountRef | Groups the lines of one stock-take, e.g. ST-2026-12-31 |
| Note | Free text |

**A count stores the counted quantity, not the difference.** The difference is worked out again at every Build model. That is how a real stock-take behaves: the count is the truth, so if an earlier purchase or order is entered late, the stock after the count still comes to the counted figure, and the variance moves instead. BookQty keeps what the variance was on the day, and the screen flags a count whose variance has since changed.

### 2. In the model (ledger.js, inside the existing per-element timeline)
Counts and adjustments become events on each element's timeline, between the orders and the monthly reviews, in date order:
- **Count:** book quantity = the lots delivered by the count date that are still left. Variance = counted − book.
- **Loss** (negative variance, or a − adjustment): the units come out of the lots oldest first (FIFO), at each lot's cost. A loss larger than the stock held is capped at the stock held, with a warning.
- **Gain** (positive variance, or a + adjustment): a new lot dated on the count date, at the cost in section 3.
- **What follows sees the corrected stock:** later orders draw on it, and rule reviews replenish from it. A count that finds less stock brings purchases forward, which is the realism the business wants to see.

### 3. Cost of a gain (found stock)
In this order: the line's own UnitCost → the cost of the element's most recent lot → the element's worst-case landed cost (the same rule opening stock uses today).

### 4. Ledger rows
| | Section / Line | Account | Balance | Cash | VAT |
|---|---|---|---|---|---|
| Loss | Cost of sales / **Stock adjustments** (negative) | Stock adjustments | Stock − | none | none |
| Gain | Cost of sales / **Stock adjustments** (positive) | Stock adjustments | Stock + | none | none |

- Rows carry the Element, the units (Quantity) and the Reason in a new Ledger column **Adjustment**.
- The P&L and Income & expenditure sheets get a "Stock adjustments" line under Cost of sales, after Import duty (only when the Ledger has any).
- The balance sheet needs nothing new: the Stock line already moves, and the balance check still comes to zero.

### 5. Planned loss for Budget and Forecast (optional, see question 3)
- A new business parameter **Stock loss % a year**, with an optional per-rule override (a StockRules column **LossPct**).
- At each monthly review in Budget and Forecast, stock held × the rate ÷ 12 is written off FIFO as reason "Planned loss". Replenishment then covers it.
- A case can change it (`Stock|Loss`), e.g. to compare 1% with 5%.
- Actual never gets a planned loss: only real counts and adjustments.

### 6. The Stock screen
- **Stock-take tab** (new):
  1. Pick the date (default today), the scenario pool (default Actual) and the version.
  2. "Work out book stock" runs the model (as Planned does) and lists every element with stock or movements: book quantity, unit cost and value.
  3. Type the counted quantity per line. Variance (units and £) and a total show as you type. Lines left blank aren't counted (they keep their book figure).
  4. "Print count sheet" (🖨, using the existing print and PDF output) gives a sheet with the book column hidden or shown, for the people doing the count.
  5. "Save stock-take" writes one Count row per counted line with CountRef and BookQty.
  - A product shortcut: count a finished product and its units are added to its elements' counts (quantity × quantity per product).
  - Earlier stock-takes are listed by CountRef, with their total variance, and can be opened, edited or deleted (Manage).
- **Adjustments tab** (new): a list and form for one-off Adjust rows (element, date, ± qty, reason, note).
- **Position tab:** adds adjustments to the projected stock, and says when a later count has reset an element.
- **Paste counts:** counted quantities can also be pasted from a spreadsheet or scanner list (SKU or element name + quantity), using the import engine's matching.

### 7. Reports
- **Measures:** Stock adjustments (£), Units adjusted, and Shrinkage % (losses ÷ cost of sales from stock).
- **Dimension:** "Adjustment reason".
- **Stock dashboard:** a "Stock adjustments by reason" chart and a shrinkage tile.
- **Reports screen:** the headline figures show stock adjustments when there are any.

### 8. Permissions and import
- Stock-takes and adjustments use the Stock screen's level (Edit to save, Manage to delete a stock-take).
- Undo: a whole stock-take can be deleted by its CountRef.

## Questions for the user (recommended answer first)
1. **Which scenarios does a stock-take correct?**
   - **Actual and Forecast (recommended):** the count is a fact, and Forecast should start from it. Budget stays as set.
   - Actual only.
   - Chosen per stock-take (All, or one scenario).
2. **How is the loss valued?**
   - **FIFO, oldest lots first (recommended):** the same as sales, so it fits what's built.
   - The element's average cost on the day.
3. **Planned loss for the plans?**
   - **Yes, a business parameter plus an optional per-rule rate (recommended).**
   - Not now: real counts and adjustments only.
4. **Count by product as well as by element?**
   - **Yes, as a shortcut that adds to the elements' counts (recommended).**
   - Elements only.

## User's decisions (09/12/2026)
All four recommended answers: Actual and Forecast; FIFO; planned loss yes; product counting yes.

## Status
- **Steps 1 and 2 built 09/12/2026**, plus the report measures and dimension from step 3. Tested in Node (`stockadjusttest.js`, 38 examples) and the browser, and confirmed by the user in Excel on 09/12/2026.
- **Step 3 built 09/12/2026:** the planned loss (business parameter `StockLossPct`, a named cell on the Stock sheet; StockRules LossPct; a case's value replaces every rate), at each month end, FIFO. The Stock dashboard gains "Stock adjustments by reason". Tested in Node (52 examples) and the browser, and confirmed by the user in Excel on 09/12/2026. This completes the stock adjustment work.

## Build order (each step tested in Node, Excel and the browser, then confirmed by the user)
1. **Table and model:** StockAdjustments, counts and adjustments in the timeline, the Ledger rows and the Adjustment column, the P&L line. Node tests on worked examples (loss, gain, count after a late purchase, count then replenishment).
2. **Screens:** the Stock-take and Adjustments tabs, the count sheet print, paste counts, Position.
3. **Planned loss and reports:** the parameter, the rule column, the case, the measures, dimension and dashboard. Manual update.
