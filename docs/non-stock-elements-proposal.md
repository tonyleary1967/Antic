# Elements that aren't stock (proposal, 10/12/2026)

## The observation (user, 10/12/2026)
Some product elements aren't physical. A licence charge per unit, for example, is part of the product's cost but isn't tied to a customer or supplier contract. It can't be held on a shelf, and it's normally incurred only when the product is sold. Today the model treats every element as stock, so in Antic such an element:
- is taken from stock lots, replenished by stock rules, and planned for purchase in advance;
- appears on Position, Purchases, Opening stock, the Stock-take and "can make";
- ties up cash in stock before the sale and can be written off by a planned loss.

None of that is right for a charge.

## Proposal: mark elements as "not stocked"

### 1. Where the setting is held
- **By element type (recommended default).** ElementTypes gets a column **Stocked** (Yes/No, blank = Yes). The template already has the types **Fees** and **Licence Fee**: they're set to No when the column is added (in the template and in existing workbooks, once, only where the cell is blank).
- **Per element, to override its type.** Elements gets a column **Stocked** (blank = its type's setting, Yes or No). For example, "Cello bag and packing" is type Fees in the demo but is a physical item, so it would be set to Yes.
- **On screen:** Products › Elements shows "Stock: held in stock / not stocked (a charge when sold)" with the type's setting as the default. A small list of element types with a Stocked tick is added beside it.

### 2. In the model (ledger.js)
A non-stocked element is always **bought for the order when it ships**, whatever the order's Supply or the stock rules say:
- its cost is Cost of sales / Product cost on the shipment date, against its supplier, in the supplier's currency, paid on their terms from the purchase invoice date (as today for "Bought for this order"), at the price break the order's quantity reaches;
- it never enters stock lots, is never planned for purchase, never written off by a planned loss, and isn't counted in a stock-take;
- the rest of the product's elements still come from stock as normal.

### 3. The Stock screen
- Non-stocked elements are left out of the element lists on Purchases, Opening stock, Rules, Stock-take and Adjustments, and out of Position.
- **"Can make"** ignores them (a licence never limits how many products you can make).
- **Buying a product for stock** buys only its stocked elements.
- **A rule for a product** applies to its stocked elements only.
- **Existing rows:** any stock purchase, opening stock, rule or adjustment already entered for an element that becomes not stocked is ignored by the model and listed on Position with a warning and "Remove them".

### 4. Products and orders
- Products' BaseCost and price are unchanged: the element's cost still counts in full.
- The Orders screen's Supply hint adds that charges (non-stocked elements) are always bought for the order.

### 5. Reports
- Unchanged measures: a charge is in "Cost of sales bought for orders", not "from stock". So "Share of units from stock" no longer counts licences as shortfalls.

## Questions for the user (recommended answer first)
1. **Where is the setting held?**
   - **By element type, with a per-element override (recommended).**
   - By element type only.
   - Per element only.
2. **Should Fees and Licence Fee types start as not stocked?**
   - **Yes (recommended).** You can change either.
   - No: everything stays stocked until you change it.

## Status
- **User's decisions (10/12/2026):** both recommended answers.
- **Built 10/12/2026.** Tested in Node (`nonstocktest.js`, 14 examples) and the browser, and confirmed by the user in Excel on 10/12/2026. The columns are added by the panel (`T.ensureStockedColumns`), not the template.

## Build (one step, tested in Node, Excel and the browser)
Columns and the types list, the model change, the Stock and Products screens, the existing-rows warning, manual update.
