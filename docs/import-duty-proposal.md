# Import duty in product cost (proposal, 07/12/2026)

## The problem
A product's BaseCost uses the most expensive active source of each element (worst case). That choice uses only the supplier's net cost (`ElementSources[CostQ1GBP]`). An overseas supplier can have a lower net cost but a higher cost once import duty is added, so the worst case is understated. Duty must not be an element of its own. It belongs to the supplier, through their commercial terms.

## User's decisions (07/12/2026)
- **The term holds:** Duty % of the cost, plus an optional per-unit charge (clearance, freight).
- **Scope:** one rate per supplier (a single term of its kind per supplier at a time).
- **Paid:** to customs, in GBP, on its own Import duty line. It isn't added to the supplier's invoice.
- **Defaults:** Import duty can be a Default term, for a supplier type (for example all "Overseas" suppliers) or for all suppliers. A supplier's own contract term still wins.

## Design
1. **Term kind "Import duty"** (Supplier) in `T.TERM_KINDS`.
   - **Parameters:**
     - Duty % (of the element cost in GBP)
     - Per-unit charge (£, optional)
     - Days to pay (0 = on purchase; about 45 for a duty deferment account)
   - **Lists:** in `T.SINGLE_TERM_TYPES` and `T.DEFAULTABLE_KINDS`. Older workbooks get the TermTypes row through `T.NEW_TERM_TYPES`. Resolution is the usual one: the supplier's contract term valid on the date → default for the supplier's type → default for all suppliers.
2. **Landed cost in Excel.** ElementSources gains calculated columns:
   - `DutyPct` and `DutyUnit`: the supplier's Import duty term valid today, found through EntityContracts, then DefaultTerms by type, then DefaultTerms for all suppliers.
   - `LandedQ1GBP` = CostQ1GBP × (1 + DutyPct) + DutyUnit.
3. **Worst case on landed cost.**
   - ProductElements[SourceID] sorts on LandedQ1GBP instead of CostQ1GBP.
   - ProductElements[UnitCost] includes the duty, converted into the product's currency.
   - BaseCost, and so the price, follow. These are `upd` formula overrides, so older workbooks are updated by Repair or the Products screen's "Update it now".
4. **Ledger.**
   - The supplier line stays at the net cost, so the supplier's payment, rebate and settlement terms apply to the net cost only.
   - A new **Import duty** line (Cost of sales, against "Customs", in GBP, no VAT) is paid on the purchase date plus Days to pay, and tagged with the Term.
   - It uses the term valid on the order's purchase date, so a case can change Duty % or the charge in the model. BaseCost in Excel uses the base rate.
5. **Screens.**
   - **Products:** each source shows "Net £x · Landed £y (duty z%)", and the source that sets the cost is marked. The JS worst-case pick (`products.js`) uses landed cost too.
   - **Commercial terms:** the new kind and its parameters.
   - **Customers and suppliers:** the term on the supplier, with dates.
6. **Reports.** Analysis gets the line "Import duty". The "Contract term" breakdown shows which duty term applied.

## Left out
- **Import VAT:** usually reclaimed through postponed VAT accounting, so it has no effect on cost or cash. It can be added later if needed.
- **Rates by element type or commodity code:** one rate per supplier, by the user's choice.

## Status
Built on 07/12/2026 and tested in the browser, in Node and in Excel (COM, on a demo copy). Not yet tried in Excel through the panel.

### Build notes
- **The source pick uses MAXIFS.** ProductElements[SourceID] is MAXIFS of LandedQ1GBP, then XLOOKUP of the first active source with that cost, so ties go to the first in the table. Tested in Excel, the old SORTBY-over-FILTER formula wasn't recalculated when a duty term changed the landed costs, even though UnitCost was (only a full recalculation caught up). The Products screen's JS pick breaks ties the same way.
- **Landed cost uses today's date.** The DutyPct and DutyUnit columns use the term valid today (`TODAY()`), so they're volatile. The Ledger uses the term valid on each order's date.
- **Repair adds the new columns.** Template columns marked `add: true` are calculated columns added since V12. `inspectTables` reports them as missing columns and gaps, `ensureColumns(table, cols, calc)` leaves their headings plain, and `repairTable` writes their formulas and number formats.
- **DefaultTerms comes first.** Workbook set-up and the Products screen's "Update it now" call `T.ensureTermTables` first, because the duty columns read DefaultTerms.
- **Tests:**
  - Node: `dutytest.js` in the session scratchpad, 32 worked examples. The step 2–5 and variant tests still pass, and the demo figures are unchanged.
  - Excel: `duty-xl.ps1`, which runs a contract, a contract not started yet, a default for the supplier's type and a default for all suppliers, in Manual and Automatic calculation.
