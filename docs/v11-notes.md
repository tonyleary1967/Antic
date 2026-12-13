# TACHE TOOL V11: what changed (27 November 2026)

**How it was made:** V11 is built from V10 by `tools/build-v11.ps1`. Re-running the script rebuilds V11 from scratch, and V10 is never changed. `tools/verify-v11.ps1` runs read-only checks. Everything the build removed or decided is listed, row by row, in `v11-build-log.txt`.

## New structure
| Sheet | Tables |
|---|---|
| Entities | `Entities` (913: 892 customers, 21 suppliers), `EntityTypes`, `Relationships`, `EntityStatus` |
| Commercial Terms | `CommercialTerms` (9), `TermParameters` (16), `EntityContracts` (1,821), `TermTypes`, `AppliesTo`, `ParamUnits` |
| Product | `Products` (3), `ProductElements` (5), `Elements` (27), `ElementSources` (31), `ElementTypes` |
| Orders | `Orders` (3, inputs and formulas in one table), `OrderTypes`, `RevStatus`, `TxTypes`, `FeeBasis` |
| Lists (new) | One calculated list per data-validation name (`_Customers`, `_CustomerIDs`, `_Products`, `_ProductIDs`, `_RevStatus` and so on) |

The `Customer` and `Supplier` sheets are gone. Their data is in Entities, Commercial Terms and Product.

**Header colours:** bold blue headers are inputs; every other column is a formula. The ID and link columns have drop-down validation.

**`TERMVALUE(entityID, termType, parameterName)`** is a new named function that returns a value from an entity's contract. For example, `TERMVALUE("C003","Payment","Days to pay")` returns 90.

## Fixes
- **Orders:**
  - Entry columns and formulas are now in one table, so nothing writes over formulas.
  - The price follows the product. A manual price is used only when SP Override is TRUE.
  - The licence fee is a percentage of the net value, or £ per unit.
  - Returns are valued on revenue.
  - The purchase settlement date works (it showed `#REF!` before).
- **IDs are stored values**, and all links use IDs.
- **Parameters on the Model Parameters Dashboard can now be used from every sheet:** `SP_Adjust`, `CP_Adjust`, `_DebtorDelay`, `_CreditorDelay`, `_StartYear`, `OOC_Adjust`, the NI names and the factoring names. Before, they only worked on the Dashboard sheet, so the Sales, COGS and Orders sheets showed `#NAME?`.
- **Removed names:**
  - names pointing at the old `TACHE TOOL V9_ANG.xlsm`;
  - `#REF!` names;
  - `DebtorDays`, which pointed to an older copy on Commentary;
  - `_GrossMargin`.
- **New parameters:** ReportingCurrency (GBP), VatRate (20%) and MarketingSpendPct (0%), on Dashboard rows 40–42.

## Decisions made during the build (please check)
1. **A De Gruchy had two payment terms** (30 and 90 days). The newer one, 90, was kept.
2. **"Belle" appeared twice** (C892 and C893). C893 was removed.
3. **USD customers:** Tony Leary and Belle are marked USD on the entity list but had no contract. They're now linked to "Trading currency – USD".
4. **Parameter names were tidied:** "Xchange to GBP" is now "Currency", "Percentage of original order" is now "Max returns", and "Latest return date" (a number of days) is now "Return window". Percentages are stored as fractions (50 is now 0.5).
5. **Payment Terms changed type** from "Period" to "Payment", so `TERMVALUE(...,"Payment","Days to pay")` finds it.
6. **Scenario adjustments are not in product prices.** Products[SSP] = BaseCost ÷ (1 − Margin). `SP_Adjust` and `CP_Adjust` are applied once, on the Sales and COGS sheets, as before. In V10 they were applied twice.
7. **Order column names stay as before** where the Sales and COGS sheets look them up by name: ID, Customer, Description, Status, Cust Type, Order Value, Order Cost and Order Date.
8. **Debtor and creditor delay are added on top of contract terms.** Customer settlement = shipment date + contract payment days + `_DebtorDelay`, and purchase settlement works the same way with `_CreditorDelay`. With 37 days of debtor delay, A De Gruchy (90 days) settles 127 days after shipment. If the delay should *replace* the contract days rather than add to them, it's a one-line change.
9. **All "Mnth" columns count from 0** (January of the plan start year = 0), like OrderMnth. In V10 some started from 1.
10. **Migrated orders:**
    - O001 is V10's order O005 (A De Gruchy).
    - O002 and O003 are V10's `OrdersRaw` O002 (sale) and O003 (return) for A la Card. Their blank status became "Ordered".
    - The fee of £100 on 1,000 units was stored as £0.10 per unit.
    - Licence 1 became 1%.

## Removed as incomplete sample data (detail in the build log)
- **Products:** 3,378 of 3,381, which had no complete element build. That includes the Kraft/Marquet range priced from `ProductsRaw`, and SKU-001-PIG/DOG, whose element source had no currency.
- **Element sources:** 6, with no currency or no cost.
- **Elements:** 1, with no name.
- **Contract rows** for 'testcust', 'PGL', 'sdcsadxsa' and 'ATB', which aren't in the entity list.
- **V10 terms that had no values anywhere:** Invoice Fee, Upfront Payment and Chinese Supply.
- **Orders:** 6. These were 4 test rows written over formulas, one order for a removed product, and one empty row.

## Known, not yet done
- **The VBA forms still refer to the old sheets and tables** (Customer, Supplier, CustContracts, Supplier_Contract_Junction, ProductAssy, Element_Supplier_Junction, OrdersRaw, `_GrossMargin`). They need updating before they'll work with V11.
- **Recalculate once after opening:** the Sales/COGS/OOC sheets use the VBA function `LGetCost`, which couldn't run while the file was being built. Open V11, enable macros, then press **Ctrl+Alt+F9** once to recalculate everything.
- **Not touched in this step:** the `#REF!` errors on PAYROLL and the OOC_* sheets (outside data entry), and `Plan_End`, `LAUNCH` and `OPENING_BANK`, which still point to Commentary. Their values differ from the Dashboard: plan end 2026 vs 2027, opening bank 22.45 vs 50,000.
