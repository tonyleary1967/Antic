# Review of TACHE TOOL V10_FOR CLAUDE.xlsm (27 November 2026)

This review covers data entry only: entities, contracts and terms, products, business parameters and orders. Analysis and reporting come later.

- The full table list (sheet, range, columns and formulas) is in `workbook-v10-tables.txt`.
- The VBA as extracted from the workbook is in `../vba/from-workbook-v10/`. It's read-only reference: the workbook itself wasn't changed.

## What's there
| Area | Sheet | Tables | Rows with data |
|---|---|---|---|
| Customers | Customer | `Customers`, `CustTypes`, `CustStatus`, `CustContracts` (customer↔term junction) | 902 customers, 1,791 contract terms |
| Customers (second copy) | Entities | `Customers37`, `CustTypes38`, `Relationships` | 914 customers |
| Suppliers | Supplier | `Suppliers`, `SupplierTypes`, `Supplier_Contract_Junction` | 21 suppliers |
| Terms | Commercial Terms | `CommercialTerms` (with P1/P2/P3 parameter names), `ContractTermTypes41`, `AppliesTo` | 9 terms |
| Products | Product | `Products`, `ProductsRaw`, `Elements`, `ElementTypes`, `Element_Supplier_Junction`, `ProductAssy` (product↔element) | 3,381 products |
| Orders | Orders | `OrdersRaw` (inputs), `Orders` (calculated), `OrderTypes`, `RevStatus`, `TxTypes` | 3–4 test orders |
| Parameters | Model Parameters Dashboard (plus older copies on Commentary) | Named cells: `SP_Adjust`, `CP_Adjust`, `_GrossMargin`, `OOC_Adjust`, `Mktg_Adjust`, `Pay_Adjust`, `_DebtorDelay`, `_CreditorDelay`, `Factor_OnDelivery`, `Factor_OnSettlement`, NI rates, `_PlanStart` and others | — |
| Other inputs | FX, CoA, OOC, PAYROLL, New Capital | `Fx`, `FXRates`, `CoA`, `AcctGroup`, `OOCRaw`, `Employees`, `NewCapitalRaw` | — |

Forms involved in data entry: `TacheterHome` (menu), `frmOrderEntry`, `frmAddCustomer`, `ufManageCustomers`, `ufAddSupplier`, `ufManageSuppliers`, `ufContractManagement`, `ufAddContractualTerm`, `ufViewContractTerms`, `ufCfgNewProduct`, `ufAddProduct`, `ufManageProducts`, `ufAddProductElement`, `ufAddElementSource`, `ufPlanSensitivities` (parameters), `ufOOCEntry`.

## Mac compatibility
The VBA is in good shape. The only Windows-only call is `CreateObject("Scripting.Dictionary")` in `FillComboFilteredWithDict` (TableLookupFuncs). Replace it with the Collection version.

The bigger Mac risk is date text: `CDate("26/11/26")` depends on the computer's region settings. A US-set Mac will read it as the wrong date or fail.

## Issues that matter for data entry

### 1. Order entry writes over formulas
`frmOrderEntry.btnSave_Click` writes into the **`Orders`** table. But Order Date, Type, Status, Customer, Product Ordered, Quantity, Discount, Manual Price, Delivery Manual, Fees Unit and Fees Other are *formula* columns there: each one copies the value from the same row of `OrdersRaw`.

Saving therefore replaces those formulas with fixed values, and the row no longer matches its `OrdersRaw` row. The `Orders` ↔ `OrdersRaw` link is also position-based (`[#This Row]`), so the two tables must stay exactly the same length and order. They already don't: `OrdersRaw` has 3 rows of data and `Orders` has 4.

**Fix:** entry writes only to `OrdersRaw`, which holds the inputs. `Orders` calculates everything else from them.

### 2. Saved orders stop following scenarios
Save writes the calculated sell price into **Manual Price** on every order. The `SP Disc` formula then treats every order as manually priced and applies `SP_Adjust` again:
- `Products[SSP]` already includes `(1+SP_Adjust)`, so the adjustment is applied twice;
- the price is frozen at whatever the parameters were on the day of entry.

**Fix:** store only what the user entered (discount, plus a manual price only when Override is ticked). Let formulas calculate the price.

### 3. Other order form bugs
- `OrderType` is never set, so the Type column is blank and the heading reads "Ordered-".
- `ShipmentOffset`, `Currency`, `FXRate`, `Description` and order frequency are never copied into the order, so they save as 0 or blank.
- **Licence fee** = Qty × Sell × rate, where the rate is entered as 1.00 to mean 1%. That charges 100% of revenue. It's also always added, even when Include is unticked, and "Licence Unit" is saved as the rate.
- **Returns** are valued at *cost* (Qty × % × unit cost) but then subtracted from *revenue* ("value after returns").
- **Manual sell:** ticking Manual Sell still recalculates the price from list price × discount, so a manual price can't actually be entered.
- **Margins:** `Orders[SP Full]` uses the global `_GrossMargin`, while `Products[SSP]` uses each product's own Margin, so the form and the sheet disagree on price.
- **`Purchase Settlement Date` formula contains `#REF!`**, so creditor timing is broken.

### 4. IDs and links
- **IDs aren't stable.** IDs such as `="C"&TEXT(ROWS(...)-1,"000")` are the row number, so sorting or deleting a row renumbers everything after it.
- **Links are by name, not ID.** Joins use names (orders → customer name, contracts → customer name, ProductAssy → product name), so renaming breaks them.
- **ID formulas reference the wrong tables:**
  - `Supplier_Contract_Junction[ID]` counts rows of `CustContracts`.
  - `Element_Supplier_Junction[ID]` counts rows of `Elements`.
  - Customer contracts and element sources share the "ES" prefix.
- **Row-relative filters:** `Products[PayTerms]` filters `ProductAssy[[#This Row],[PayTerms]]` (a single row) instead of the whole column.

**Fix:** generate IDs once when a record is added and store them as values. Make foreign keys point to IDs and show names in the UI.

### 5. Duplicates and loose ends
- Two customer lists: `Customers` (Customer sheet) and `Customers37` (Entities sheet). The same goes for `CustTypes`/`CustTypes38` and `ContractTermTypes`/`ContractTermTypes41`.
- **Parameters are held in two places.** `_DebtorDelay` points to Dashboard!D32 (37 days), but the Orders formulas use `DebtorDays`, which points to Commentary!D29 (24 days). `_PlanStart` points to Commentary.
- **Broken or stray names:**
  - `PLAN_START` and `_REV` show `#REF!`.
  - Several names point at an external workbook (`[1]`).
  - `_CaseVariant` and `_Case1`–`_Case4` are used by `ufPlanSensitivities` but don't exist.
- **Unfinished code:** contract term delete, product save and bulk entry are stubs.

## Proposed order of work for data entry
1. **Agree the data model fixes:** a single customer list, stored IDs, ID foreign keys, `OrdersRaw` as the only input table for orders, one parameter location, and the `#REF!` repairs.
2. **Set up the Office Add-in shell:** a task pane with a menu (Customers and suppliers, Terms, Products, Parameters, Orders) that reads the lookups from the tables. It works on Windows, Mac and Excel on the web.
3. **Build the screens in this order:**
   1. Parameters, the simplest: named cells only.
   2. Customers and suppliers, with their contract terms.
   3. Products, with elements and element sources.
   4. Orders, following the redesign in `order-entry-redesign.md`.
4. Keep the VBA forms working alongside the add-in until each screen is replaced.
