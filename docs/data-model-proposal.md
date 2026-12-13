# Tacheter data model proposal (draft for agreement, 27 November 2026)

This proposal covers the data-entry tables: entities, contracts and terms, products, business parameters and orders. It follows the brief and fixes the problems found in `workbook-review-v10.md`. Nothing has been changed yet. The changes will be made in a copy of the workbook (V11) once agreed.

## Principles
1. **IDs are stored, not calculated.** Each record gets its ID once, when it's created, and keeps it. Existing IDs are frozen as they are now, so current numbering is kept.
2. **Links use IDs, not names.** A row stores `CustomerID`, `ProductID` and so on. The name is looked up for display, so renaming something never breaks a link.
3. **One table per thing, with inputs and formulas side by side.** Input columns hold typed values and calculated columns hold formulas in the same table. This replaces the `OrdersRaw` → `Orders` mirror, which breaks whenever the two tables get out of step. Entry screens write the input columns only.
4. **One source for each fact.** A customer's payment terms live in their contract, not also in a column on the customer. Each parameter lives in one cell.
5. **Percentages are stored as fractions:** 0.05 means 5%. The screens show and accept "5%". Today some values are 0.5 and some are 50.

## Target tables
**Bold** columns are inputs. The rest are formulas.

### Entities (customers and suppliers together, as in the brief)
- **Source:** the existing `Customers37` table on the Entities sheet. It already holds all 893 customers plus the 21 suppliers, with a Relationship column.
- **Retires:** `Customers` (Customer sheet) and `Suppliers` (Supplier sheet).

| Column | Notes |
|---|---|
| **EntityID** | Customers keep their C### IDs; suppliers keep their V### IDs from `Suppliers` |
| **Name** | |
| **Relationship** | Customer or Supplier |
| **EntityTypeID** | Retailer, Broker, Manufacturer, Licensor and so on |
| **Status** | |
| Currency, PaymentDays | Formulas that read the entity's contract terms, kept as handy display columns |

The current `Payment Terms` and `Currency` input columns are dropped; their values already exist as contract terms (893 and 892 rows).

### EntityTypes
One list, combining `CustTypes`, `CustTypes38` and `SupplierTypes`.

| **TypeID** | **Type** | **Relationship** |
|---|---|---|

### TermTypes
One list, combining `ContractTermTypes` and `ContractTermTypes41`. Columns: **TermTypeID**, **TermType** (Payment, Licence, Returns, Fee, Currency and so on).

### Terms and contracts: the model in the brief
- **Parameter values belong to the commercial term itself**, held in a junction table, so a term can have any number of parameters.
- **An entity's contract is the set of terms linked to it.** If customers have different values (for example 30 or 45 days), there's one term for each: "Payment – 30 days" and "Payment – 45 days".
- **Variations for a single order** (returns %, fees) are still made on the order itself.

#### CommercialTerms (the term library)
| Column | Notes |
|---|---|
| **TermID** | CT### |
| **TermTypeID** | Payment, Licence, Returns and so on |
| **AppliesTo** | Customer, Supplier or Both |
| **Name** | For example "Payment – 30 days" |
| **Description** | |

#### TermParameters (Commercial Term / Term Parameter junction: the brief's "Contract Term")
| Column | Notes |
|---|---|
| **TermParamID** | TP#### |
| **TermID** | |
| **ParameterName** | For example "Days", "Rate", "Max returns %" |
| **ParameterValue** | |
| **Unit** | %, days, £ or text. Lets the screens format and check values |

#### EntityContracts (Contract / Term junction)
| Column | Notes |
|---|---|
| **ContractTermID** | ET#### |
| **EntityID** | |
| **TermID** | |
| EntityName, TermName | Display formulas |

#### Moving the existing data across
- The P1–P3 values in `CustContracts` and `Supplier_Contract_Junction` are grouped by term and value. Each distinct combination becomes one CommercialTerm, with its parameters in TermParameters.
- For example, the payment days now in use are 30, 23, 35, 22 and 45, so they become 5 payment terms.
- Each entity is then linked to the matching terms.

#### Formulas that read terms
Formulas that read terms (payment days for settlement dates, returns % for orders) use a lookup: "this entity's term of type X, parameter Y". I'll write that once as a named LAMBDA function, so every formula calls it the same way.

### Products
| Column | Notes |
|---|---|
| **ProductID** | P#### |
| **Name** | |
| **Description** | |
| **Margin** | Fraction |
| **Status** | |
| **OpeningStock** | |
| BaseCost | Sum of element costs × quantity per product |
| SSP | BaseCost ÷ (1 − Margin). `SP_Adjust` and `CP_Adjust` are applied on the Sales and COGS sheets, so they're left out here to avoid counting them twice |
| LeadTime | Longest element lead time |
| PayTerms | From the chosen supplier's contract |

**Fixes:**
- `PayTerms` currently filters a single row.
- `BaseCost` currently falls back on a row-aligned `ProductsRaw`. `ProductsRaw` is retired.
- `SKU-001-PIG` and `SKU-002-DOG` have their margin entered as 50 instead of 0.5.
- Products use only their own Margin. The `_GrossMargin` ("Product Margin") parameter is removed.

**Sample data clean-up** (agreed: the data is sample data, and anything not fully defined is removed in V11): products without a margin and at least one element with a supplier source are removed. That includes the 3,365 catalogue SKUs showing `#VALUE!`, the 6 rows named `#VALUE!`, and the duplicates. The same rule applies to the other tables; see "Clean-up rules".

### Elements and ElementTypes
These keep their current columns. IDs become stored values (E###).

### ElementSources (which supplier makes an element, at what cost)
- **Source:** `Element_Supplier_Junction`.

| Column | Notes |
|---|---|
| **SourceID** | ES### (now distinct from contract IDs) |
| **ElementID** | |
| **SupplierID** | |
| **LeadTime** | |
| **Currency** | |
| **Q1**, **CostQ1**, **Q2**, **CostQ2**, **Q3**, **CostQ3** | Cost breaks |
| **Status** | |
| CostQ1GBP | Formula |

### ProductElements (the product's bill of materials)
- **Source:** `ProductAssy`.

| Column | Notes |
|---|---|
| **ProductElementID** | |
| **ProductID** | |
| **ElementID** | |
| **QtyPerProduct** | New, default 1. For example, a pack with 2 envelopes |
| SupplierID, UnitCost, LeadTime | Formulas that pick the chosen source: the **most expensive** active source for the element, a prudent cost. If two cost the same, the lower SourceID wins, so the choice is always the same |

### Orders (OrdersRaw is folded into this table)
**Inputs**, matching the brief:

| Column | Notes |
|---|---|
| **OrderID** | |
| **Type** | Sale or Return |
| **Status** | Firm, Budget, Forecast or Actual |
| **Version** | New. Separates forecast rounds, for example "FC Q1-27" |
| **OrderDate** | |
| **Frequency** | Once, Monthly or Quarterly |
| **Repeats** | Or an end date |
| **CustomerID** | |
| **ProductID** | |
| **Qty** | |
| **Currency** | |
| **Discount** | |
| **SPOverride**, **ORSellPrice** | Manual sell price, used only when SPOverride is ticked |
| **DelOverride**, **ORDelDate** | Manual delivery date, used only when DelOverride is ticked |
| **ShipOffset** | |
| **ReturnsEnabled**, **ReturnsPct**, **ReturnsDays** | Seeded from the customer's contract, can be changed |
| **UnitFee**, **UnitFeeBasis** | Basis is £ per unit or % of price |
| **LicenceFee**, **LicenceBasis** | Basis is % of price or £ per unit |
| **Description** | |
| **EntryStatus** | |

**Formulas**, as now but fixed:
- The order month and other date "month" columns.
- **Sell price:** ORSellPrice if overridden, otherwise Products SSP × (1 − Discount). The adjustment is applied once and follows the scenario.
- **Delivery date:** product lead time, or the override.
- **Shipment date.**
- **Customer settlement:** contract payment days, falling back to the debtor-days parameter.
- **Purchase invoice and settlement:** product PayTerms plus creditor delay. This replaces the current `#REF!`.
- **Values:** order value, returns value (on revenue), unit fees, licence fees, order cost, and gross profit.

Actual returns, when they happen, are entered as their own rows with Type = Return.

### Parameters
- Every parameter stays a **named cell on the Model Parameters Dashboard** sheet, because formulas already use the names.
- **Re-pointed to the Dashboard and removed from Commentary:** `DebtorDays` (becomes `_DebtorDelay`), `_PlanStart`, `_RepDate`, `Plan_End`, `OPENING_BANK` and `Budget`.
- **Added from the brief:** `ReportingCurrency`, `VatRate` and `MarketingSpendPct`.
- **Deleted:**
  - names showing `#REF!` (`PLAN_START`, `_REV`);
  - names pointing at the external workbook `[1]`;
  - the `_xleta.*` leftovers;
  - `_GrossMargin`, which is no longer needed.
- Saved scenario sets (named sets of parameter values to switch between) belong to the analysis stage and aren't part of this step.

## How the change will be made
1. Copy V10 to `TACHE TOOL V11.xlsm` in the TACHETER folder. V10 is never changed.
2. **Excel restructure:** apply the table changes with a script that drives Excel on your PC (macros stay disabled while it runs):
   1. Freeze IDs.
   2. Build Entities and EntityContracts.
   3. Replace names with IDs in all links.
   4. Fold OrdersRaw into Orders.
   5. Rewrite the formulas above.
   6. Clean up the parameter names.
3. **VBA:** update the existing forms to the new table and column names, so they keep working until the add-in replaces them.
4. **Check:** compare V11 with V10: same customers, terms and products, no `#VALUE!`/`#REF!` in the entry tables, and the test orders priced correctly.
5. **Your test:** you open V11, try the existing forms, and confirm.

## Clean-up rules for the sample data
A record is removed in V11 if it isn't fully defined:
| Record | Kept only if it has |
|---|---|
| Entity | A name and a relationship |
| Term | A type and at least one parameter |
| Product | A margin and at least one element with an active supplier source |
| Element source | A supplier and a cost |
| Order | A date, customer, product and quantity |

Links to removed records are removed too. V10 keeps everything, as a reference.

## Decisions (27 November 2026)
1. **Entities:** one table for customers and suppliers, as in the brief.
2. **Term parameters:** follow the brief. Parameters go in a junction table (TermParameters), and entities link to terms.
3. **Element sources:** the product uses the **most expensive** source (prudent costing).
4. **Sample data:** anything not fully defined is removed.
5. **`_GrossMargin`:** not needed; removed.

## Still open
6. **Order statuses:** `RevStatus` maps each status to a reporting category: Ordered and Prospect → Forecast; Firm and Quick Books → Actual; Budget and Blue Sky → Budget. That matches the brief's intent, so I recommend keeping it. **Decided 28/11/2026:** LTF (latest thinking forecast) → Forecast.
