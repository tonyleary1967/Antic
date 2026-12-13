# Clean-up proposal (02/12/2026)

This list comes from a full inventory of `TACHE TOOL V11 - addin test.xlsm` (a copy was read, nothing was changed). It covers every sheet, table, name and VBA module, checked against the cell formulas, the drop-down lists, the other names and the add-in code. Nothing will be deleted until you approve this list.

## 1. Remove

| What | Why it's safe |
|---|---|
| **Commentary sheet** | A V10 leftover. No other sheet, name or panel screen reads it. Several of its formulas are already broken (they point to names such as `PLAN_STEP_A` and `ITEM_…` that no longer exist), and one uses the VBA function `MD`. |
| **19 names that point to Commentary**: Jan…Dec, Budget, LAUNCH, OpeningEqStock, `_PM_DAY`, `_PM_MONTH`, `_PM_ANNUAL`, `_REPUNITS_BUDGET`, `_Return`, `_Sale`, `_SPAOld`, `_CPAOld` | Only Commentary used them. |
| **All VBA (36 modules and forms, about 4,400 lines)** | The panel replaced every UserForm. No cell uses a VBA function once Commentary is gone. With no VBA, the file can be saved as an ordinary **.xlsx**. That avoids macro warnings, and the file opens the same way on Windows, Mac and Excel on the web. |
| **Dashboard rows with no effect**: Start Year (D5), Report Month (D8), the Budget YES/NO flag (D9), and the names `_StartYear` and `_RepMonth` | Only each other and Commentary use them. |
| **9 unused drop-down lists on the Lists sheet**: `_Customers`, `_Suppliers`, `_CustType`, `_SuppTypes`, `_CTerms`, `_CTType`, `_Products`, `_Elements`, `_MatchedElements` | No drop-down, formula or screen uses them. They're V10-era lists that the ID-based lists replaced. (`_SupplierIDs`, `_EntityTypeIDs`, `_Status`, `_AppliesTo` and `_RevStatus` were on the first draft of this list, but table drop-downs use them, so they stay.) |
| **`FX!_CostTypes` (a sheet-level name)** | Unused. |
| **Print areas on Commentary and the Dashboard** | The Commentary one goes with the sheet. The Dashboard one covers the old layout. |

Excel also keeps about 45 hidden internal names (`_xlfn.…`, `_xlpm.…`). These are housekeeping entries Excel makes for newer functions such as LET and LAMBDA. They are harmless and Excel recreates them, so they are left alone.

## 2. Decide: parameters shown in the panel that have no effect

| Parameter | Now | Suggestion |
|---|---|---|
| **Current report date** (`_RepDate`) | The Business parameters screen says "months before this date are reported as actuals", but the model doesn't use it: Actuals come from the order status. | Either make it work (actuals up to this date, forecast after it, for a "latest estimate" view) or remove it. This fits with item 2 (contract terms) and the reports. |
| **Reporting currency** | Shown, but the model always reports in GBP. | Keep it for general use and make it work. Rebranding for other businesses makes this more important. |

## 3. Keep (checked, all in use)

- **Sheets:** Model Parameters Dashboard, Accounts, FX, Entities, Commercial Terms, Product, Orders, Lists, Overheads, Payroll, Funding, Ledger, P&L, Income & expenditure, Cash flow, Balance sheet, Cases, Saved reports, Users, Imports.
- **R - Analysis:** a report you sent to a sheet from the panel. It's your content, so it stays.
- **Tables:** all of them. FXRates, Relationships and Frequencies aren't read by the panel directly, but they feed AppliedFx and the drop-down lists.

## 4. Project folder tidy (optional)

Move these to an `archive` folder rather than delete them:
- `vba/` and `vba/from-workbook-v10/`
- `backups/`
- the one-off V11 build scripts (`build-v11.ps1`, `upgrade-v11-inputs.ps1`, `set-ltf-forecast.ps1`, `verify-v11.ps1`)
- the V10-era docs (`order-entry-redesign.md`, `workbook-review-v10.md`, `workbook-v10-tables.txt`)

The add-in itself has no unused files: every script and stylesheet is loaded by the panel.

## 5. How it would be done

1. A script builds **`TACHETER V12.xlsx`** from a copy of V11, with the items in section 1 removed. V11 and V10 are kept unchanged.
2. The set-up template (`template.js`) is regenerated from V12, so new workbooks start clean.
3. **Workbook set-up → Repair** offers to remove the same old parts from existing workbooks, such as Tache's and the demo. The panel can delete sheets and names but not VBA, so for an existing `.xlsm` the last step is File → Save As → Excel Workbook (.xlsx), which drops the VBA.
4. Check: Build model gives the same figures as before, and the balance sheet check is zero.
