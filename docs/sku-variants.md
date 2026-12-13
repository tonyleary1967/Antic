# SKU variants (04/12/2026)

Built and confirmed in Excel on 04/12/2026.

Item 3 of the plan in CLAUDE.md: a parent product with child SKUs for size, finish or pack.

## User's decisions (04/12/2026)
- **Cost: inherit plus differences.** A variant uses its parent's elements live, plus its own. Changing the parent's costs changes every variant.
- **The parent is a product you can sell,** with its own SKU, price and orders.
- **Named options.** Each family has up to 3 option names (such as Size, Finish, Pack). Each variant has a value for each, and reports can break down by them across all products.

## Data
Four new input columns at the right of **Products** (template `$extraColumns`; the Products screen adds them to existing workbooks with `ensureColumns`):

| Column | On | Meaning |
|---|---|---|
| ParentID | variant | The parent's ProductID. Only one level: a variant can't have variants. |
| OptionNames | parent | Up to 3 names, separated by commas: `Size, Finish` |
| OptionValues | variant | One value for each of the parent's names, in the same order: `Large, Gold foil` |
| PackQty | variant | Units of the parent in the variant (blank = 1) |

A variant is an ordinary product row. It has its own ProductID, SKU, name, margin and status. Orders, imports and prices therefore work as they do for any product. Its currency is the parent's: the screen sets it and keeps it in step.

## Cost
- **Own rows:** the variant's own ProductElements rows count as they stand.
- **Inherited rows:** the parent's rows count times PackQty.
- **Replacing an element:** a parent row for an element the variant lists itself is replaced by the variant's own row. An own row with quantity 0 leaves that element out.
- **In Excel:** Products[BaseCost], [LeadTime], [PayTerms] and [Elements] use this when ParentID isn't blank (`$formulaOverrides` in `tools/export-template.ps1`, marked `upd`). Products without a parent keep the plain SUMIFS, MAXIFS, MINIFS and COUNTIFS.
- **Older workbooks:** the Products screen offers "Update it now". Workbook set-up does the same.
- **In the panel:** `T.effectiveLines` (model.js) is the same rule. The Products screen and the Ledger (`costParts`) use it.
- **Checked in Excel:** on a demo copy, a variant with a pack of 6, one replaced element and one added element. BaseCost, LeadTime, PayTerms and Elements matched the expected values, and no other product's cost changed.

## Reports
- **Ledger columns:** the Ledger gets **Family** (the parent's name, or the product's own) and **Options** (`Size=Large; Finish=Gold foil`).
- **Analysis:** has "Product family" as a dimension. Each option name becomes a dimension too, through `T.expandOptions` (key `Opt:<name>`), so a report can show revenue by Size across every product.

## Screens
- **The parent:** a Products card "Variants" with its option names, its variants and "+ Add variant".
- **A new variant:** starts with the parent's margin, currency and status.
  - Its name ("Parent (Large, Gold foil)") and SKU (parent SKU + 3-letter codes, e.g. FLT-0001-LAR-GOL) follow the option values until you type your own.
- **A variant's elements:** its own rows are listed first ("Replaces the parent's", "Added for this variant" or "Left out of this variant"), then the inherited rows, each with a "Change" button.
- **Deleting:** a parent with variants can't be deleted.

## Not done
- **Imports:** product imports don't create variants. An imported product with a variant's SKU updates that variant.
- **Re-parenting:** an existing product can't be turned into a variant of another.
