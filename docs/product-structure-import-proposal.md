# Importing whole product structures (proposal, 18/12/2026)

## The request (user, 18/12/2026)
Bulk-import products **with everything that makes up their cost**: elements, suppliers, sources, price breaks and the bill of materials. Product variants are included. Without every piece, Antic can't work out the right product cost, lead time or payment timing. This is the first part of a wider review of importers; the user will describe the overall aim separately.

## Where we are today
Import → **Products** (`T.IMPORT_TARGETS`, `import.js`) takes **one row per product**:
- it matches by SKU, then by name;
- it takes the margin from a margin column, or from price and cost;
- a cost gives a **new** product **one** element with **one** source: Q1 = 1, a chosen element type and an optional supplier;
- it updates the source only when an existing product has exactly one element with one source.

It can't load several elements per product, several suppliers per element, price breaks, element types, nominal codes, stocked flags or variants. Those have to be entered by hand on the Products screen, which doesn't scale to a real catalogue.

## What a complete product structure is
It's seven linked tables. Each one points at the tables above it, so this is also the load order:

| # | Table | Matched in the file by | Columns that come in |
|---|---|---|---|
| 1 | **Suppliers** (Entities, Relationship Supplier) | Name | Type, Status, Currency, payment terms (as the Customers and suppliers import does) |
| 2 | **Element types** (ElementTypes) | Type name | Stocked, default nominal code (AccountID) |
| 3 | **Elements** | Element code, else name | Type, Name, Description, Status, Stocked (blank = type's), nominal code |
| 4 | **Sources** (ElementSources) | Element + supplier | Lead time, Currency (blank = supplier's), Status |
| 5 | **Price breaks** (SourcePrices) | Element + supplier + minimum quantity | Cost |
| 6 | **Products** | SKU | Name, Description, Status, Currency, Margin, or a sell price (from which the margin is worked out); **variants:** Parent SKU, Option names (on the parent), Option values, Pack qty |
| 7 | **Bill of materials** (ProductElements) | Product SKU + element | Quantity per product |

Optionally, **opening stock** per element (Qty, Unit cost, Currency) comes in last, but only for stocked elements.

### The file never holds Antic's IDs
People use their own codes and names (SKU, element code, supplier name). Antic matches each row to an existing record or creates one, and gives out the IDs (P###, E###, S###…) itself.

As a result, **importing the same file again updates rather than duplicates**, so the import can be run repeatedly as a source system changes.

### A real element code
Elements has no code column of its own today, so an element can only be matched by name. That's fragile when two suppliers' "Kraft board 5x7" are different things.

**Recommended:** add an optional **Code** input column to Elements, as SKU was added to Products, with blank allowed. It's matched first, then the name. This needs the usual template, `ensureColumns` and database-migration changes.

## Two ways to supply the data (both feed the same engine)

### A. The import pack (recommended main route)
This is an Excel workbook (or a set of CSVs) with **one tab per table** above, using the headings Antic expects.
- **Blank template:** "Download template" builds the pack from the current workbook. It has drop-downs for types, statuses, currencies and suppliers, plus a short "How to fill this in" tab.
- **Round trip:** "Export current products" writes everything already in the workbook in the same layout. A bulk change (new costs, a new supplier, re-coded SKUs) can then be made in Excel and imported back.
- **Partial packs are allowed.** A pack with only Price breaks updates costs; a pack with only Bill of materials re-links products. Tabs that aren't there are left alone.

### B. One flat sheet
This is one row per **product × element × supplier (× price break)**: the layout most people already keep in a spreadsheet, or can export from a stock or manufacturing system.
- Antic splits it into the seven tables and removes the repeats.
- It **shows what it derived** before anything is saved, for example "212 rows → 48 products, 37 elements, 9 suppliers, 41 sources, 63 price breaks, 175 BOM lines".
- If the same element and supplier appear with different costs or lead times, the row is flagged and not guessed at.

Column guessing, saved mappings per target, and matching names that aren't found (aliases, "create it") work as the current imports do.

## Variants
- **The link:** a variant row gives its **Parent SKU** and its **Option values**. The parent row gives its **Option names** (up to 3, comma-separated, as on the Products screen). Pack qty is blank for 1.
- **Order:** parents are loaded before their variants, whatever order the rows are in. A parent that's missing, or a chain that loops back on itself, is an error.
- **Bill of materials: full lists or differences.** Antic stores a variant as **the parent's lines × Pack qty, plus its own lines, where its own line for an element replaces the parent's** (`T.effectiveLines`).
  - Source data usually gives each variant's **full** list. Antic works out the differences: it keeps only the lines whose element or quantity differs from parent × Pack qty, and drops the rest.
  - The check shows the reduction ("FLT-DOG-L: 6 lines in the file → 2 kept as differences") and confirms the variant's effective cost is unchanged.
  - A file that already gives **differences only** is accepted with a "Variant lines are: full lists / differences only" choice. **Recommended default: full lists.**
  - **Limit:** an element that's on the parent but is meant to be *missing* from the variant can't be expressed today, because a variant only adds or replaces. The check flags these cases. If they turn out to be common, a "remove" marker (quantity 0 meaning "not used") would be a small model change for later.
- **Suggesting variants:** when the source system has no parent/variant link, "Suggest variant groups" looks for:
  - shared SKU stems (FLT-DOG-S / -M / -L);
  - names that differ only by a size, colour or finish word.

  It offers each group with a proposed parent and option names. The user ticks the ones to use; nothing is grouped without that.

## Checks before anything is saved
The import runs as a **dry run first**. Nothing is written until the user presses Import. Problems are listed by row, with errors (blocking) and warnings.

**Errors:**
- a duplicate SKU or element code in the file;
- a BOM line pointing at an element or product that isn't in the file or the workbook;
- a source whose supplier isn't found (unless "create missing suppliers" is ticked);
- a source with no price break;
- a variant whose parent is missing, or a loop;
- an unknown currency (no FX rate);
- a quantity or cost that isn't a number.

**Warnings:**
- a product with no BOM lines;
- an element with no active source;
- a price break that is lower at a smaller quantity;
- opening stock on a non-stocked element;
- an element type with no nominal code;
- possible duplicate elements: the same supplier, cost and a similar name, offered as "use the existing one".

## The cost preview: proof that every piece came in
For every product touched, the preview shows what Antic will calculate, using the same code as the Products screen and the model:
- **cost:** the landed cost, including import duty from the supplier's terms, at the first price break, in the product's currency;
- **lead time** and **payment days** (the worst source, as the model uses);
- **sell price and margin**;
- for variants: the effective lines and the cost compared with the parent.

When the file also has a **cost or price from the source system**, the preview compares them and flags differences over a set tolerance (default 2%). That reconciliation is the real test that the structure is complete: a product missing an element shows up as "Antic £1.84, file £2.31, −20%".

The preview can be printed or copied, using the existing print and PowerPoint output.

## Saving and undo
- **One import entry for the whole pack.** Every added, updated or removed row in all seven tables is logged in ImportChanges with its Before JSON, as today.
- **Undo** reverses the lot in the reverse of the load order: BOM, products, prices, sources, elements, types, then suppliers. As now, it keeps records that something else has started using since (for example an element used by a product entered by hand afterwards).
- **Updates replace whole sets.** When a pack gives a product's BOM, that product's BOM is **replaced** by the file's lines, with the old lines logged as Removed. The same goes for a source's price breaks. This is what makes the round trip work: a line deleted in Excel disappears in Antic. A product or source that's **not in the file is left alone**.
- **The Excel formula columns** (BaseCost, LeadTime, PayTerms, SourceID, LandedQ1GBP…) are never written; Antic only adds rows. The Q1/CostQ1 mirror columns in ElementSources are kept in step with the first price break, as the Stock screen already does.
- **Large packs:** rows are written table by table in batches, with the progress shown on the button, as Build model does.

## Where the data will come from
- **QuickBooks Online** has products, prices and a purchase cost, but **no costed bill of materials** (bundles at most). For QuickBooks users, products and suppliers come from QuickBooks, and the elements, sources and BOM from a spreadsheet: route A or B.
- **Stock or manufacturing systems** (Unleashed, Katana, Cin7, Sage 200 BOMs) export BOMs and supplier prices as flat sheets: route B. Each can get a saved mapping. A direct connector later would feed the same engine, as the QuickBooks connection proposal suggests for orders.
- **Online version:** the engine is plain shared JavaScript working on loaded tables, so the same code runs against the database through the API store (`store.online`) with no changes to the rules.

## How it would be built
1. **Engine:** a "Product structure" import target. It reads several tabs or one flat sheet into the seven tables, matches by natural keys, plans adds, updates and replacements in load order, and logs one import. Existing targets are unchanged. *Node worked examples*: matching, flat-sheet splitting, BOM replacement, variant reduction, undo.
2. **Checks and cost preview:** the dry run, error and warning lists, the cost and lead-time preview with reconciliation, and the variant-difference report.
3. **Template and export:** "Download template" and "Export current products" (an .xlsx built in the panel, with no library, as the .pptx is), with drop-downs and the instructions tab.
4. **Helpers:** the Element Code column; "Suggest variant groups"; possible-duplicate elements.
5. **Manual:** a new section under Import, and the edition row.

Steps 1–2 are useful on their own, with CSV or pasted tabs. Step 3 makes it pleasant.

## Questions for the user (recommended answer first)
1. **Formats:**
   - **Both: the import pack and one flat sheet (recommended).**
   - The import pack only.
2. **Variant bill-of-materials lines in the file:**
   - **Full lists, with Antic working out the differences (recommended); "differences only" as an option.**
   - Differences only.
3. **How it will be used:**
   - **First-time set-up and repeated round trips (export, edit, re-import) (recommended).**
   - First-time set-up only (simpler: no replacing of BOMs or price breaks).
4. **Add an Element Code column?**
   - **Yes, optional, matched first (recommended).**
   - No, match elements by name only.
5. **Reconciliation tolerance for the cost preview:**
   - **2% (recommended)**, changeable per import.
   - Another figure.
6. **Elements on the parent that a variant doesn't use:**
   - **Flag them for now; add a "not used" marker later if needed (recommended).**
   - Add the marker as part of this work.

## Status
Proposed 18/12/2026; answered and built the same day (see Build status below).

## Decisions (user, 18/12/2026)
The user chose every recommended answer: both formats; variant lines as full lists (differences worked out by Antic, "differences only" as an option); first-time set-up and round trips (BOMs and price breaks of products and sources in the file are replaced); an optional Element Code, matched first; a 2% tolerance; parent elements a variant doesn't use flagged.

**Changed in the build (decision 6):** the Products screen already treats a variant's own line with Qty 0 as "leave the parent's out", so a full list that leaves out a parent element stores a 0 line, and the check says so. The cost is then right with no new marker.

## Build status (18/12/2026)
Steps 1, 2 and 4 are built; step 3 as Import sheets in the workbook rather than a downloaded file. Tested in Node (`tests/structureimporttest.js`, 76 examples; all 21 sets pass) and in the browser on the demo: export then read back = 212 records, no change; a price change, a new variant with a full list, a bad line, import and undo; a flat sheet; a real .xlsx file. Published live as version 2026-12-18 09:07 (once uploaded); the user confirmed it in Excel on 19/12/2026 (live version 2026-12-19 04:01).
- **Engine:** `addin/src/js/import-structure.js`. **Screen:** `addin/src/js/screens/import-structure.js`, inside the Import screen.
- **Element Code:** Elements[Code], added by `ensureColumns` (Import and the Products screen); `shared/schema.js` and migration `002_element_code.sql`. Not yet in the Excel template.
- **Not done:** a downloadable .xlsx template (the online version will need one); new suppliers' payment days count as 0 in the preview until saved.
