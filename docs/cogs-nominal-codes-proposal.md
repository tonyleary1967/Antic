# Cost of sales by type and nominal code (proposal, 11/12/2026)

## The request (user, 11/12/2026)
Give each product element an accounting nominal code (NC), with a default when the element is created and an override, so the Trading Account shows where each kind of direct cost of sales goes. The user's outline:
1. Define a cost of sales model.
2. Configure cost of sales types, for example:
   - Direct product costs
   - Packaging and freight / shipment, including postage
   - Direct sales costs, for example commissions
   - Fees, including licensing
   - Direct production costs, for example fulfilment
3. Assign a default NC from the chart of accounts, with an override.

## What exists today
- **Chart of accounts:** AccountGroups (GroupID, Name, Section) and Accounts (AccountID, Name, GroupID). The template already has four groups in the Cost of sales section: G01 COGS, G02 COGS-DEL, G03 COGS-LAB, G04 COGS-MAT. Only overheads use accounts today.
- **Product cost in the Ledger:** every element's cost is one line, Cost of sales / **Product cost** (bought for the order, or "From stock"), plus separate lines for import duty, licence fees on the order, royalties, rebates and stock adjustments. So the P&L shows one product cost figure.
- **Elements** have a Type (ElementTypes: Card, Size, Material, Finish, Envelope, Fees, Licence Fee) and, since 10/12, a Stocked setting.

## Proposed design

### 1. The cost of sales model: types are account groups, codes are accounts
- **Cost of sales types** are the account groups whose Section is Cost of sales. No new list: the chart of accounts stays the one place where codes live, and the same accounts can be used by overheads too (a freight bill entered as an overhead, for example).
- **Nominal codes** are the accounts in those groups. Accounts gets an optional input column **Code** (your accounting system's nominal code, for example 5000), shown as "5000 · Packaging" wherever an account is picked or reported. AccountID stays the hidden key, as SKU sits beside ProductID.
- **Set up the cost of sales model** (a button on Accounts & groups, and in Workbook set-up) adds the five types you listed, each with one account, after showing you exactly what it will add or rename (see question 2):

| Type (group) | Example code (account) |
|---|---|
| Direct product costs | 5000 Materials and bought-in product |
| Packaging and freight | 5100 Packaging, freight and postage |
| Direct sales costs | 5200 Commission |
| Fees and licensing | 5300 Licence fees |
| Direct production costs | 5400 Fulfilment |

  You can add more accounts under any type, rename them, and type your own codes.

### 2. Assigning a code to an element
- **ElementTypes** gets an input column **AccountID**: the default code for every element of that type (for example Envelope → Packaging and freight, Licence Fee → Fees and licensing, Card → Direct product costs).
- **Elements** gets an input column **AccountID**: blank = its type's default; filled = the override.
- **A business-wide default** (the first account in "Direct product costs") catches anything with no code, so nothing falls out of the Trading Account.
- **Products → Elements:** a "Nominal code" field, showing "As its type (5100 · Packaging and freight)" until changed, with "Change it for every <type> element", as the Stock field works. The product's bill of materials shows each line's type of cost.
- **Element types:** a small list (on Accounts & groups or Products) to set each type's default code and Stocked setting together.
- **Import:** a product import's new elements take their type's default code.

### 3. In the Ledger
- Product cost rows are split by **element account** as well as by supplier and currency:
  - **Line** = the cost of sales type (the group name, for example "Packaging and freight");
  - **Account** = the nominal code's name (for example "5100 · Packaging, freight and postage");
  - "From stock" moves to a new column **Supply** ("From stock" / "Bought for order"), because Account now holds the code.
- **Until codes are assigned** every element uses the default, so existing reports show the same total, now under "Direct product costs" instead of "Product cost". (Question 3 offers keeping the name "Product cost" for the default.)
- **Unchanged lines:** import duty, licence fees typed on the order, royalties, supplier rebates and stock adjustments keep their own lines (question 4 offers moving stock adjustments under the element's code).
- **Orders with no elements** (only an Order Cost) go to the default code.
- **Stock:** buying into stock stays on the balance sheet; the code applies when the stock is sold (cost of sales), so the Trading Account is right whichever way the element was supplied.

### 4. Reports
- **P&L and Income & expenditure sheets:** Cost of sales lists each type in the order of the groups, then gross profit, so the sheet becomes a Trading Account. A tick (or the existing pickers) can show the codes under each type.
- **Analysis:** the existing dimensions Line (type) and Account (code) work at once; a new ready-made report **Trading account** shows sales, each cost of sales type and code, gross profit and each as a % of sales, by month or year.
- **Measures:** "Cost of sales from stock" and "bought for orders" read the new Supply column instead of Account.

## Questions for the user (recommended answer first)
1. **Where do the cost of sales types live?**
   - **As account groups in the Cost of sales section of the chart of accounts (recommended).**
   - A separate list of cost types, each pointing to a code.
2. **What happens to the existing groups G01–G04 (COGS, COGS-DEL, COGS-LAB, COGS-MAT)?**
   - **Rename them to the matching new types and add the two missing ones (recommended):** COGS-MAT → Direct product costs, COGS-DEL → Packaging and freight, COGS-LAB → Direct production costs, plus Direct sales costs and Fees and licensing; COGS stays for anything general. Accounts already in them stay where they are.
   - Leave them alone and add the five new types beside them.
3. **What should costs with no code show as?**
   - **"Direct product costs", the default type (recommended).**
   - Keep the old line name "Product cost" for them.
4. **Stock adjustments and planned loss:**
   - **Keep their own "Stock adjustments" line (recommended):** shrinkage stays visible.
   - Post them under the element's code.
5. **Costs that are a % of the sale (commission):** elements are a cost per unit today.
   - **Per unit for now, and a later step adds "% of selling price" as an element cost basis (recommended).**
   - Add the % basis in this build.

## Build (tested in Node, Excel and the browser)
1. Columns (Accounts Code, ElementTypes AccountID, Elements AccountID), the set-up button, the Elements field and the element types list.
2. The Ledger split, the Supply column and the measures.
3. The P&L sheet as a Trading Account, the ready-made report and the manual.

## Status
- **User's decisions (11/12/2026):** all five recommended answers.
- **Built 11/12/2026.** Tested in Node (`cogstest.js`, 26 examples) and the browser. Confirmed in Excel by the user on 2026-12-12. The columns are added by the panel (`T.ensureCogsColumns`), not the template.
