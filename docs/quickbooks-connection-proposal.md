# QuickBooks Online connection: proposal (2026-12-12)

## Status

Proposal only. Nothing has been built. The choices in section 8 are waiting for the user.

## 1. What this is for

The aim is to read data straight from QuickBooks Online (QBO) into Antic, without exporting a file first. This makes testing more thorough: real volumes, real customers and products, repeated pulls, and a check that Antic's Actual figures agree with QuickBooks.

It is also the first of several connections (Shopify, Xero and others later), so it is built as a general connector framework with QuickBooks as its first provider.

## 2. Why the panel can't talk to QuickBooks on its own

The panel is static files on GitHub Pages, running in the user's browser or Excel. QuickBooks makes that impossible on its own:

- **Sign-in:** QBO uses OAuth 2.0. Exchanging the sign-in code for tokens needs the app's client secret. A secret placed in the panel's JavaScript would be visible to anyone.
- **Browser calls:** the QBO API is meant to be called from a server, not from a web page on another site.
- **Keeping the connection:** the access token lasts one hour. The refresh token changes value about every 24 hours, and each new value must be stored. Intuit now caps a refresh token at five years. These tokens must not go in the workbook, because the workbook is shared on OneDrive.

So a small server is needed: the **connection broker**. It holds the secret and the tokens, and passes Antic's requests on to QuickBooks.

## 3. Design

```
Antic panel (Excel / browser)
   │  1. "Connect to QuickBooks": a sign-in window (Office dialog)
   │  2. "Pull from QuickBooks": a request with the connection key
   ▼
Connection broker (small serverless app, HTTPS)
   - OAuth: start, callback, refresh, disconnect (revoke)
   - Tokens stored encrypted, one record per connection
   - Proxy: runs QBO queries, pages through results, returns plain JSON
   ▼
QuickBooks Online API (sandbox first, then production)
```

### The broker

- **Hosting:** Azure Functions in UK South (recommended). This matches the online plan, keeps data in the UK, and the free consumption allowance covers testing. Cloudflare Workers is a cheaper and simpler alternative, but it is a different platform from the online plan.
- **Endpoints:**
  - `/connect/start?provider=qbo`: sends the user to Intuit's sign-in.
  - `/connect/callback`: receives the code, gets the tokens and stores them.
  - `/data/qbo/<entity>?since=…`: returns the records, pages through them (up to 1,000 a page) and refreshes the token when needed.
  - `/connections/<id>` DELETE: revokes the tokens and forgets them.
- **Storage:** Azure Table Storage. The refresh token is encrypted with a key kept in app settings or Key Vault. Each record holds the QuickBooks company ID (realmId), the company name and the dates.
- **Providers as plug-ins:** each provider has the same shape: authorise URL, exchange, refresh, revoke and fetch(entity, since, page). Adding Shopify later means adding a provider, with no change to the panel's import.
- **How the panel proves who it is (testing phase):** connecting returns a random connection key. The panel keeps it in the workbook's Connections table. Anyone who has the workbook and Edit on Import can pull from that company. That is acceptable with a sandbox company. Before Tache's real company is connected, this moves to Microsoft sign-in (Entra single sign-on through Office.js), as the online plan proposes.

### In the panel

- **Administration → Connections** (menu id `connections`, Manage needed to connect or disconnect). It lists each connection (provider, company, sandbox or live, last pull) with **Connect**, **Test** and **Disconnect**. Sign-in uses `Office.context.ui.displayDialogAsync`, because Intuit's sign-in page can't be shown inside the panel.
- **A Connections table** (on a new Connections sheet, created by the panel) holds ConnectionID, Provider, Company, RealmID, Environment, Key and LastPull per entity. It holds no tokens.
- **Import gets a fourth source:** "QuickBooks", next to file, paste and selection. The connector turns QBO records into rows with fixed column names. The existing import engine (`T.IMPORT_TARGETS`) then does what it already does: guessing columns, saved mappings, "names not found", creating customers and products, Source Ref updates, the import log and undo. Very little of the engine is new.

## 4. What is pulled (first version, read-only)

| QuickBooks | Antic import target | Notes |
|---|---|---|
| Customer | Entities (Customer) | DisplayName; SalesTermRef becomes a Payment term; CurrencyRef becomes the Currency term |
| Vendor | Entities (Supplier) | as above |
| Term | Commercial terms (Payment) | DueDays, or a day of the month (End of month) |
| Item | Products | Name, Sku (matched first, as the import does now), UnitPrice, PurchaseCost, Type |
| Invoice, SalesReceipt | Orders (Actual, status Quick Books) | one order per product line; TxnDate = order date; net line amount (UK VAT is handled through TaxCodeRef, so the amount is never VAT-inclusive) |
| CreditMemo | Orders (negative, a return) | |

- **Stable references:** the Source Ref becomes `QBO:<entity>:<Id>:<LineId>`. A pull updates the same order every time, even after the invoice is edited in QuickBooks.
- **Only what changed:** the first pull takes everything from a chosen start date. After that, each pull asks only for records changed since the last pull (`MetaData.LastUpdatedTime`).
- **Deletions:** invoices deleted or voided in QuickBooks are found through QuickBooks' change list (it covers the last 30 days). Antic lists them and offers to remove them, which can be undone like any import.
- **The reconciliation check (for testing):** after a pull, Antic fetches QuickBooks' Profit and Loss report by month for the same dates and compares it with Antic's Actual sales and product cost from the Ledger. It shows the difference by month, so mismatches stand out.

**Later steps (not in the first version):**
- Bills and Expenses to Overheads (this needs the planned overheads import target).
- Payments to actual cash dates, so Actual debtor days come from real receipts.
- Accounts (with AcctNum) to Accounts and nominal codes, which ties in with cost of sales by nominal code.
- Writing back to QuickBooks: not proposed.

## 5. Later connections

- **Shopify:** a provider with OAuth and the GraphQL Admin API. Orders become Orders, Customers become Entities, and Products with variants become Products with variants (they map well onto SKU variants). Inventory levels could later feed opening stock or stock counts.
- **Xero:** OAuth 2.0 and the Accounting API, mapped much as QuickBooks is.
- **Alternative: a unified API service** (Apideck, Codat, Merge, Rutter):
  - **For:** one integration for many systems, and they handle OAuth and hosting.
  - **Against:**
    - a monthly cost per connected business;
    - another company processing Tache's financial data, which needs a data processing agreement;
    - a common data model that can drop detail Antic needs, such as line items, SKUs and terms.
  - **Recommendation:** build our own broker for QuickBooks now. The provider plug-in shape means a unified service could replace a provider later if the list of systems grows.

## 6. Costs and Intuit's rules

- **Intuit Developer:** a developer account is free and comes with sandbox companies. You can pick the country (choose UK). Development keys work only with sandbox companies.
- **API usage:** under Intuit's App Partner Program, reading data counts as "CorePlus" calls. The free Builder tier allows 500,000 a month and blocks calls beyond that rather than charging for them. Antic's pulls are small: one call fetches up to 1,000 records. There is also a limit of 500 requests a minute per company, and the broker paces itself to stay under it.
- **Going live with Tache's real company** needs production keys. For those, Intuit asks for:
  - its app assessment and security questionnaire;
  - links to a privacy policy and an end-user licence agreement;
  - a stable web address.

  This fits the hosting item, and Antic's own domain would help.
- **Azure:** a free account or pay-as-you-go. Testing use should cost little or nothing.
- **Accounts:** I can't create these accounts. You create the Intuit Developer account and app, and the Azure subscription. I build the broker and the panel, and write step-by-step deployment instructions.

## 7. Build order

1. **Broker and Connections screen:** OAuth against a UK sandbox company, connect, test and disconnect. Tested with a local copy of the broker first.
2. **Pull into Import:** Customers, Suppliers, Terms, Items, then Invoices, Sales receipts and Credit notes. Only changes after the first pull; deletions listed.
3. **Reconciliation check:** QuickBooks' P&L against Antic's Actual by month.
4. **Before Tache's real company:** Microsoft sign-in in place of the connection key, Intuit's production checks, and a privacy policy and EULA.
5. **Later:** expenses to overheads, payments to cash dates, accounts, then Shopify.

Steps 1 to 3 are the testing solution asked for.

## 8. Choices for the user

1. **Where the broker runs:** Azure Functions, UK South (recommended) / Cloudflare Workers / a unified API service.
2. **First data:** customers, suppliers, terms, products and sales (invoices, sales receipts, credit notes) (recommended) / also bills and expenses now.
3. **Direction:** read-only (recommended) / also write back to QuickBooks.
4. **When to pull:** on demand from the Import screen, only changes after the first pull (recommended) / also on a schedule.
5. **Which company first:** a UK sandbox company, then Tache's real company after the production checks (recommended) / Tache's real company as soon as possible.
6. **Reconciliation check in the first version:** yes (recommended) / later.
