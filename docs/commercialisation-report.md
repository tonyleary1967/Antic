# Selling Antic: how to charge, sell and run it as a product

*Report dated 07/12/2026. Prices, fees and rules change, so anything marked "(checked 12/2026)" should be checked again before you rely on it. Sources are listed at the end.*

---

## 1. The recommendation in short

1. **Charge a subscription per business, not per user, in three tiers, billed yearly (monthly allowed at a higher price).** Add a paid set-up package for new customers and a 30-day free trial. As a starting point: **Starter £49, Standard £99 and Plus £199 a month, excluding VAT**, with two months free for paying yearly. Tache gets a "founding customer" price, fixed for two years, in return for being a reference.
2. **Sell through your own website first, and keep the deployment you already have.** Each business's Microsoft 365 admin deploys Antic from your hosted manifest. When the product and the website are settled (after roughly 5–10 paying businesses), **add a free AppSource listing** marked "requires a subscription" so people can find Antic in Excel's add-in store. Leave Microsoft's own billing (a "transactable SaaS offer") until there is a clear reason for it.
3. **Manage subscriptions with Stripe and a very small licence service of your own.** At first each business gets a **licence key**, which its admin enters once in the workbook. The panel checks it with your licence service when it opens and keeps a signed answer for 14 days, so short outages don't matter. Microsoft sign-in (SSO) comes later. Sign-in and roles inside the workbook (PINs, the Users sheet) stay as they are. **When a subscription lapses, Antic goes read-only:** people can view, print and export, but not edit or build the model. The workbook is theirs and always opens in plain Excel.
4. **Before you take the first payment you need to:**
   - set up a limited company;
   - pay the ICO fee;
   - **move off GitHub Pages**, whose terms don't allow hosting commercial software (SaaS);
   - buy the domain;
   - put terms of service, a privacy policy and a data-processing addendum in place;
   - set up Stripe and build the licence check.

   Rough costs: **£1,900–£5,300 in the first year** (set-up costs plus the first year's running costs; mostly legal templates, the accountant and insurance), then **£1,100–£2,800 a year** to run, plus payment fees of about 2–3% of revenue. Rough effort: **4–6 weeks** of your time with Claude's help before the first paid customer. Another 2–4 weeks covers the AppSource listing and Microsoft sign-in.

The main reasons:

- Antic's value is to a business as a whole (one model, one workbook), and its users are small finance teams of 1–5 people, so per-user pricing would mostly cause friction.
- Business data never leaves the customer's own workbook. That makes the legal side (GDPR) and the technical side much lighter than for most software sold this way, and it's a strong selling point.
- Microsoft no longer sells paid add-ins directly. Add-ins are always free to download, and payment is either your own or through a linked SaaS offer that needs a full Microsoft-integrated service. That service is too much to build for a handful of customers.

---

## 2. Where Antic stands today

These facts shape the choices:

- **Product:** an Excel workbook plus an Office add-in panel (plain HTML/CSS/JS). It runs on Windows, Mac and Excel on the web.
- **No server:** all business data stays in the customer's workbook on their own OneDrive or SharePoint. Users, roles and PINs also live in the workbook.
- **Hosting:** the site is on GitHub Pages at tonyleary1967.github.io/tacheter, from a **public** repository, so anyone can read the code. There are live and test channels (`docs/hosting.md`).
- **Deployment:** each business's Microsoft 365 admin deploys the add-in from `<address>/manifest.xml` (Integrated apps). A domain is planned but not bought yet.
- **Customer:** one, Tache (a small UK greeting-card business), after a demo.
- **Support material:** a user manual with an admin section, an in-panel feedback button (💬), and frequent updates that panels pick up automatically.

---

## 3. Question 1: how to charge

### 3.1 The options compared

| Model | How it fits Antic | Verdict |
|---|---|---|
| **One-off purchase** (perpetual licence) | Antic is a hosted panel that you update every week. A one-off price doesn't pay for ongoing hosting, fixes, Excel changes or support, and customers would expect updates for free. The money would be lumpy and hard to plan. | No. You could offer "pay for 3 years up front" to customers who dislike subscriptions. |
| **Subscription per user (seat)** | Common in FP&A software, but Antic has no central accounts, so counting seats would need sign-in for everyone. Small businesses would share PINs to avoid paying for extra seats. It also discourages adding the people (directors, a bookkeeper) who make the tool stick. | No, but a user limit can be part of the tiers. |
| **Subscription per business** | One price per business (per workbook and organisation) matches how Antic is used and what it's worth. It's easy to explain, easy to enforce with a licence key, and what small-business buyers expect from tools such as Float, Brixx and Fathom. | **Yes.** |
| **Tiers** | Lets a tiny business start cheaply and lets bigger users pay more. Tiers should follow things that grow with value, such as users, parameter cases and currencies. They shouldn't lock away the core model. | **Yes, three.** |
| **Free plan (freemium)** | Antic needs set-up and some financial know-how, so free users would cost support time without many becoming paying customers. | No. A trial is better. |
| **Free trial** | Standard in this market. Brixx offers 7 days and Float has trials. Microsoft's own SaaS trials run 1–180 days. A trial can start in the demo workbook. | **Yes, 30 days**, because a business needs time to load its own orders. |
| **Paid set-up / onboarding** | Loading a business's customers, products, terms and opening figures is real work, and it's where most small-business software projects fail. | **Yes**, as a fixed-price package. |
| **Usage-based** (by order lines or Ledger rows) | Hard to predict for customers and adds friction. | No. |

### 3.2 What similar tools charge (checked 12/2026)

| Tool | What it is | Published price |
|---|---|---|
| Brixx (UK) | Cash flow and planning, browser-based | about £24–£30 a month for one plan; extra plans £5 a month each; 7-day trial |
| Fathom | Reporting and forecasting on top of Xero/QuickBooks | from about £38 a month for one company |
| Float (UK) | Cash flow forecasting | Essentials about £79 a month yearly, £99 a month monthly (for businesses under £2m turnover); higher tiers are more |
| LivePlan | Business plans and forecasts | from about $20 a month |
| Cube | FP&A platform with an Excel add-in | quote-based, reportedly from about $1,250 a month (older tiers $1,500–$2,800 a month) |

Antic does more than Brixx or LivePlan: full order-level modelling, contract terms, scenarios and parameter cases, multiple currencies, P&L, balance sheet and cash flow. It also works inside Excel, which finance people like. But it's a new, small-supplier product without accounting-system connections, so it can't charge FP&A-platform prices. **The right band is between Float and Cube, at the lower end.**

### 3.3 Suggested tiers (starting points to test, all excluding VAT)

| | **Starter** | **Standard** | **Plus** |
|---|---|---|---|
| Monthly | £49 | £99 | £199 |
| Yearly (2 months free) | £490 | £990 | £1,990 |
| Named users in the workbook | up to 3 | up to 10 | unlimited |
| Parameter cases | Base + 2 | unlimited | unlimited |
| Currencies | 1 | multiple | multiple |
| Imports (QuickBooks, CSV) | yes | yes | yes |
| Reports, dashboards, PDF and PowerPoint | yes | yes | yes |
| Support | email | email, next working day | email + 2 review calls a year |

- **Set-up package:** about £450–£1,500 one-off, depending on how much data you load for them. Could be waived on yearly Plus plans.
- **Founding-customer offer for Tache:** for example Standard at 50% off, fixed for 24 months, in return for a testimonial, a case study and being a reference.
- **Accountants and bookkeepers:** later, a partner price, for example 20–30% off for each client business they manage. Brixx and Fathom both sell heavily through accountants.

Keep the tiers simple at first. The user and case limits only need to be checked loosely (the panel shows a reminder and you have a conversation). They don't need hard blocks.

---

## 4. Question 2: how customers find, get and open Antic

### 4.1 The routes

| Route | What it gives you | What it costs you |
|---|---|---|
| **Your own website** (for example antic.co.uk) | Your story, pricing, the demo video, the manual, trial sign-up and checkout. It's where accountants and referrals send people, and it's needed for every other route anyway. | Building and looking after a small site. Search engines bring traffic only slowly. |
| **Direct deployment by the business's Microsoft 365 admin** (Integrated apps → upload custom app → link to your `manifest.xml`) | What you do today. No Microsoft review, you control releases, and the admin can deploy to the whole company. It works for any business with Microsoft 365 business plans. | The customer needs an admin who's willing, and the link has to come from you. It doesn't help anyone discover Antic. Businesses on personal or family Microsoft 365 have no admin centre and must install it themselves, from Upload My Add-in or the `wef` folder on a Mac. |
| **AppSource / Microsoft Marketplace listing** (free to list; the add-in itself is free to download) | Antic shows up in Excel's own add-in store (Home → Add-ins), which people trust. One click to install for a user, and admins can deploy it from the store. Microsoft certification gives credibility. | You need a Partner Center account, a verified business and Microsoft's validation of every manifest change. The listing must say clearly that a subscription is needed, and first use must show value (a trial does this). You give up some control over when releases go out. |
| **AppSource with Microsoft billing** (a "transactable" SaaS offer linked to the add-in) | Customers pay through their Microsoft bill and admins assign licences in the Microsoft 365 admin centre. The fee is low (3%). | A lot to build: a multi-tenant Entra ID app, a landing page, the SaaS fulfilment APIs (resolve, activate, webhooks) and licence checks through Microsoft Graph. Only work or school accounts can buy. Too much for the first 10–20 customers. |
| **Accountants and bookkeepers as resellers or partners** | Small businesses trust their accountant's tools. One accountant can bring many clients. | Partner pricing and some training material. |

### 4.2 Recommendation

**Use all of them, in stages.**

1. **Now:** website + direct admin deployment (what you do today, moved to the domain), with you onboarding each business personally. That's the right way to sell to the first few businesses, and it's how you'll learn what they will pay.
2. **After about 5–10 paying businesses:** a **free AppSource listing** ("additional purchase required"), with the same hosted add-in, a 30-day trial on first sign-in, and a link to buy on your website. AppSource becomes a shop window and a trust signal. Payment stays with you.
3. **Only if** larger customers ask to pay through Microsoft, or AppSource brings real volume: a **linked transactable SaaS offer** using Microsoft licence management.
4. **In parallel:** talk to a few accountants and bookkeepers; Tache's accountant is an obvious first one.

---

## 5. Question 3: managing access and subscriptions

### 5.1 The pieces

```
Customer's Excel ──► Antic panel (your domain) ──► Licence service (your small backend)
      │                                                    ▲
      └── workbook on their OneDrive/SharePoint            │ webhooks
          (all business data, users, PINs)          Stripe (billing, invoices, customer portal)
```

Three things identify a business:

- **Licence key:** a random code such as `ANT-7K3Q-2M9X-…`, issued when the business subscribes. It's held in the workbook (for example on a Settings or Users sheet) and entered once by the business's Antic System admin.
- **Workbook identity:** the workbook's address (`Office.context.document.url`) and a random ID that Antic writes into the workbook at set-up.
- **Microsoft tenant (later):** the organisation ID that Microsoft sign-in returns.

### 5.2 The licence check in the add-in

- When the panel opens, it sends the licence key and the workbook ID to `https://api.<domain>/licence`. Nothing else is sent: no business data and no user names.
- The service answers with a **signed** reply containing the plan, the limits, the expiry date and an "offline until" date (14 days ahead). The panel checks the signature with a public key built into its code and caches the reply (localStorage plus a copy in the workbook). The service can be down, or the user can be offline, for up to 14 days without anyone noticing.
- **Copying the key:** the service records how many separate workbooks use each key. More than the plan allows (for example 2, a live model and a copy) produces a polite warning, and after that a conversation with you. The panel never locks anyone out silently.
- **Trial:** a new workbook with no key starts a 30-day trial. The service keeps the trial dates per workbook ID, so a cleared browser doesn't restart it. The Microsoft tenant ID can be checked too once SSO is in.

**Be realistic about protection:** the panel is JavaScript that runs on the customer's computer, so a determined person could get round any check. Aim to keep honest businesses honest:

- move the site to a private repository (Section 6, step 3);
- minify the published code;
- put a copyright notice and licence terms on it;
- sign the licence replies.

Your real protection is that the value comes from updates, support and the hosted service. Don't put any effort into heavy copy protection.

### 5.3 Sign-in: licence key now, Microsoft SSO later

- **Keep the PIN sign-in and roles in the workbook.** They control who can do what inside a business, and that doesn't need to change.
- **Licence key first.** It works for every customer, including those on personal or family Microsoft accounts, needs no Azure app registration, and matches per-business pricing.
- **Microsoft sign-in (Entra ID SSO) next.** Use "nested app authentication" (NAA) with Microsoft's MSAL library, which Microsoft declared generally available across Microsoft 365 hosts in May 2025. Microsoft's current guide lists Excel among the supported hosts and says to keep a fallback (the Office dialog sign-in) for older Office versions. SSO would give you:
  - The organisation (tenant ID). Every licence can then be tied to an organisation, so a key copied to another company is spotted at once.
  - The person's name and work email. The panel could then sign people in with their Microsoft account instead of a PIN, if a business wants that. The PIN would stay as the option for businesses without Microsoft 365 business plans.
  - The groundwork for a transactable AppSource offer later, which needs Entra ID.

### 5.4 Billing: your own (Stripe or Paddle) versus Microsoft's

| | **Stripe** | **Paddle** (merchant of record) | **Microsoft transactable SaaS offer** |
|---|---|---|---|
| Fee (checked 12/2026) | UK cards 1.5% + 20p (premium cards 1.9% + 20p; +2% if currency is converted); Stripe Billing adds about 0.5–0.7% | 5% + 50¢ per transaction, covering tax, invoices and chargebacks; $20 per chargeback | 3% store service fee, taken at payout |
| Who handles VAT and sales tax | You (Stripe Tax can calculate it for an extra fee) | Paddle: it's the legal seller everywhere | Microsoft collects and pays the tax in most markets |
| Invoices, yearly plans, bank payments | Yes: invoices, Bacs Direct Debit and a customer portal where customers change cards and plans | Yes | Through the customer's Microsoft bill |
| Work to set up | Low: Stripe Checkout, the customer portal and a webhook to your licence service | Low | High (see Section 4.1) |
| Best for | UK and EU business customers. Most will have VAT numbers, so EU sales are reverse-charged and simple. | Many small overseas customers, where you'd rather never think about foreign VAT | Larger organisations that buy through Microsoft |

**Recommendation: Stripe.** Your buyers are businesses, mostly in the UK. At £99 a month Stripe costs about £2–£3 per payment and Paddle about £5.30. Stripe's hosted pages (Checkout, the customer portal and invoices) mean almost no billing screens to build. Look at Paddle again if many sales come from consumers or sole traders abroad.

### 5.5 When a subscription lapses

The workbook is the customer's own data, so never hold it hostage. Suggested steps:

| Point | What the panel does |
|---|---|
| 14 days before a yearly renewal | Stripe emails a reminder (you set this up in Stripe). |
| Payment fails | Stripe retries for about 2–3 weeks (dunning). The panel shows a yellow note to System admins: "Payment problem: update your card". Nothing is blocked. |
| Subscription ends (or the trial ends without payment) | A **14-day grace period**, with a red note on every open. |
| After grace | **Read-only:** browsing, Analysis, Dashboards, printing, PDF and PowerPoint, and Copy as text still work. Saving, import and Build model are refused, using the same mechanism as a View-only role (`T.guardStore`, `main.ro`). |
| Always | The workbook opens and works as a normal Excel file. The Ledger, the report sheets and the formulas stay. A customer who resubscribes picks up where they left off. |

### 5.6 Several users per business

- One subscription covers the whole business, with the users counted as in the tier (from the Users sheet; later, distinct Microsoft sign-ins).
- Users still sign in with PINs (or later with Microsoft) and roles control their access, as today.
- Users who go over the limit see a reminder, not a block.
- **Several workbooks** (for example a group with several companies, or a "what-if" copy): each subscription allows the live workbook plus one copy. A group buys one subscription per company, with a discount for extra companies (as Brixx and Float do).
- **Accountants:** one partner account with many client licence keys, billed together.

---

## 6. Question 4: what's needed to build it

### 6.1 Step by step

**Phase A: foundations (before the first invoice), about 2 weeks of your time**

1. **Company:**
   - Set up a private limited company: £100 online at Companies House since 01/02/2026.
   - Open a business bank account.
   - Decide who owns the code (yours and Angie's?) and **assign the intellectual property in Antic to the company** in writing.
   - Tell your accountant. Note that the yearly confirmation statement is now £50.
2. **Name check:**
   - Search the UK trade mark register (UKIPO) for "Antic" in classes 9 and 42 before buying the domain or printing anything. Register it if it's clear: about £170 online for one class, plus £50 for each extra class (check the current UKIPO fees).
   - Keep "Angie n Tony Including Claude" private, as already agreed.
3. **Domain and hosting (required: GitHub's terms don't allow Pages to be used for commercial SaaS):**
   - Buy the domain, for example antic.co.uk; about £10–£40 a year.
   - Move the live and test sites to **Azure Static Web Apps** (the Standard plan, which allows custom domains and private repositories and includes Azure Functions for the licence service) or to Cloudflare Pages + Workers. Both can serve from a private repository.
   - Change `build-publish.ps1` to deploy there, which also ends the manual upload.
   - Follow `docs/hosting.md` "Moving to the domain" for Tache's installs.
   - Make the code repositories private.
4. **Legal documents.** Use a solicitor-checked template pack or a fixed-fee solicitor, not documents written from scratch. You need:
   - **Terms of service / subscription agreement:** licence to use, fees, renewal and cancellation, read-only on lapse, limit of liability. The liability limit is important: Antic produces financial forecasts, so the terms must say they are planning estimates, not advice.
   - **Privacy policy:** what the website, the licence service, Stripe and feedback collect.
   - **Data processing addendum (DPA)** for the little personal data you process for customers (licence contacts and, with SSO, user names and emails), with sub-processors listed (Stripe, Azure or Cloudflare, your email provider).
   - **Cookie notice** for the website, if it uses analytics.
5. **Data protection:**
   - Register with the ICO and pay the data protection fee: **£52 a year** for tier 1 (micro organisations) since 17/02/2025.
   - Write a one-page record of processing.
   - Your strongest point: **customers' business data never reaches your servers**. Say this plainly on the website and in the admin section of the manual.
6. **Insurance:** professional indemnity plus cyber cover. Get quotes; something in the region of £300–£900 a year is a reasonable guess for a micro software business.
7. **VAT:**
   - You must register once taxable turnover passes **£90,000** in any 12 months.
   - Think about registering **voluntarily** from the start. Your customers are VAT-registered businesses that can reclaim it, so it costs them nothing, and you can reclaim VAT on your costs.
   - EU business customers with VAT numbers: reverse charge, so no EU registration.
   - EU **consumers** would bring in the EU's non-Union One-Stop Shop (OSS), which replaced MOSS. Avoid this simply by selling only to businesses; Paddle would also handle it.
   - Ask your accountant to confirm all of this.

**Phase B: sell and get paid, about 2–3 weeks**

8. **Website** (can be a static site on the same host):
   - Home page, features, pricing, the demo video, the manual, "For IT admins" (deployment, security and data), terms, privacy, contact.
   - "Start a 30-day trial" gives the admin deployment link and a quick-start guide.
9. **Stripe:**
   - Products and prices for the three tiers, monthly and yearly.
   - Checkout links, the customer portal and invoices for yearly plans.
   - VAT number collection.
   - Turn on Bacs Direct Debit if customers want it.
10. **Licence service** (Azure Functions or a Cloudflare Worker, plus a small table):
    - Tables: Customers (Stripe ID, company, contact), Licences (key, plan, status, renewal date), Workbooks (workbook ID, key, first seen, last seen, trial dates).
    - Endpoints: `/licence` (check), `/trial` (start), and `/stripe-webhook`, which updates status on payment, failure or cancellation.
    - Replies signed with a private key held only on the server.
    - A tiny admin page or script for you: issue keys, extend trials, see who's active.
11. **Panel changes** (in the add-in, which has no build step):
    - A licence module (`licence.js`): check when the panel opens, cache the reply, show a banner, add a "Licence" card under Administration where the admin enters the key.
    - Read-only mode through the existing `T.guardStore` and `main.ro`.
    - Tier limits shown as reminders.
    - Workbook ID written at set-up.
    - A manual update: a new "Subscription and licence" section and a row in "About this manual".
    - Test everything on the test channel first, as now.

**Phase C: support and operations, from the first customer**

12. **Support:**
    - A support@ mailbox (Microsoft 365 or Google Workspace, about £5–£6 per user per month).
    - The in-panel 💬 feedback, which could later send to your mailbox with the user's permission.
    - The manual, plus a short "known issues and changes" page on the website.
    - State response times in the terms (for example, next working day).
    - Keep a simple uptime check on the site and the licence service (free tiers exist).
13. **Release discipline:** the test channel, then live (already in place), plus a short public change log. Customers' panels update themselves, so make sure an update never breaks an older workbook. Set-up's Repair and `T.OLD_PARTS` already do this.

**Phase D: AppSource listing, about 2–4 weeks including Microsoft's review**

14. **Partner Center:** enrol in the Microsoft AI Cloud Partner Program (no fee) as the company and complete business verification. The `ProviderName` in the manifest ("Antic") must match the publisher name in Partner Center.
15. **The listing:**
    - Description, screenshots, a short video, and links to the privacy policy, terms and support.
    - Tick **"additional purchase may be required"** and say clearly that a subscription is needed after the 30-day trial.
    - Microsoft's policies require paid features to be disclosed and a clear first-run experience.
16. **Validation:**
    - Give the reviewers test instructions and a working trial (they'll use a test tenant), and make sure Antic works on all the platforms the manifest claims.
    - Expect at least one round of fixes. Common reasons for failure are a missing value proposition at first run, no test notes, a publisher name mismatch and broken links.
    - Every later manifest change needs re-submission, but ordinary code updates on your site don't.
17. **Optional:** Microsoft 365 App Compliance (Publisher Attestation, free; renewed each year). Some IT admins look for it.

**Phase E: later, when it pays for itself**

18. Microsoft SSO through NAA (Section 5.3), about 1–2 weeks.
19. A transactable SaaS offer with Microsoft licence management, if customers ask for it. Allow 4–8 weeks.
20. An accountant partner programme.
21. Accounting-system connections (QuickBooks/Xero APIs), which would be a large step up in what Antic is worth.

### 6.2 Rough costs (estimates, excluding VAT, checked 12/2026 where marked)

| Item | One-off | Per year |
|---|---|---|
| Company formation (Companies House, online) | £100 (checked) | £50 confirmation statement (checked) |
| Accountant (company accounts, VAT) | | £600–£1,500 (estimate) |
| ICO data protection fee, tier 1 | | £52 (checked) |
| Domain | | £10–£40 |
| Trade mark, 1–2 classes | about £170–£220 | renew every 10 years |
| Legal templates / fixed-fee solicitor review | £500–£2,000 (estimate) | |
| Insurance (PI + cyber) | | £300–£900 (estimate) |
| Hosting: Azure Static Web Apps Standard + Functions, or Cloudflare | | about £0–£150 (the Standard plan is a small fixed monthly fee per app; check the Azure calculator) |
| Email and support mailbox | | £60–£150 |
| Microsoft Partner Center / AppSource listing | £0 | £0 |
| Stripe | none | about 2–2.5% of revenue (UK cards + Billing) |
| **Total, year 1** | **about £800–£2,500** | **about £1,100–£2,800**, plus payment fees |

What it could earn:

- 10 businesses on Standard, yearly: **£9,900 a year**.
- 25 businesses, mixed tiers, averaging £110 a month: **£33,000 a year**, still under the VAT threshold.
- The main cost is your time on support and onboarding, which is why the paid set-up package matters.

### 6.3 Rough effort (your time, working with Claude)

| Phase | Effort |
|---|---|
| A: company, legal, hosting move, domain | 1.5–2 weeks (much of it waiting on others) |
| B: website, Stripe, licence service, panel licence module | 2–3 weeks |
| C: support set-up | 2–3 days |
| D: Partner Center + AppSource listing and validation | 1 week of work across 2–4 weeks |
| E: SSO (NAA) | 1–2 weeks |
| E: transactable SaaS offer | 4–8 weeks |

---

## 7. Decisions for you

1. **Prices and tiers:** are £49 / £99 / £199 a month (yearly £490 / £990 / £1,990) the right starting points? What should the set-up package cost?
2. **Tache's founding deal:** what discount, and for how long?
3. **Company:** a new limited company (recommended) or an existing one? Who owns it (you and Angie?), and confirm the code and IP go into it.
4. **Domain and name:** which domain (antic.co.uk, antic.app, …)? Run a trade mark search on "Antic" first.
5. **Hosting:** Azure Static Web Apps (Microsoft-aligned, recommended) or Cloudflare?
6. **Billing:** Stripe (recommended) or Paddle?
7. **VAT:** register voluntarily from day one, or wait until £90,000? Ask your accountant.
8. **Who can buy:** UK only to begin with, or UK + EU/worldwide? This affects VAT and whether Paddle makes more sense.
9. **Lapse behaviour:** is read-only after a 14-day grace period acceptable?
10. **AppSource timing:** list once you have about 5–10 customers, or sooner?
11. **Support promise:** what response time can you keep (next working day?), and will Angie share support?
12. **Tache's Microsoft set-up:** do they have Microsoft 365 business plans with an admin? This decides whether SSO and admin deployment will work for customers like them, or whether the licence key and self-install will be the main path for a while.

---

## Sources (checked 07/12/2026)

**Microsoft: add-ins, marketplace and sign-in**
- Microsoft Learn, *Monetize Office Add-ins through Microsoft Marketplace* (updated 28/10/2026): add-ins are free to download; payment is through a linked SaaS offer or your own system. https://learn.microsoft.com/en-us/partner-center/marketplace-offers/monetize-addins-through-microsoft-commercial-marketplace
- Microsoft Learn, *Commercial transaction capabilities and considerations* (updated 18/08/2026): 3% store service fee; SaaS trials of 1–180 days. https://learn.microsoft.com/en-us/partner-center/marketplace-offers/marketplace-commercial-transaction-capabilities-and-considerations
- Microsoft Learn, *Commercial marketplace certification policies* (sections 100, 1100, 1120). https://learn.microsoft.com/en-us/legal/marketplace/certification-policies
- Microsoft Learn, *Make your solutions available in AppSource and within Office*. https://learn.microsoft.com/en-us/office/dev/store/submit-to-the-office-store
- Microsoft 365 Developer Blog, *Top 5 AppSource validation errors for Office Add-ins submissions*. https://devblogs.microsoft.com/microsoft365dev/top-5-appsource-validation-errors-for-office-add-ins-submissions/
- Microsoft sample, *Office Add-in SaaS monetization sample*. https://learn.microsoft.com/en-us/samples/officedev/office-add-in-saas-monetization-sample/office-add-in-saas-monetization-sample
- Microsoft 365 Developer Blog, *Nested app authentication now generally available across Microsoft 365* (06/05/2025). https://devblogs.microsoft.com/microsoft365dev/nested-app-authentication-now-generally-available-across-microsoft-365/
- Microsoft Learn, *Enable nested app authentication in your add-in* (updated 23/01/2026). https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in

**Hosting**
- GitHub Docs, *GitHub Pages limits*: Pages may not be used mainly for commercial transactions or commercial SaaS. https://docs.github.com/en/pages/getting-started-with-github-pages/github-pages-limits
- Microsoft Learn / Azure, *Azure Static Web Apps hosting plans and pricing*. https://learn.microsoft.com/en-us/azure/static-web-apps/plans · https://azure.microsoft.com/en-gb/pricing/details/app-service/static/

**Payment providers**
- Stripe, *UK pricing*. https://stripe.com/gb/pricing
- Paddle, *Pricing*. https://paddle.com/pricing

**UK company, data protection and VAT**
- GOV.UK, *Companies House fees are changing from 1 February 2026*. https://www.gov.uk/government/news/companies-house-fees-are-changing-from-1-february-2026
- GOV.UK, *Data protection fee regime: government response* (tier 1 £52 from 17/02/2025). https://gov.uk/government/consultations/data-protection-fee-regime-proposed-changes/outcome/data-protection-fee-regime-government-response
- Lewis Silkin, *Fee payable to the ICO to increase in February* (2025). https://www.lewissilkin.com/insights/2025/02/06/fee-payable-to-the-ico-to-increase-in-february-102jzb9
- GOV.UK, *VAT rules for supplies of digital services to consumers*. https://www.gov.uk/guidance/the-vat-rules-if-you-supply-digital-services-to-private-consumers
- Stripe, *UK VAT on digital products* (the £90,000 threshold, the B2B reverse charge and the non-Union OSS). https://stripe.com/gb/resources/more/uk-vat-on-digital-products

**Similar products' prices**
- Brixx, *Pricing*. https://brixx.com/Pricing (third-party listings were used for the GBP figures)
- Float, *Cash flow forecasting software cost* (prices in GBP). https://floatapp.com/blog/cash-flow-forecasting-software-cost
- Fathom, *Pricing*. https://fathomhq.com/pricing and the UK partner pages
- Cube, *Pricing*. https://www.cubesoftware.com/pricing · ERP Research, https://erpresearch.com/erp-add-ons/fpa-planning/cube-software
- G2, *LivePlan pricing*. https://www.g2.com/products/liveplan/pricing

*Third-party price listings disagree with each other in places. Before you publish your own prices, check each competitor's own pricing page. This report is not legal or tax advice: have the terms checked by a solicitor and the VAT position confirmed by your accountant.*
