# Setting up Azure and Microsoft sign-in for Antic online (2026-12-13)

This guide covers checklist items **B1** (Azure subscription and budget alert) and **B2** (Microsoft sign-in, the "Entra app registration"). See `docs/online-setup-checklist.md`.

**How the work is split:**
- **Parts 1 to 3 are yours.** They involve an account, a payment method and sign-ins. Allow about 30 minutes.
- **Parts 4 and 5 are mostly Claude's**, run as scripts after you sign in once. That way every resource is created the same way each time and is recorded in the repository.

**When each part happens (offline first, decided 13/12/2026):**
- **Parts 1 to 3 and the app registration (4a, 4d)** happen early, at stage 2 of the checklist. They're free and let the screens on this PC sign in with real Microsoft accounts.
- **The resources that cost money (4b, 4c)** wait until the trial deploy (stage 3), about halfway through the build. Until then, everything runs on this PC.

Azure's screens change from time to time. If a menu isn't where this guide says, type its name in the search box at the top of the Azure portal.

---

## Part 1. Decide which Microsoft account owns Antic

Everything you create in Azure belongs to a **directory** (an Entra "tenant"), and the person who signs in first becomes its owner. Choose this once; moving later is awkward.

| Option | When to choose it |
|---|---|
| **A. Your own business's Microsoft 365 account** (an admin account on a domain you control) | Recommended if you have one that isn't Tache's. Antic then lives in your own business's directory. |
| **B. A new account just for Antic** | Recommended if Antic will become its own company, or if you only have a personal Microsoft account. Signing up for Azure with a personal account (outlook.com, hotmail and so on) creates a new directory called "Default Directory", which you can rename "Antic". |
| Not Tache's Microsoft 365 | Antic is your product and Tache is a customer, so Tache's directory shouldn't own it. Tache's staff will still sign in with their own Tache accounts. |

Whichever you choose, **use an account that only you control, and keep it safe.** It will be the master key to the service and every customer's data.

## Part 2. Create the Azure subscription

1. Go to **azure.microsoft.com** and choose **Try Azure for free** (or **Pay as you go**). Sign in with the account from Part 1.
   - The free account gives you some credit for the first 30 days and a set of free services for 12 months. It asks for a card to check who you are, but it doesn't charge unless you upgrade.
   - When the free period ends, upgrade it to **Pay-As-You-Go** (portal → Subscriptions → your subscription → Upgrade). Otherwise the resources stop.
2. Fill in the sign-up form: country United Kingdom, your details, the card and phone checks. **Claude can't do this part for you.**
3. When it finishes, open **portal.azure.com**. You should see "Subscriptions" with one subscription, for example "Azure subscription 1".
4. **Rename it** to make it clear: Subscriptions → the subscription → **Rename** → `Antic`.

## Part 3. Protect it and cap the spending

### 3a. Two-step sign-in
- **Microsoft Entra ID** → **Properties** → **Manage security defaults** → **Enabled**. This makes every account in the directory use the Microsoft Authenticator app, or a similar second step, to sign in.
- Set up the Authenticator app when you're asked at your next sign-in.
- If your Microsoft 365 business already uses "Conditional Access" policies, leave those in place instead.

### 3b. Budget alert (decided: about £50 a month)
1. Go to **Cost Management** → **Budgets** → **+ Add**.
2. Scope: the `Antic` subscription. Name `antic-monthly`, reset period **Monthly**, amount **50** (GBP).
3. Alerts: **Actual** at 50%, 80% and 100%, plus **Forecasted** at 100%. Send them to your email address.
4. Click **Create**.

A budget **warns, it doesn't stop** anything. Section 4c gives the expected costs; the alert is there to catch a surprise.

### 3c. Note two IDs for Claude (these aren't secrets)
- **Tenant ID:** Microsoft Entra ID → Overview → "Tenant ID".
- **Subscription ID:** Subscriptions → Antic → "Subscription ID".

Send both in the chat. They identify the directory and the subscription, but they don't give access to anything.

---

## Part 4. What Claude sets up (after one sign-in)

### 4a. Sign-in for the scripts
1. With your OK, Claude installs the **Azure CLI** (checklist C3).
2. Claude then runs `az login` in your Terminal panel. Azure's sign-in opens in your browser; you sign in as in Part 1.
3. The scripts then work for that session. Claude never sees your password.

### 4b. The resources (at the trial deploy; development first, all in UK South)

**Not created until stage 3.** The API host in the table (Function App) is provisional: decision D2 picks Functions, App Service or Container Apps at that point, once the time Build model takes is known.

The script will be `tools/azure/setup-dev.ps1`, kept in the repository. It's safe to run again: it only adds what's missing.

| Resource | Name | Purpose |
|---|---|---|
| Resource group | `rg-antic-dev` | A folder that holds everything below |
| PostgreSQL Flexible Server | `antic-dev-db` | The database (smallest "Burstable B1ms" size, 32 GB, automatic backups 7 days) |
| Function App (Node, consumption plan) | `antic-dev-api` | The API, Build model jobs, and later the QuickBooks connector |
| Storage account | `anticdevstore` | Needed by the Function App, and later for imported files |
| Key Vault | `antic-dev-kv` | Secrets: the database password, the QuickBooks keys and so on. Nothing secret goes in the repository or the chat |
| Static Web App (Free) | `antic-dev-web` | The web screens (the same screens as the add-in) |
| Application Insights | `antic-dev-insights` | Error logs and alerts |

A **live** set (`rg-antic-live` and so on) comes later, once development is running. It's created by the same script with `-Env live`.

### 4c. Expected cost (rough, development set)

| Item | About per month |
|---|---|
| PostgreSQL Burstable B1ms + 32 GB | £12–£18 |
| Function App (consumption) | £0–£2 at this volume |
| Static Web App (Free) | £0 |
| Storage, Key Vault, logs | £1–£3 |
| **Total** | **roughly £15–£25** |

The database can be **stopped** when it isn't being used for a while (up to 7 days at a time), which saves most of its cost. Prices change, so the budget alert from 3b is the real check.

### 4d. Microsoft sign-in: the app registration (B2, at stage 2, free)

Created early by its own script (`tools/azure/setup-signin.ps1`, using `az ad app create`), so the settings are written down. At first it has only the `localhost` address; the cloud addresses are added at the trial deploy. Here's what it is, so you know what you're agreeing to:

| Setting | Value | Why |
|---|---|---|
| Name | `Antic (dev)`; later `Antic` | What users see on Microsoft's "Antic wants to sign you in" page |
| Who can sign in | **Accounts in any organisational directory (multitenant)** | Each business (Tache and later others) signs in with its own Microsoft 365 work accounts. Personal Microsoft accounts are left out |
| Redirect addresses | `http://localhost:8321` (development) and the dev Static Web App's address | Where Microsoft sends the user back after sign-in. The live domain is added when it's bought |
| Permissions | `openid`, `profile`, `email`, `offline_access`, `User.Read` | Only "who is this person"; Antic doesn't read anyone's mail or files |
| Client secret | **none for the web screens** | Browser sign-in uses PKCE, which needs no secret. The API checks Microsoft's signed token |

**The first time someone from a business signs in:** Microsoft asks them, or their Microsoft 365 admin, to agree to these basic permissions. Many businesses only allow admins to agree. The manual's "For Microsoft 365 administrators" section will cover this, as it does for the add-in now.

**The Excel add-in's single sign-on** needs an extra setting ("Expose an API" with `api://<domain>/<app id>`). That waits for the domain (B3).

---

## Part 5. Check it worked

Claude runs a check script that confirms:
- each resource exists in UK South;
- the database accepts a connection only from the API and from this PC's address;
- the budget is set;
- the app registration has the settings above.

The result goes in the checklist's Progress section.

## What to send Claude after Parts 1 to 3

1. Which option you chose in Part 1 (A or B).
2. The **Tenant ID** and the **Subscription ID**.
3. Your OK to install the Azure CLI on this PC.

Never send passwords, card details or sign-in codes. Nothing in this set-up needs them in the chat.
