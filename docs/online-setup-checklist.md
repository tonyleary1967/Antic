# Antic online: set-up checklist (2026-12-12)

What has to be in place before building the online version (see the plan doc "Antic online: plan for a full web solution" and `docs/quickbooks-connection-proposal.md`).

**Who does each item:**
- **You:** accounts, payments, passwords and approvals. Claude can't create accounts, enter payment details or type secrets.
- **Claude:** everything else.

## A. Version control (first)

| # | Item | Who | Notes |
|---|---|---|---|
| A1 | Install Git for Windows | Claude, with your OK | `winget install Git.Git`. |
| A2 | Create the local repository and first commit | Claude | `.gitignore` keeps out workbooks, `addin/dev` (real names), demo media, `publish`, `backups`, PDFs, the client's .docx files and any secrets. |
| A3 | Choose the name and email on commits | You | Recommended: your GitHub "noreply" address (Settings → Emails → Keep my email address private), so your real email isn't in the history. |
| A4 | Create a GitHub account (or use the existing `tonyleary1967`) and a **private** repository, e.g. `antic` | You | Don't add a README or licence; the repository should start empty. |
| A5 | Connect and push | Claude sets it up, you sign in | Git Credential Manager (installed with Git) opens a GitHub sign-in in the browser the first time. |
| A6 | Turn on two-factor sign-in for GitHub | You | Essential once the repository holds the service's code. |

**Note on OneDrive:** the project sits in OneDrive. Git usually works there, but OneDrive can sync the `.git` folder mid-change. GitHub becomes the real backup. If sync conflicts appear, move the working copy to `C:\Dev\antic`. Claude can do that move later.

## B. Hosting accounts

| # | Item | Who | Notes |
|---|---|---|---|
| B1 | Azure account and subscription (pay-as-you-go), region **UK South** | You | Set a **budget alert** (e.g. £50 a month) in Cost Management on day one. |
| B1–B2 guide | Step by step: `docs/azure-setup-guide.md` | You and Claude | You do Parts 1–3, Claude does Parts 4–5. |
| B2 | A Microsoft Entra app registration for sign-in | Claude, by script after your `az login` | Uses your Microsoft 365 tenant (or a new one) as the "home" for Antic. Each business signs in with its own Microsoft 365 account. |
| B3 | Buy the domain (e.g. antic.co.uk or a similar name) | You | Needed for Intuit's production checks and a stable address. The live add-in keeps its current address until it moves. |
| B4 | Intuit Developer account and an app (QuickBooks Online Accounting scope), plus a **UK sandbox company** | You | Free. Development keys work with sandbox companies only. |
| B5 | Store the keys | You | Claude says where each one goes (Azure Key Vault or app settings). Keys are never typed into chat or put in the repository. |

## C. Tools on this PC (Claude installs each one after asking)

| # | Tool | Why |
|---|---|---|
| C1 | Git for Windows | Version control (A1). |
| C2 | PostgreSQL 16 (local, for testing) | The database during development. Alternatively Docker Desktop with a Postgres container. |
| C3 | Azure CLI | Deploying from scripts, and setting up resources reproducibly. |
| C4 | Azure Functions Core Tools | Running the API locally. |
| — | Node.js | Already installed (`C:\Program Files\nodejs`). |

## D. Decisions to make before building

| # | Decision | Recommended |
|---|---|---|
| D1 | Excel add-in work during the build | **Decided 12/12/2026:** fixes, plus features Tache needs now, continue. New logic goes in the shared JavaScript, not new Excel formula columns; "nice to have" features wait for the online version. |
| D2 | API platform | Azure Functions (Node) + Azure Database for PostgreSQL Flexible Server (small Burstable tier to start) |
| D3 | The QuickBooks connector | Part of the online API, not a stand-alone broker |
| D4 | Excel's role after the move | Optional: an "online mode" add-in plus "Send to Excel" for reports, with no two-way sync |
| D5 | Running both in parallel for Tache | Until the online figures match the workbook's on Tache's real data |

## E. Outside help (before real customer data)

| # | Item | Who |
|---|---|---|
| E1 | An independent security review or penetration test | Paid specialist |
| E2 | A privacy policy, licence terms and data processing agreement | Claude drafts, solicitor checks |
| E3 | Who runs the service (alerts, backups, restore tests) | You choose; Claude writes the runbook and sets up alerts |

## Progress

- [x] A1 Git installed (2.56.1, 12/12/2026)
- [x] A2 Local repository and first commit (branch `main`; commits use a placeholder name until A3, then they're re-signed before the first push). The worked-example tests moved from the session scratchpad into `tests/` (`node tests/run-all.js`, 15 sets).
- [x] A3 Commit name and email: `tonyleary1967 <tonyleary1967@users.noreply.github.com>` (13/12/2026)
- [x] A4 GitHub private repository: https://github.com/tonyleary1967/Antic
- [x] A5 First push (13/12/2026)
- [ ] A6 GitHub two-factor on
- [ ] B1 Azure subscription and budget alert
- [ ] B2 Entra app registration
- [ ] B3 Domain
- [ ] B4 Intuit Developer app and UK sandbox company
- [ ] C2–C4 Development tools
- [ ] D1–D5 Decisions confirmed
