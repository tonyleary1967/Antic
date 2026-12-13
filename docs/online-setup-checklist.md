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

## Order of work: offline first (decided 13/12/2026)

The online version is built and tested on this PC first, and goes to Azure only when it's ready, with one trial deploy part-way through.

| Stage | What happens | Costs money? |
|---|---|---|
| 1. Local build | PostgreSQL on this PC, the database tables, the API (plain Node), the web screens on the local API, Build model as a job, the Excel formulas moved into code, parity tests against Excel. **Demo data only**, never Tache's real data. A "pretend to be user X" sign-in that only works on this PC. | No |
| 2. Real Microsoft sign-in, early | A free Azure account gives the directory; the app registration (free) lets the local screens sign in with real Microsoft accounts on `localhost`. | No |
| 3. Trial deploy, about halfway | The development resources are created by script, the build is deployed, and anything that only shows up in the cloud gets fixed (time limits on long jobs, secure database connections, settings and secrets, calls between the screens and the API). Then it's deleted or paused. | A few pounds |
| 4. Near completion | The development and live sets, the domain, Intuit production checks, the security review, then Tache's data, running alongside the workbook until the figures match. | Yes (see `docs/azure-setup-guide.md` §4c) |

## B. Accounts (in the order they're needed)

| # | Item | Who | Needed by | Notes |
|---|---|---|---|---|
| B1 | Azure account (free to start) with two-step sign-in and a £50 budget alert | You | Stage 2 | Parts 1–3 of `docs/azure-setup-guide.md`. Creating the account costs nothing; nothing that charges is created until stage 3. |
| B2 | Microsoft Entra app registration for sign-in | Claude, after your sign-in | Stage 2 | Free. Redirect `http://localhost:8321` first; cloud addresses added at stage 3. |
| B4 | Intuit Developer account, an app, and a **UK sandbox company** | You | When the QuickBooks connector is built (stage 1 or 2) | Free. The sandbox can call back to `localhost`. |
| B3 | Buy the domain (e.g. antic.co.uk or similar) | You | Stage 4 (earlier is fine) | Needed for Intuit's production checks, the add-in's single sign-on and a stable address. |
| B5 | Store the keys | You | Stage 3 | In Azure Key Vault; on this PC, in a local settings file that git ignores. Never in the chat or the repository. |

## C. Tools on this PC (Claude installs each one after asking)

| # | Tool | Needed by | Why |
|---|---|---|---|
| C1 | Git for Windows | Done | Version control. |
| C2 | PostgreSQL 16 | **Stage 1: first** | The database on this PC. Runs as a Windows service; only reachable from this PC. |
| C3 | Azure CLI | Stage 2 | Creating the app registration and, later, the resources by script. |
| — | Node.js | Done | Already installed (`C:\Program Files\nodejs`). |

## D. Decisions

| # | Decision | Recommended / decided |
|---|---|---|
| D1 | Excel add-in work during the build | **Decided 12/12/2026:** fixes, plus features Tache needs now, continue. New logic goes in the shared JavaScript, not new Excel formula columns; "nice to have" features wait for the online version. |
| D2 | API and database | A plain Node API that runs the same on this PC and in Azure; PostgreSQL. The Azure host (Functions, App Service or Container Apps) is chosen at the trial deploy, when the time Build model takes is known. |
| D3 | The QuickBooks connector | Part of the online API, not a stand-alone broker |
| D4 | Excel's role after the move | Optional: an "online mode" add-in plus "Send to Excel" for reports, with no two-way sync |
| D5 | Running both in parallel for Tache | Until the online figures match the workbook's on Tache's real data |
| D6 | Offline first | **Decided 13/12/2026:** build locally; real Microsoft sign-in early; a trial deploy about halfway; deploy for real near completion |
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
- [x] C2 PostgreSQL 16.16 on this PC (13/12/2026): service `postgresql-x64-16`, port 5432, database `antic_dev`, schema `app`, login `antic_app` (no superuser, can't bypass row-level security). Passwords in `%USERPROFILE%\.antic\postgres-dev.env` (outside the repository and OneDrive). `listen_addresses = 'localhost'` is set and takes effect at the next service or PC restart (the restart prompt was cancelled); the firewall blocks other machines meanwhile.
- [ ] B1 Azure account, two-step sign-in, budget alert (stage 2)
- [ ] C3 Azure CLI (stage 2)
- [ ] B2 Entra app registration, real sign-in on localhost (stage 2)
- [ ] B4 Intuit Developer app and UK sandbox company
- [ ] Stage 3 trial deploy
- [ ] B3 Domain
- [x] D1 and D6 decided; D2–D5 recommended
