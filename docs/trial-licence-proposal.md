# Trial period and licence codes: proposal

Status: proposed 15/12/2026. The user chose the recommended answers (read-only, 7 days' grace, a built-in starting trial until 31/01/2027, the kill switch; presets 30/60/90 days). Built and tested on 15/12/2026 (tests/licencetest.js, 30 examples, and the browser with ?licence). Published live (version 2026-12-15 07:36) and confirmed in Excel by the user on 2026-12-15. The signing key was made on 15/12/2026; the first code, L0001 (Developer, our own testing), is in docs/licences.md.

## What we want

We want to give Tache (and later other businesses) a working version that stops after a set number of days, so that no copies stay in use that we don't know about. Renewing should be easy for us and for them.

## Where control is possible

- **The panel.** The Antic panel is always loaded from our site (GitHub Pages now, Azure later). Every workbook, wherever it's copied, depends on it for entry, import, Build model and Analysis. That makes the panel the natural place to check a licence.
- **The workbook.** Its tables, formulas and report sheets work in plain Excel without the panel. That's the customer's data, and we shouldn't lock it.
- **Limits.** A check that runs in the browser is a guard-rail, not copy protection. A determined person with technical skill could copy our site's files and remove the check. The written licence agreement (terms of use, who owns the code) is what really protects Antic. The check makes the agreement easy to keep and hard to forget.

## Recommendation

### 1. A signed licence code, stored in the workbook

- A licence code is a short block of text that says:
  - who it's for (business name, for example "Tache");
  - its kind (Trial or Full);
  - its start and end dates;
  - a licence ID.
- We sign it with a private key that only we hold, using ECDSA P-256.
- The panel checks the signature with the matching public key, which is built into the panel. Browsers in Excel on Windows and Mac and Excel on the web can all check this through Web Crypto. Nobody can change the dates or the name without the signature failing.
- **Days:** when we make a code we choose a number of days, for example 30, 60 or 90, and the code holds the end date that results. A fixed end date is safer than "N days from first use", because the panel can't prove when first use was.
- **Where it's kept:** a hidden *Licence* table in the workbook, entered once by an administrator. Everyone who opens that workbook is covered, and nobody has to type it on each PC.
- **The panel shows:**
  - the licence holder and the days left (Administration → Licence);
  - a notice on the home screen in the last 14 days;
  - the holder's name on printed and PowerPoint output ("Licensed to Tache"), so a copy that is passed on shows whose it is.

### 2. What happens at the end date

Recommended:

1. **Grace period** of 7 days after the end date. Everything works, with a red notice on every screen.
2. **After that, read-only:**
   - Sign-in, viewing every screen, Analysis, Dashboards, printing and the report sheets already built all keep working.
   - Saving, Import and Build model stop, each with a message: "The licence ended on dd/mm/yyyy. Enter a new licence code (Administration → Licence)."
   - Their data is never locked or deleted.
3. **Renewing** is pasting a new code. It works at once and needs no upload from us.

### 3. Making codes

- `tools/licence/make-licence.js` runs on this PC. For example:
  ```powershell
  node tools\licence\make-licence.js --name "Tache" --kind Trial --days 60
  ```
  It prints the code to send.
- The private key is created once and kept in `%USERPROFILE%\.antic\licence-private.pem`. It never goes in the repository, the site or the chat. If it's lost, existing codes keep working but no new ones can be made, and the panel needs a new public key, so it should be backed up somewhere safe.
- Each code we issue is listed in `docs/licences.md`: ID, holder, kind, dates and who it was sent to. The list holds no keys.

### 4. A kill switch on the site

- The site gets `src/licences.json`, which lists the licence IDs we have withdrawn. It's IDs only, with no names.
- The panel already checks `version.json` when it opens, and it would check this file the same way.
- A withdrawn code behaves like an expired one, with no grace period. This lets us end a licence early, for example a code that leaked, without waiting for its end date.

### 5. A wrong PC clock

When the site can be reached, the panel takes "today" from the site's reply (its Date header), not from the PC clock. So winding the PC clock back doesn't extend a trial. If the site can't be reached, the panel can't load anyway, because it comes from the site.

### 6. Our own use and testing

- `?demo`, `?blank` and the sample data in the browser don't need a code.
- The test site (channel test) accepts a "Developer" code that we make for ourselves.
- Online on this PC needs no code. The online version will hold the licence on the business's record in the database (tenants), checked by the API, and the same codes and rules carry over.

### 7. Existing workbooks

When this goes live, Tache's workbook has no code yet. Two choices:
- (a) The first upload includes a **starting trial built into the panel** (for example until 31/01/2027) for any workbook with no code. This gives time to send codes.
- (b) Send Tache a code before uploading, and the panel asks for it straight away.

Recommended: (a), with a clear notice "No licence entered: trial until 31/01/2027".

## Choices for the user

1. At the end: **read-only** (recommended) or fully locked (the panel shows only the licence screen)?
2. Grace period: **7 days** (recommended), 14, or none?
3. Code lengths you expect to use: **30 / 60 / 90 days** as presets, plus any number?
4. Existing workbooks: **(a) a built-in starting trial** (recommended) or (b) a code before uploading?
5. The kill switch list on the site: **yes** (recommended) or not now?

## Build steps (once agreed)

1. `make-licence.js` with key creation, plus the check in the panel (`js/licence.js`) and Node tests: good, expired, in grace, tampered, withdrawn, wrong clock.
2. Administration → Licence (enter the code, show the holder and days left), the home-screen notice, and read-only enforcement through `T.guardStore` (the same place as role permissions), plus Import and Build model.
3. "Licensed to" on output, `licences.json`, the manual (Administration → Licence), and publish.
