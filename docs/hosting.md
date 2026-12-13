# Hosting Antic (05/12/2026)

Item 5 of the plan in CLAUDE.md: Antic for a few known businesses. Each business's Microsoft 365 admin deploys the add-in from a hosted manifest, and each business keeps its workbook on its own OneDrive or SharePoint.

## User's decisions (05/12/2026)
- **Address:** Antic will move to its own domain. Until the domain is bought and set up, the live site stays at its current address.
- **Two sites:** a **live** site that the businesses use, and a **test** site that only your own Excel installs. You try each change on the test site first.
- **Publisher:** Excel shows "Antic" as the publisher. Support is the user manual on the site.

## The two sites
The settings are in `tools/hosting.json`.

| | Live | Test |
|---|---|---|
| Address | https://tonyleary1967.github.io/tacheter, then your domain | https://tonyleary1967.github.io/antic-test |
| GitHub repository | `tacheter`, then `antic` | `antic-test` |
| Add-in name in Excel | Antic | Antic (test) |
| Add-in ID | 80e166db-… (the one Tache already has) | 99b3b095-… (its own, so both can be installed together) |
| On this PC | `TacheterCatalog\manifest.xml` | `TacheterCatalog\manifest-test.xml` |

The test panel shows a red **TEST** badge in its title bar, and "(test site)" after the version on the home screen.

## Publishing a change
0. If the change deals with feedback that users noted with the 💬 button, add each reference to `addin/src/fixes.json`, for example `{ "ref": "FB-7K3Q2M", "status": "Done", "version": "2026-12-06" }`. When a workbook opens the new version, those items are marked Done there. Older lines can stay.
1. Run `& tools\build-publish.ps1 -Channel test`.
2. Upload everything inside `publish\test\site` to the `antic-test` repository (Add file → Upload files → commit).
3. In Excel, open a **copy** of a workbook (the test add-in writes into whatever workbook it's opened in) and use **Antic (test)**. Check the change.
4. When it's right, run `& tools\build-publish.ps1 -Channel live` and upload everything inside `publish\live\site` to the live repository. The businesses' panels pick it up the next time they open (the version check reloads them).

Each site's folder also contains `manifest.xml`, so an admin can deploy from `<address>/manifest.xml`. A domain site also contains a `CNAME` file. Always upload it: without it, GitHub drops the domain.

## One-off: the test site
1. **Create the repository:** on GitHub, create a public repository called `antic-test`.
2. **Upload the site:** upload `publish\test\site` (after step 1 of "Publishing a change") and commit.
3. **Turn on Pages:** in the repository, go to Settings → Pages → Build and deployment. Choose "Deploy from a branch", branch `main`, folder `/ (root)`, and save. After a minute it's at https://tonyleary1967.github.io/antic-test/.
4. **Install it in Excel on this PC:** the shared-folder catalog already holds `manifest-test.xml`. Restart Excel, then go to Home → Add-ins → More Add-ins → Shared Folder → **Antic (test)**.

## Moving to the domain
1. **Buy the domain:** for example antic.co.uk or antic.app, from any registrar. Antic will live at a sub-address such as **app.antic.co.uk**, which leaves the bare domain free for a website later and needs only one DNS record.
2. **Verify it with GitHub:** your GitHub profile → Settings → Pages → Add a domain. GitHub asks for a TXT record at the registrar. This stops anyone else's GitHub site using your domain.
3. **Add the DNS record:** at the registrar, add a **CNAME** record named `app`, pointing to `tonyleary1967.github.io`.
4. **Create the live repository:** create a public repository called `antic`. Turn on Pages as for the test site. Under Settings → Pages → Custom domain, enter `app.<your domain>` and save. When the check passes, tick **Enforce HTTPS** (the certificate can take up to an hour).
5. **Update the settings:** in `tools/hosting.json`, set live `baseUrl` to `https://app.<your domain>`, `domain` to `app.<your domain>` and `repo` to `antic`.
6. **Publish:** run `& tools\build-publish.ps1 -Channel live` and upload `publish\live\site` (with its `CNAME`) to `antic`.
7. **Move Tache's installs:**
   - **This PC:** already updated, through the catalog. Restart Excel. If it still loads the old address, clear the `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef` cache.
   - **The Mac:** copy `publish\live\manifest.xml` into the `wef` folder again.
   - **An admin deployment:** if Tache's admin deployed it, they update the app in Integrated apps with the new address.
8. **Retire the old site:** after a few weeks, when nothing uses the old address, replace the old `tacheter` site with a short notice that Antic has moved.

Changing the address later means every business's admin has to redeploy. Settle the domain before adding businesses.

## Adding a business
1. **Send their admin the guide:** the manual's "For Microsoft 365 administrators" section, and the address `https://<live address>/manifest.xml`. The published manual already shows the live address.
2. **They deploy it:** to themselves first, then to their people.
3. **They create the workbook:** a new workbook in their OneDrive or SharePoint, then open Antic in it. It offers set-up, and the first person becomes its System admin.
4. **Nothing to do on your side:** each business's data is only in its own workbook. There's no server or account to create for them.

## What's public
- **Public:** the code on GitHub and the manual.
- **Never uploaded:**
  - business data
  - the sample data (`addin/dev`), which `build-publish.ps1` refuses to include
  - employee names
- **Template:** `template.js` holds only the empty workbook structure.
- **Outside calls:** the panel calls only its own site and Microsoft's Office library.
