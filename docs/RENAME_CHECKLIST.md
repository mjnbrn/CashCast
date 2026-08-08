# TheoryCashing Rename Checklist

This checklist tracks the product rename from CashCast to TheoryCashing. It intentionally separates local, reviewable repository work from workbook integration and public cutover actions.

## Local source and documentation

- [x] Preserve compatibility-sensitive sheet, table, and public macro identifiers.
- [x] Add a centralized `PRODUCT_NAME` constant to the exported VBA source.
- [x] Update user-facing VBA branding.
- [x] Rebrand `README.md`.
- [x] Rebrand `docs/TECHNICAL_GUIDE.md`.
- [x] Add `docs/USER_GUIDE.md`.
- [x] Generate and visually verify `TheoryCashing_User_Guide.pdf`.
- [x] Draft v1.1.0 release notes.
- [x] Replace `CashCast.xlsm` with the tested `TheoryCashing.xlsm` release candidate.
- [x] Recapture `images/budget-summary.png` from the renamed workbook.
- [x] Recapture `images/forecast.png` from a newly generated renamed forecast.
- [x] Confirm no unintended CashCast references remain in text, filenames, PDF text, screenshots, or workbook content.

## Workbook integration

- [x] Back up the current development workbook.
- [x] Import the revised `src/Module1.bas` into the VBA project.
- [x] Save the development copy as `TheoryCashing-Dev.xlsm`.
- [x] Run `ReinstallAllButtons`.
- [x] Confirm Budget Summary, Income Setup, and Obligations show TheoryCashing branding.
- [x] Generate fresh annual forecasts and confirm their titles show TheoryCashing.
- [x] Verify manual starting balance behavior.
- [x] Verify prior-year ending-balance roll-forward.
- [x] Verify current-year reconciliation checkpoint behavior.
- [x] Verify duplicate-year replace and alternate-version behavior.
- [x] Verify supported income and obligation schedules.
- [x] Verify the `X` marker and low-balance metrics.
- [x] Save, close, reopen, and retest the workbook.
- [x] Produce the clean `TheoryCashing.xlsm` release candidate.
- [x] Perform a read-only live-workbook brand and architecture audit.

## Website staging

- [x] Build the minimal TheoryCashing landing page.
- [x] Add product description, security notice, disclaimer, source link, and download link.
- [x] Configure `theorycashing.com` as the canonical hostname.
- [x] Redirect `www.theorycashing.com` to the canonical hostname.
- [x] Verify HTTPS.
- [x] Test mobile and desktop layouts.

## GitHub and release cutover

- [x] Review the final branch diff.
- [x] Commit and push only after explicit authorization.
- [x] Merge the rename branch into `main`.
- [x] Rename the GitHub repository from `CashCast` to `TheoryCashing`.
- [x] Update the local `origin` remote.
- [ ] Check repository description, topics, social preview, and issue links.
- [x] Fix any absolute URLs that cannot use relative paths.
- [ ] Do not reuse the old `CashCast` repository name after the rename.
- [ ] Tag `v1.1.0`.
- [ ] Publish `TheoryCashing.xlsm` and `TheoryCashing_User_Guide.pdf`.
- [ ] Download the public release artifacts and test them independently.
- [ ] Verify the public site, release page, issue link, source link, and download path.

## Intentional historical references

The following wording is expected and should not be treated as a failed rename:

> TheoryCashing was formerly known as CashCast.

The historical CashCast v1.0.0 release and its original assets should remain unchanged unless a security issue requires otherwise.
