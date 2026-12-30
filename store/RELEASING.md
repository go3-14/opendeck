# Releasing

How to publish a version to the Chrome Web Store and Microsoft Edge Add-ons. Listing text, permission justifications and reviewer instructions are in [LISTING.md](LISTING.md).

## One-time setup

1. **Chrome Web Store:** register a developer account at <https://chrome.google.com/webstore/devconsole> (one-time $5 fee, Google account). Turn on 2-step verification, which the store requires.
2. **Edge Add-ons:** register at <https://partner.microsoft.com/dashboard/microsoftedge> (free).
3. **GitHub:** turn on *Issues* for the repository (the listing's support link points there) and check that `PRIVACY.md` is readable at the privacy-policy URL.

## Before every release

1. Make sure the working tree is clean and on `master`.
2. Raise the version in **both** `public/manifest.json` and `package.json` (the store rejects a version it already has). Use `MAJOR.MINOR.PATCH`.
3. Run the checks:

   ```bash
   npm run build
   npm test                          # fixture deck, in real Chrome
   npm test -- path/to/your/decks    # optional: your own presentations
   ```

4. If dependencies changed, refresh the licence notice: `npm run licenses`.
5. If the UI changed, refresh the store images: `npm run build && npm run screenshots` (six screenshots, the last one of a Word document).
6. Build the upload file:

   ```bash
   npm run package                   # writes release/opendeck-<version>.zip
   ```

## Manual check in the real extension (about 10 minutes)

The automated test cannot cover browser features that only exist in an installed extension. Load `dist/` unpacked in a **fresh Chrome profile** and in **Edge**, then check:

- [ ] First install opens the Settings page; closing it leaves a working extension.
- [ ] Toolbar icon opens the viewer; choosing a file, dragging a file and the recent-files list all open it.
- [ ] Installing shows no warning about reading or changing data on websites (the redirect permission is `declarativeNetRequestWithHostAccess`).
- [ ] Without website access: downloading a `.pptx` saves normally and shows the "one more step" notification once; clicking it opens Settings. Wait a minute (the service worker stops when idle), download another: no second notification.
- [ ] Settings → checking **Open downloaded presentations and PDFs** shows Chrome's permission prompt; afterwards a downloaded `.pptx` opens in the viewer **and** completes in the downloads list.
- [ ] **Open PDF links in Opendeck** is off until checked, including after updating from the previous version; while off, a `.pdf` link opens in the browser's viewer.
- [ ] A download link that serves a web page instead of the file (for example a sign-in page at a `.pdf` address) completes as a normal download and opens no viewer tab.
- [ ] Right-click a `.pptx` link with access off: **Open in Opendeck** shows the permission prompt for that site; allowing it opens the file, refusing does nothing.
- [ ] In `chrome://extensions` → Details, set site access to one site: that site's files still open here, others are left to the browser, and Settings says only some sites are allowed.
- [ ] Unchecking both options removes the access again.
- [ ] A broken or blocked download (for example a link that needs a login you do not have) leaves the normal download in place and shows the notification.
- [ ] **Private window:** `chrome://extensions` → Details shows no "Allow in Incognito" switch. In a private window, downloading a `.pptx` or opening a `.pdf` address is handled by the browser alone: no viewer tab, no notification.
- [ ] Optional: with "Allow access to file URLs" enabled, opening a local `.pptx` works and normally leaves no copy in the Downloads folder (a copy that finished before the cancel stays).
- [ ] Slideshow: builds, transitions, speaker view, `Esc`; print preview shows one slide per page.
- [ ] Extension page on `chrome://extensions` shows the new icon and no errors in the service worker.

## Manual check for Word documents (2.0)

The automated Word checks (`tests/checks/word-*.mjs`) use a pretend disk, because the browser's save dialog cannot be clicked from a test. Check these by hand in Chrome and Edge, with a fresh profile, a `.docx` made in Word or LibreOffice and a copy you can afford to lose:

- [ ] **Save dialog:** open the file, choose **Edit**, type a word and press `Ctrl+S`. Chrome and Edge show a save dialog once; the header says *Saved*; the file on disk has the typed word.
- [ ] **Saving twice:** type again and press `Ctrl+S`. No dialog appears; the file on disk changes. **Save as…** asks for a new file.
- [ ] **File changed on disk:** open a file, change it in another program, then type and save. The "This file changed on disk" question appears. **Cancel** writes nothing; **Save a copy** writes a new file and keeps the old one; **Replace** writes over it, and only after that choice.
- [ ] **Firefox:** save downloads a copy with the same name each time, and the header says the save was a download.
- [ ] **Saved files in Microsoft Word and LibreOffice:** save a new document with text, a table, a picture, a link and a list, and open it in both programs. Save a template (`.dotx`) and a macro-enabled file (`.docm`) and open them. Text, table, picture, link and list are there; the macro file keeps its macros and Opendeck never runs them.
- [ ] **Recovery:** type in a document and wait 10 seconds. Kill the browser process (do not close it normally), start it again and open Opendeck: "Recover unsaved changes?" appears. **Recover** shows the typed text as unsaved; **Delete** removes the copy so it is not offered again.
- [ ] **Word downloads setting:** it is off after install and after updating from 1.5.0. With it off, a downloaded `.docx` is left to the browser. Turn on **Open downloaded Word files**: the site-access prompt appears; a downloaded `.docx` then opens in the viewer and also completes in the downloads list. The presentation setting is unchanged by it.
- [ ] **Right-click a link:** a link to a `.docx` file offers **Open in Opendeck** and opens the file. Word links are not redirected.
- [ ] **Web app from the file manager:** install the web app in Chrome or Edge, open a `.docx` with it from the file manager, edit and save: the browser asks for permission, then the change is written to that file.
- [ ] **Printing:** `Ctrl+P` (or **Print…**) prints every page, with the same page breaks as on screen.
- [ ] **Notice:** a document with a comment shows "Not shown here: comments" above the page; **Dismiss** removes it.

## Publish: Chrome Web Store

1. Open the developer dashboard, **Add new item** (or open the existing item and **Package → Upload new package**), and upload `release/opendeck-<version>.zip`.
2. **Store listing:** paste the description and summary from LISTING.md; set category Productivity and language English; upload `public/icons/icon128.png`, the six screenshots, the small tile and the marquee.
3. **Privacy:** paste the single purpose, each permission justification and the privacy-policy URL; answer "no remote code"; leave all data-collection boxes unchecked and accept the three certifications.
4. **Distribution:** public, all regions (or as you prefer).
5. **Test instructions:** paste the reviewer instructions from LISTING.md.
6. **Submit for review.** Reviews typically take a few days; extensions with host-permission requests can take longer. The optional-permission justification above is what reviewers read first.

## Publish: Microsoft Edge Add-ons

Same zip. Create a new extension in the Partner Center, upload the package, reuse the description, screenshots and justifications, and set the privacy-policy and support URLs. Edge reviews are usually quicker.

## After publishing

1. Tag the commit and attach the zip to a GitHub release:

   ```bash
   git tag v1.0.0
   git push origin v1.0.0
   ```

   Then create a release from that tag on GitHub and upload `release/opendeck-1.0.0.zip`.
2. Add the store links to the README.
3. Watch the issue tracker and the store's review feedback for the first week.

## Updating later

Bump the version, repeat the checks (including `npm run test:extension` with Edge or Chromium), run `npm run package`, then upload the new zip as a new package of the same item. Chrome updates installed copies automatically (usually within hours). If an update adds a permission, Chrome asks existing users to approve it, so avoid new permissions unless needed.

## Firefox and Zen

Firefox and Zen use the same code with a different manifest (event-page background script, add-on id, no Chrome-only keys). `npm run package:firefox` writes `release/opendeck-firefox-<version>.zip`.

1. Sign in at <https://addons.mozilla.org/developers/> (free Firefox account).
2. **Submit a New Add-on**, upload the Firefox zip, and pick how to distribute it:
   - **On this site** (public listing, reviewed in a few days). Zen users can install it from the listing.
   - **On your own** (unlisted). Mozilla signs it within minutes and gives you an `.xpi` to attach to the GitHub release. Firefox and Zen only install signed files.
3. When asked for source code, upload a zip of the repository (or link it) and point to the README's build steps (`npm install`, `npm run build`). The bundled React and JSZip code triggers the automatic "innerHTML" and "Function constructor" warnings; that is expected.
4. Listing text, screenshots and privacy policy URL are the same as for Chrome. Data collection is declared as "none" in the manifest.
5. Test before submitting: in Firefox open `about:debugging`, choose This Firefox, **Load Temporary Add-on**, and select the unzipped `manifest.json`. Run the manual checks above. Downloads interception, private windows and the permission prompt behave slightly differently in Firefox, so check them there.

Requires Firefox 140 or newer.

## Website

The site in `docs/` is built from `site/` and served by GitHub Pages (Settings → Pages → Deploy from branch → `master` → `/docs`). It has three pages: home (`site/pages/Home.tsx`, with a live demo in `site/demo/` that runs the real renderer), How it works and Privacy. It shows no version numbers or release notes; those live on the GitHub Releases page. Support requests go to GitHub Issues through the forms in `.github/ISSUE_TEMPLATE/`.

The Firefox and Edge listings are linked from `site/links.ts`. Once the Chrome listing is live, add its link there and replace Chrome's load-by-hand steps in the Install section of `site/pages/Home.tsx` (and the hero button), then put the site URL in the store's homepage field.

### Editing the site

The site is a small React app in `site/` that reuses the extension's design tokens and shadcn components; its accent colour is set in `site/site.css`. Edit it there, then run `npm run site:build` and commit the regenerated `docs/` folder (`npm run site` starts a dev server). `site/public/CNAME` holds the custom domain; the build copies it into `docs/`.
