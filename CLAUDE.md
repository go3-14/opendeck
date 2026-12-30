# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

Opendeck is a browser extension (Manifest V3, Chrome/Edge/Firefox) that views PowerPoint and PDF files, and reads, edits and saves Word files (`.docx`, `.docm`, `.dotx`, `.dotm`), entirely on the user's device: no server, no upload, no tracking. README.md has the detailed architecture, rendering pipeline and supported-content tables.

## Commands

```bash
npm ci               # package-lock.json is tracked
npm run dev          # Vite dev server for the viewer page (no service worker)
npm run build        # copy pdf.js assets, type-check, bundle into dist/
npm run typecheck
npm run site         # dev server for the marketing site
npm run site:app     # dev server for the web app (the viewer as an installable PWA)
npm run site:build   # site/ -> docs/, and site/app/ + src/ -> docs/app/
npm run package           # release/opendeck-<version>.zip
npm run package:firefox   # same code, manifest rewritten for Firefox/Zen
```

There is no linter and no unit-test framework. The tests are Node scripts that drive a real browser against `dist/`, so run `npm run build` first (they test the last build, not the source).

```bash
npm test                        # tests/smoke.mjs: end-to-end checks on a generated deck
npm test -- path/to/decks       # also open every .pptx/.ppsx in a folder, or single files
npm test -- --only=pdf,text     # only these files from tests/checks/
node tests/word/make-samples.mjs <folder>   # the Word sample documents (tests/word/) for the word-* checks
npm run test:visual             # pixel comparison with tests/baseline/<platform>/
npm run test:visual -- --update # accept the current rendering as the new reference
npm run test:extension          # loads dist/ unpacked; checks downloads, PDF links, settings, partial access
npm run test:webapp             # checks docs/app/ (run npm run site:build first)
npm run bench                   # load-time benchmark
```

- `tests/smoke.mjs` runs every file in `tests/checks/` (one per area; shared helpers in `tests/harness.mjs`). The smallest unit is one file; add a new file for a new area.
- The scripts look for Google Chrome in standard locations. Otherwise set `CHROME_PATH` (e.g. `CHROME_PATH=/usr/bin/chromium npm test`). `test:extension` needs Edge or Chromium, because branded Chrome cannot load unpacked extensions; it prints SKIP and exits 0 if it has neither.
- Visual baselines depend on installed fonts. The Linux set is compared in CI on Ubuntu, so differences on another distribution are not necessarily regressions.
- To try the extension by hand, load `dist/` (not the repo root) unpacked. The download take-over, link menu and permission prompt do not exist in `npm run dev`. The link menu and the permission prompt cannot be clicked from a test; `store/RELEASING.md` has the manual checklist.

CI (`.github/workflows/ci.yml`) runs build, smoke, visual, the extension test, site build, the web app test and both packaging commands.

## Architecture

Three parts that share no code, and the Word screen (the web app in `site/app/` is the viewer and renderer again, without the service worker):

1. **Service worker** (`public/background.js`, copied to `dist/` unbundled). Catches presentation/PDF downloads and right-clicked links, stores the bytes in IndexedDB under a random key, and opens `viewer.html?mode=intercepted&handoff=<key>`. Separately, a `declarativeNetRequest` rule redirects `.pdf` URLs to `viewer.html?mode=url&src=…`, where the viewer fetches the file itself. Each has its own setting in `chrome.storage.local` (`openDownloads`, `openPdfLinks`; PDF links are off by default) and needs the optional host permission, which may cover only some sites, so access is checked per address. The browser's download of a web address is never cancelled; only the copy made from a `file://` address is. Firefox containers: an extension fetch sends the default cookies, so container downloads are left to the browser.
2. **Viewer app** (`src/`, React 19 + Tailwind 4 + shadcn on Base UI). State lives in hooks in `src/hooks/`, one per area; `App.tsx` only connects them, and per-document state is in `components/viewer/DocumentView`, keyed by document. `@/` maps to `src/`.
3. **Renderer** (`src/renderer/`, plain JS, not type-checked, no React). `unzip.js` → `parse-theme.js` → `parse-slide.js`/`parse-chart.js` → slide model in points → `render-canvas.js`/`render-chart.js`. `src/lib/pptx.ts` glues the stages together.
4. **Word screen** (`src/word/`, React, not used by the renderer). Loaded on demand (`lazy` in `App.tsx`). Only `src/word/editor.tsx` and `src/word/print.ts` import the editor library, and only its open packages (`@docx-editor.dev/react`, `core`, `fonts`, `i18n`): never `pro`, `editor-api`, `docx-to-pdf` or `telemetry`, which need a paid licence. `save.ts` checks the bytes before any write; `useRecovery.ts` and `src/lib/recovery.ts` keep unsaved changes on the device.

Things that span files:

- **PDF pages masquerade as slides.** `lib/pdf.ts` returns `PdfPage` objects cast to `Slide[]`, with `kind: 'pdf'` and empty `shapes`, so the list, zoom, search, slideshow and print work unchanged. Code that reads slide contents must handle both (`isPdfPage`). pdf.js is imported on demand and must stay out of the main bundle's eager path.
- **Rendering is atomic.** `renderSlide` preloads images, draws off-screen, then commits once; an aborted render never touches the canvas. Finished slides are cached by object identity, scale, DPR, build step and inversion, so anything new that changes the output must be added to `cacheKey`.
- **Dark mode** is a Proxy on the 2D context (`dark.js`) that inverts colours as they are set, so draw code needs no dark variants. PDF pages use a canvas filter instead (`render-pdf.js`). Print, copy and export are never inverted.
- **Selectable text** is an invisible DOM layer over the canvas: PowerPoint slides report painted word boxes through `onText`, PDF pages use pdf.js's `TextLayer`.

Where to add things: preset shape → `buildPath` in `render-canvas.js`; new content type → parse in `parse-slide.js`, draw in `drawShapeDispatch`; chart type → `parse-chart.js` and `render-chart.js`; new package part → `unzip.js`, then pass it through `lib/pptx.ts`.

## Keep in sync

- Supported extensions: `public/background.js`, `src/lib/files.ts` and the `file_handlers` in `site/app/public/manifest.webmanifest`.
- Handoff database and store names: `public/background.js` and `src/lib/idb.ts`. Recovery database `opendeck-recovery`: `src/lib/recovery.ts`, PRIVACY.md and `site/pages/Privacy.tsx`.
- Setting keys (`openDownloads`, `openPdfLinks`, `openWordDownloads`): `public/background.js` and `src/lib/permissions.ts`. Word downloads are a separate setting and an update never turns it on.
- What the extension does with permissions and data is described in `PRIVACY.md`, `README.md`, `store/LISTING.md`, `store/RELEASING.md` and `site/pages/` (Home, HowItWorks and Privacy). The Word texts must match the facts in those files.
- Word samples and checks: `tests/word/` (sample generator, hostile files, helpers) and `tests/checks/word-*.mjs`. `scripts/make-screenshots.mjs` builds a Word screenshot from a generated sample.
- Version: `package.json` and `public/manifest.json`. See `store/RELEASING.md`.
- `docs/` is generated and committed (GitHub Pages serves it). After a change to `site/` or to anything in `src/` (the web app bundles the viewer), run `npm run site:build` and commit the output.
- `npm run licenses` after dependency changes; `npm run screenshots` (after a build) after UI changes.
- `public/pdfjs/` is generated by the build and ignored by git. `package-lock.json` is tracked; `yarn.lock` and `pnpm-lock.yaml` are ignored.
