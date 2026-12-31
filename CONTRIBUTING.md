# Contributing to Opendeck

Thanks for looking. Opendeck is a free, MIT-licensed project, and the most useful thing you can do is open a real file that it gets wrong.

## Report a file that looks wrong

1. Open [Report a problem](https://github.com/go3-14/opendeck/issues/new?template=bug.yml). In the extension, **More → Report a problem** opens the same form with the version filled in.
2. Never attach a private document. Make a small example instead: a new deck or document with only the part that breaks, or the same layout with made-up text.
3. Say what you expected, what you saw, which browser you used, and which tool made the file (PowerPoint, LibreOffice, Google Slides, Word and so on). Other tools often write files that differ.
4. Search the open issues first. The [FAQ](https://opendeck.gopi.is-a.dev/#faq) answers the common questions about downloads, local files and unsupported content.

Ideas for new features go in the [feature form](https://github.com/go3-14/opendeck/issues/new?template=feature.yml). Describe the problem first, then the idea.

## Set up

You need Node 20 or newer and Chrome or Edge.

```bash
git clone https://github.com/go3-14/opendeck.git
cd opendeck
npm ci              # package-lock.json is tracked; use npm ci, not npm install
npm run dev         # the viewer, without the service worker
npm run build       # type-check and build the extension into dist/
```

To try the extension, load the `dist/` folder (not the project root) unpacked in `chrome://extensions`. The download take-over, the link menu and the permission prompt only work there, not in `npm run dev`.

## Run the tests

The tests drive a real browser against `dist/`, so run `npm run build` first. If Chrome is not in a standard place, set `CHROME_PATH`.

```bash
npm run build
npm test                          # the generated fixture deck and every check
npm test -- --only=charts         # one area: a file name in tests/checks/, without .mjs
npm test -- --only=word-save      # the Word save checks
npm run typecheck                 # TypeScript only
```

Add a new file in `tests/checks/` for a new area. The visual test (`npm run test:visual`) compares pixels with the references for Linux, and font differences on another system are not regressions. See [README.md](README.md#testing) for the other suites.

## Where things live

[CLAUDE.md](CLAUDE.md) has the commands and the architecture in detail; [README.md](README.md) has the supported content. The short version:

- A new preset shape: `buildPath` in `src/renderer/render-canvas.js`.
- A new kind of slide content: parse it in `src/renderer/parse-slide.js`, draw it in `drawShapeDispatch`.
- A chart type: `src/renderer/parse-chart.js` and `src/renderer/render-chart.js`.
- The Word screen and saving: `src/word/`.
- The service worker (downloads, right-click, PDF links): `public/background.js`.
- The website: `site/`. The web app is the viewer built again from `site/app/` and `src/`.

If you add a file type, change all of these together: `public/background.js`, `src/lib/files.ts` and the `file_handlers` in `site/app/public/manifest.webmanifest`. If you add or change a setting, change `public/background.js` and `src/lib/permissions.ts`.

After a change to `site/` or to anything in `src/`, run `npm run site:build` and commit the output in `docs/`, which GitHub Pages serves.

## Send a change

- Keep one topic per pull request, and keep each commit small.
- Use conventional commit messages with a scope, as in the history: `feat(word): ...`, `fix(web): ...`, `test(word): ...`, `docs: ...`.
- Before you open the pull request, run `npm run typecheck` and `npm test`. Say in the description what you checked and how.
- New browser permissions, host access or data that leaves the device need a discussion first. Each one changes [PRIVACY.md](PRIVACY.md), the store listings and the website.

## Out of scope, for now

- Accounts, sign-in, cloud storage and anything that uploads files.
- Analytics, tracking and ads.
- Converting files on a server.
- Excel spreadsheets.

If you are unsure whether something fits, open a feature issue before you write code.
