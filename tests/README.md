# Renderer test deck

`make-fixtures.mjs` generates an 8-slide deck that exercises the renderer's inheritance and drawing features. `npm test` checks most of the table below automatically (pixels in `checks/renderer.mjs`, builds in `checks/slideshow.mjs`); the list is also the manual checklist.

`node tests/make-fixtures.mjs <out.pptx> --cjk` writes a separate one-slide deck with the same theme and master: Japanese and Chinese paragraphs without spaces that must wrap inside their boxes (no line may start with closing punctuation), and a Latin word wider than its box. It is kept out of the 8-slide deck so the checks that count slides stay valid. `visual.mjs` compares it as `cjk-01`; the Linux reference was made with `fonts-noto-cjk` installed, as in CI.

## Layout of the checks

- `smoke.mjs` runs every `*.mjs` file in `checks/`, in name order. `npm test -- --only=pdf,text` runs only those files.
- `harness.mjs` builds the fixtures (this deck and `make-pdf.mjs`'s PDF), serves `dist/`, launches Chrome, and exports `check()` and the helpers (`openFixture`, `showSlide`, `settle`, `pixel`, `openMenu`, …). It also serves `src/renderer/` at `/__renderer/`, so a check can import the parser directly (see `checks/model.mjs`).
- Each file in `checks/` exports a default async function for one area. To add checks for a new area, add a new file rather than editing another area's file; keep existing check names unchanged, since they are compared across runs.
- Some areas need no fixture deck: `canvas.mjs`, `charts.mjs`, `cjk.mjs` and `color.mjs` import the renderer from `/__renderer/` and draw hand-built slide models or chart XML; `parser.mjs`, `renderer.mjs`, `model.mjs`, `export.mjs` and `builds.mjs` build variants of the fixture deck (hidden slides, by-paragraph builds, broken or hostile parts).
- Files by area: `renderer`, `model`, `parser`, `canvas`, `color`, `charts`, `cjk`, `builds` (rendering and parsing); `viewer`, `viewer-input`, `navigation`, `search`, `highlight`, `links`, `text`, `dark`, `recent`, `export` (the normal view); `slideshow`, `slideshow-input`, `presenter-window` (the slideshow); `pdf`, `pdf-images` (PDF); `decks` (your own decks, from `npm test -- path/to/decks`).

The other scripts here: `visual.mjs` (pixel comparison with `baseline/<platform>/`), `extension.mjs` (the built extension's PDF-link redirect and download handling, in Edge or Chromium), `webapp.mjs` (the web app in `docs/app/`, after `npm run site:build`), `bench.mjs` (load times; it generates a 300-slide deck with `make-stress-deck.mjs` and a 500-page PDF).

```bash
npm run build
node tests/make-fixtures.mjs dist/rich.pptx
cd dist && python -m http.server 8767
```

Open `http://127.0.0.1:8767/viewer.html`, choose `dist/rich.pptx` (or feed it to the file input), and compare against the list below. Delete `dist/rich.pptx` afterwards; `npm run build` also clears it.

| Slide | What to check |
| --- | --- |
| 1 | Title is bold navy, left-aligned, with **no** geometry on the slide itself (inherited from master). Body has `•` and `–` bullets, a wrapped first bullet, a bold run, and `1.` / `2.` numbering. Blue bar at the left (layout) and orange strip at the bottom (master). A small slide number at the bottom right. |
| 2 | White → light-blue gradient background. Blue square and green circle, each 3in (group child space scaled 3×). Orange rounded rectangle, rotated, with white "Style fill" text (fill and font colour come from `<p:style>`). Dashed red arrow and a blue elbow connector with an arrowhead. Title centred (layout list style). No blue bar (layout 2). |
| 3 | Picture shows only the red quadrant of the 4-colour image (crop). Table with a merged "Merged header" cell spanning two columns. |
| 4 | Dark `#111111` background and white text: the slide's colour-map override maps `bg1`→`dk1` and `tx1`→`lt1`. |
| 5 | Four large noisy pictures (red, green, blue, yellow tint) over a picture background. Used for the progressive-paint check below; the file is about 25 MB. |
| 6 | Animation builds. In the normal view all three squares (red, green, blue) are visible. In **Present**: start shows none; click 1 shows red; click 2 shows green and hides red; click 3 shows blue (green stays). Going back (left arrow) undoes the last build. |
| 7 | SmartArt (two rounded boxes, "Step A" purple and "Step B" orange) drawn from the saved fallback drawing; a table styled by `tableStyles.xml` (blue header, banded rows); a freeform shape with a half-ellipse bottom; a rectangle with a soft drop shadow. |
| 8 | Three charts from cached data: clustered columns (red/blue), a line chart with markers (green/orange) and a pie with percent labels (first slice yellow). |

## Progressive-paint check (slides must appear whole)

A slide must never be visible half-drawn. With the deck loaded in the viewer, record the main canvas as it changes while navigating:

1. Visit slides 1–5 once and save a coarse signature of each finished slide (sample a 6×6 grid of pixels from `main canvas`).
2. Reload the page, open the deck again, and jump between slides quickly (for example 5, 2, 5, 3, 4, 5, 1, 5, 60 ms apart) while sampling the canvas every few ms.
3. Every distinct state seen must equal one of the saved finished-slide signatures (plus the initial empty canvas), and the last one must be slide 5. Any other state is a half-drawn slide.

Before the preload/atomic-draw fix, jumping to slide 5 on a cold page produced six states (blank, background only, then each picture arriving). Now it produces the empty canvas followed by the complete slide.

Speaker notes are on slide 6 ("First note line"/"Second note line"). Slide 2 has a fade and slide 3 a push transition (visible in the slideshow only; skipped when the OS asks for reduced motion).

## Word documents

The Word checks are `tests/checks/word-*.mjs` (18 files: `open`, `files`, `edit`, `forms`, `reports`, `charts`, `notice`, `header`, `narrow`, `outline`, `search`, `print`, `recent`, `recovery`, `save`, `save-all`, `damage` and `hostile`). They run with the other checks in `npm test`, or alone: `npm test -- --only=word-open,word-save`.

`tests/word/` holds what they use:

- `make-samples.mjs <folder>` writes the sample documents (`01-plain.docx` to `26-charts.docx`) and `markers.json`, which lists for each file the marker words that must still be in it after a save. The bytes are the same on every run. The generators are in `gen/` and their XML helpers in `gen/lib/`. Sample 25 is a long report (20 chapters, footnotes, contents, a section per chapter); 23 is a resume; 14, 15, 16 and 24 hold the comments, tracked changes, macros and unusual parts that the notice names.
- `hostile.mjs` builds broken and harmful files from the samples (script-shaped text that must not run, links and external pictures that must not be fetched, wrong or damaged packages).
- `damage.mjs` compares two Word files part by part, so a save that loses, adds or changes something shows up. Attribute order and revision ids are ignored.
- `open.mjs` has the helpers the checks share: opening a file, the pretend disk that stands in for the save dialog, and typing into the editor.
- `make-blank.mjs <folder>` writes the blank document that **New Word document** makes, for Letter and A4, so it can be opened in Word or LibreOffice by hand.
