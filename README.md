<div align="center">

# Opendeck

**A free, open-source viewer for PowerPoint and PDF files, and an editor for everyday Word documents, in your browser.**
Search, slideshow with animations, dark mode, printing. Your files never leave your device.

[![CI](https://github.com/go3-14/opendeck/actions/workflows/ci.yml/badge.svg)](https://github.com/go3-14/opendeck/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Chrome](https://img.shields.io/badge/Chrome-supported-brightgreen)
![Edge](https://img.shields.io/badge/Edge-supported-brightgreen)
![Firefox](https://img.shields.io/badge/Firefox%20%26%20Zen-supported-brightgreen)

[Website](https://opendeck.gopi.is-a.dev/) · [Install](#install) · [Report a problem](https://github.com/go3-14/opendeck/issues/new/choose) · [Privacy](PRIVACY.md)

<img src="store/screenshots/1-view.jpg" alt="Opendeck showing a presentation with the slide list on the left" width="820">

</div>

## Why Opendeck

- **Private by design.** Files are parsed and drawn on your device. No server, no upload, no tracking.
- **No Office needed.** A purpose-built renderer for PowerPoint files (text, shapes, tables, charts, SmartArt, pictures), written in plain JavaScript on the Canvas API. Word documents are laid out by an open-source editor library.
- **Opens however you like.** Toolbar, drag and drop, downloads, right-click on a link, or the recent-files list. Handles `.pptx`, `.ppsx`, `.potx`, the macro-enabled variants, **Word documents** (`.docx`, `.docm`, `.dotx`, `.dotm`) and **PDF files**.
- **Edit everyday Word documents.** Change text, tables and pictures, and save back to the same file. Built for everyday documents, not as a full replacement for Word: see [Word documents](#word-documents).
- **A real slideshow.** Full screen with animation builds (by shape or by paragraph) and transitions, speaker view or a separate presenter window, laser pointer, pen and slide grid.
- **Dark mode.** Slide colours are inverted with their hue kept; pictures stay as they are.

<p align="center">
  <img src="store/screenshots/4-dark.jpg" alt="Dark mode" width="400">
  <img src="store/screenshots/5-speaker-view.jpg" alt="Speaker view" width="400">
</p>

## Quick start

1. Download `opendeck-<version>.zip` from the [Releases page](https://github.com/go3-14/opendeck/releases) and unzip it.
2. In `chrome://extensions` or `edge://extensions`, turn on **Developer mode**, click **Load unpacked** and pick the unzipped folder.
3. Click the Opendeck toolbar icon and open a presentation, a PDF or a Word document (or drop one on the page).

Firefox and Zen, building from source and the optional settings for downloads and PDF and Word links are covered in [Install](#install).

## Contents

1. [Features](#features)
2. [Install](#install)
3. [Using it](#using-it)
4. [Word documents](#word-documents)
5. [Architecture](#architecture)
6. [How a presentation is rendered](#how-a-presentation-is-rendered)
7. [Project structure](#project-structure)
8. [Supported content and limitations](#supported-content-and-limitations)
9. [Permissions and privacy](#permissions-and-privacy)
10. [Development](#development)
11. [Testing](#testing)
12. [License](#license)

## Features

**Opening files**

- Toolbar icon, file picker, or drop a file anywhere on the page.
- Downloads of presentation files also open in the viewer. The browser's own download is left to finish, so you keep the file whatever happens in the viewer. A file that turns out not to be a presentation or PDF (a sign-in page at a `.pdf` address, say) is left to the browser.
- Right-click a presentation, PDF or Word link and choose **Open in Opendeck**.
- **Word documents:** with *Open downloaded Word files* on (a separate setting, off until you turn it on), downloaded `.docx`, `.docm`, `.dotx` and `.dotm` files also open in Opendeck. Word links are never redirected; use the right-click item for them. Word documents open for reading, see [Word documents](#word-documents).
- **PDFs:** with *Open downloaded presentations and PDFs* on, PDF downloads also open in Opendeck. With *Open PDF links in Opendeck* on (off by default), links to `.pdf` files open there instead of in the browser's own PDF viewer. A web page whose address ends in `.pdf` shows an error with a button that opens the page itself. PDFs get the same slide list, zoom, search, slideshow, printing and dark mode. Page rendering uses [pdf.js](https://github.com/mozilla/pdf.js), loaded only when you open a PDF.
- Recent files (the last five, presentations, PDFs and Word documents) on the start screen and in the **More** menu. Each one can be removed on its own, and reopening a presentation or PDF returns to the slide you last viewed. Reloading the tab reopens a file that was saved to Recents.
- `.ppsx` shows open straight into the slideshow.
- On a computer without the extension, or to open files from the file manager, use the installable [web app](#web-app).

**Viewing**

- The slide fits the window by default; zoom in and out, or press `0` to fit again.
- Slide list with lazily rendered thumbnails. Hidden slides are dimmed and labelled.
- Jump to a slide by number: click the slide counter in the header, or press `Ctrl+G`, then type the number.
- **Dark mode:** an Auto / Light / Dark toggle in the header (saved in the browser). In dark mode slide colours are inverted with their hue kept (a white slide turns near-black, black text turns near-white) while pictures are left alone; the *Invert slides in dark mode* switch in the More menu and Settings turns that off. Printing, copying, PDF export and PNG export are never inverted.
- **Mouse wheel:** scroll to change slides (one slide per flick or trackpad swipe). When the slide is zoomed in beyond the window, the wheel (and `PageUp`, `PageDown`, `Space`) scrolls it and changes slides at its edge. `Ctrl` + wheel zooms. The same works in the slideshow.
- **Select and copy text:** drag over the words on a slide or PDF page, then `Ctrl+C`. (Slides are drawn on a canvas; an invisible text layer sits on top, so charts' labels are not selectable.)
- **Hyperlinks:** linked text is drawn in the theme's hyperlink colour and underlined. `http`, `https` and `mailto` links can be clicked (or reached with `Tab`) and open in a new tab; in the slideshow a click on a link opens it and stays on the slide. Links to other slides and other kinds of address are shown but not clickable.
- Search slide text, table cells and speaker notes (`Ctrl+F`). Matching slides are marked in the slide list, every match on the shown slide or PDF page is highlighted (the current one more strongly), and `Enter` / `Shift+Enter` step through them one at a time, across slides.
- Copy the current slide as an image or as text, copy a text outline of the whole deck (with notes), **download the original file** (the exact `.pptx` or `.pdf` you opened, useful for PDF links, which open in Opendeck instead of the browser's viewer), **export a presentation as a PDF file** (one page per slide, each page the size and orientation of its slide, no print dialog), **export the text and notes as Markdown**, print (`Ctrl+P`), print with the speaker notes under each slide, or export every slide as a ZIP of PNGs. Hidden slides are left out of printing, PDF and Markdown export.
- **Report a problem** in the More menu first shows the text the GitHub form will be filled in with (Opendeck version, browser, file type and, for Word, the kinds of content that are not shown), which you can change. It holds no file name and nothing from the file.

**Slideshow**

- Full screen, with animation builds (entrance and exit effects, one click at a time; text built by paragraph reveals one paragraph per click) and slide transitions (fade, push, cover, wipe).
- Hidden slides are skipped (typing a hidden slide's number still opens it).
- Speaker view with notes, the next slide and a timer; laser pointer; pen; slide grid; black and white screens; jump to a slide by number.
- **Presenter window:** `O` (or the button in the speaker view) opens the speaker view in a separate window that you can move to another screen, while the slideshow window shows only the slide. Both windows stay in step: keys, clicks and the wheel work in either. The window closes when the slideshow ends.

**Word documents**

- Opens for reading. **Edit** turns on editing and a formatting toolbar; **Done** goes back to reading. A document that its author protected for filling in opens read-only.
- **Save** (`Ctrl+S`) writes to the file you chose and asks again only for a new file (**Save as…**). **Download original** saves the file exactly as you opened it. The header says *Not saved*, *Saving…* or *Saved*.
- A file changed on disk by another program since you opened it is never overwritten without your choice. Leaving with unsaved changes asks first.
- Find and replace (`Ctrl+F`), the outline (`T`), zoom, go to page (`Ctrl+G`) and printing (`Ctrl+P`, every page as text).
- **New Word document** starts a blank one, with Letter or A4 paper by language.
- Unsaved changes are kept on this device and offered again after a crash or a closed tab; see [Recovery copies](#recovery-copies).
- Macros are kept in the file and never run. Pictures and other content that a document loads from the web are never fetched.

**Rendering fidelity**

- Master, layout and slide inheritance for placeholders, text styles, colours and backgrounds.
- Preset shapes, freeform paths, groups, connectors, gradient and picture fills, shadows, cropped pictures, tables with table styles and merged cells.
- Column, bar, line, area, pie and doughnut charts drawn from the data stored in the file, including stacked and 100% stacked series and the file's number formats; SmartArt drawn from PowerPoint's saved fallback drawing.
- Table rows grow to fit their text. Chinese and Japanese text wraps between characters, following the line-start and line-end punctuation rules.

## Install

### Edge

Get it from [Edge Add-ons](https://microsoftedge.microsoft.com/addons/detail/opendeck/dfeeabopdkikcakgifphbknbiegnachn).

### From a GitHub release (no build needed)

1. Download `opendeck-<version>.zip` from the [Releases page](https://github.com/go3-14/opendeck/releases) and unzip it into a folder you will keep.
2. Open `chrome://extensions` (or `edge://extensions`) and turn on **Developer mode**.
3. Click **Load unpacked** and select the unzipped folder (the one containing `manifest.json`).

Browsers do not update extensions installed this way; download the new zip and reload it from the extensions page. Chrome may show a "disable developer mode extensions" reminder on start-up.

### Firefox and Zen

Use the signed `.xpi` from the Releases page, or the [listing on addons.mozilla.org](https://addons.mozilla.org/en-US/firefox/addon/opendeck/). Requires Firefox 140 or newer; build it yourself with `npm run package:firefox`.

### From source

Requirements: Node 20 or newer, and Chrome or Edge.

```bash
git clone https://github.com/go3-14/opendeck.git
cd opendeck
npm install
npm run build
```

Then in `chrome://extensions`:

1. Turn on **Developer mode**.
2. Click **Load unpacked** and select the **`dist/`** folder (not the project root).
3. After every rebuild, click the extension's reload button and open a new viewer tab.

On first install, the Settings page opens. To have downloads open in the viewer, turn on **Open downloaded presentations and PDFs** and/or **Open downloaded Word files** (two separate settings, both off until you turn them on); to replace the browser's PDF viewer for links, turn on **Open PDF links in Opendeck**. Each grants optional access to websites, which you can limit or remove at any time. Right-clicking a link asks for that site only. Everything else works without it. The extension does not run in private windows. To open files from your computer directly (double-click or `file://` links), also enable **Allow access to file URLs** for the extension on `chrome://extensions`.

## Using it

### Opening files from your computer

Windows hands a double-clicked file to the app it has chosen (PowerPoint, your PDF reader), never to an extension, and an extension cannot register itself as the handler. These routes do open local files in Opendeck:

- the [web app](#web-app) (below), installed in Chrome or Edge: it registers for the supported types, Word documents included, so **Open with** in the file manager (or making it the default app) opens a double-clicked file in Opendeck;
- the toolbar button, then **Choose file**, or drag the file onto the Opendeck tab;
- drag the file onto any browser tab, or open its `file:///…` address: a `.pptx` is caught as a download (once the viewer has read it, the browser's copy into your Downloads folder is cancelled; a copy that already finished, or a file that could not be opened, stays there) and a `.pdf` is redirected, when the matching option is on in Settings and "Allow access to file URLs" is on for the extension;
- for PDFs: right-click the file, **Open with**, Edge or Chrome (or make the browser your PDF app), and a double-click opens it in Opendeck.

### Web app

The website also serves the viewer as an installable web app at [`/app/`](https://opendeck.gopi.is-a.dev/app/), for computers without the extension and for opening files from the file manager. Open it in Chrome or Edge and choose **Install** in the address bar. It is the same viewer and renderer, with the same privacy: files are read on the device and never uploaded, and the app loads nothing from other sites (its content security policy allows only its own files).

- **File handling:** the manifest's `file_handlers` list the presentation, PDF and Word types. Once installed, the operating system offers Opendeck under **Open with**, and the file reaches the viewer through the File Handling API (`launchQueue`). This works in desktop Chromium browsers only.
- **Offline:** a service worker keeps a copy of every file of the app after the first visit, so the app starts without a network and opening a file makes no network request. A new version is downloaded into its own cache, all or nothing, and takes over only once no window runs the old one.
- **Recents** are kept per site by the browser, so the web app's list is separate from the extension's.
- Downloads and links are not taken over; that needs the extension.

### Keyboard shortcuts

| Viewer | Action |
| --- | --- |
| `←` `→` `↑` `↓`, `Home`, `End` | Previous / next slide, first / last slide |
| `PageDown` / `Space`, `PageUp` / `Shift+Space` | Next / previous slide (a zoomed slide scrolls first) |
| `Ctrl+G` | Type a slide number to go to (`Enter` to go, `Esc` to cancel) |
| `+` `−`, `Ctrl` + wheel | Zoom in / out |
| Mouse wheel | Next / previous slide (in the slideshow: next / previous build) |
| `0` | Fit the slide to the window |
| `T` | Show or hide the slide list |
| `Ctrl+F` | Search slides and notes (`Enter` / `Shift+Enter` for next / previous match) |
| `Ctrl+P` | Print the slides |
| `F5` | Start the slideshow from the current slide |

| Slideshow | Action |
| --- | --- |
| `→` `↓` `PageDown` `Space` `Enter` `N`, click | Next build, then next slide |
| `←` `↑` `PageUp` `Backspace` `P`, right-click | Previous build, then previous slide |
| `Home` / `End` | First / last shown slide |
| Number, then `Enter` | Go to that slide |
| `S` | Speaker view (notes, next slide, timer) |
| `O` | Presenter window (the speaker view in a separate window) |
| `L` | Laser pointer |
| `D` / `E` | Pen / erase drawings |
| `G` | Slide grid |
| `B` / `W` | Black / white screen |
| `?` | Show the shortcut list |
| `Esc` | Close the current panel or tool, then leave the slideshow |

## Word documents

Opendeck opens and edits Word files for everyday documents: letters, reports, forms and resumes. It is not a full replacement for Word. It reads `.docx`, `.docm`, `.dotx` and `.dotm`; older `.doc`, `.odt` and `.rtf` files are not supported.

### Opening and editing

- A file opens for reading. **Edit** turns on editing and the formatting toolbar; **Done** goes back to reading.
- **New Word document** starts a blank one, with Letter or A4 paper depending on the language of the browser.
- A template (`.dotx`, `.dotm`) is saved as a document by default (`.docx`, `.docm`), so the template file is not written over.
- Macros are kept in the file and never run. Remote pictures and other content loaded from the web are never fetched.

### What is shown and what is kept

| Content | Shown | Editable | Notes |
| --- | --- | --- | --- |
| Text, character and paragraph styles | Yes | Yes | Fonts that are not packaged are replaced by similar ones |
| Bullet and numbered lists | Yes | Yes | |
| Tables | Yes | Yes | Merged cells and repeated header rows; row and column menu |
| Pictures | Yes | Yes | |
| Text boxes and tabs | Yes | Yes | |
| Headers and footers, footnotes and endnotes | Yes | Yes | |
| Contents (table of contents), fields and sections | Yes | Yes | Contents can be updated from the More menu |
| Form controls (text, check box, drop-down, date) | Yes | Yes | In a document protected for filling in: read only |
| Column, bar, line, area, pie and doughnut charts | Yes, drawn from the data in the file | No | Kept as they are when you save |
| Other chart types | A box saying the chart is not shown | No | Kept as they are |
| Comments | No: named in a notice | No | Kept in the file |
| Tracked changes | Deletions named in a notice | No: not accepted or rejected here | Kept in the file |
| Hidden text | No: named in a notice | No | Kept in the file |
| Ink drawings, page background, embedded audio or video, embedded documents | No: named in a notice | No | Kept in the file |
| Macros (`.docm`, `.dotm`) | Never run | No | Kept in the file |

The notice above the page lists what is kept but not shown; it can be dismissed. A plain document shows no notice.

### Saving

- **Chrome and Edge:** the first **Save** asks where to save the file; later saves write to that file. **Save as…** asks again. The write replaces the file only when it is complete, and the file is read back to check its size.
- **Firefox** cannot write to files. Each save downloads a copy with the same name, and the header says so.
- **Before anything is written,** the new file is checked: every part of the original must still be there, except the pictures, charts, comments, notes and headers that the edit removed, and the main part must be a Word document. A file that fails the check is not written, and the changes stay open with a message.
- **Changed on disk:** if the file was changed by another program or person since it was opened or last saved, Opendeck asks whether to cancel, save a copy, or replace it. Nothing is overwritten without that answer.
- **Unsaved changes** are asked about before another file replaces them, and the browser asks before the tab closes.
- **Download original** always saves the file exactly as it was opened.
- In the installed [web app](#web-app), a Word file opened from the file manager is saved back to that file after the browser asks for permission.

### Recovery copies

While a document has unsaved changes, a copy of it is kept in this browser's storage on this device (the `opendeck-recovery` database). The copy is written a few seconds after the last change, and at the latest 30 seconds after the first change that is not in a copy yet. Documents over 100 MB are not kept.

A copy is removed when you save, when you choose *Don't save*, when you delete it, or the first time you open Opendeck after 30 days. If the browser or the tab is closed with unsaved changes, the next start asks *Recover unsaved changes?*; **Recover** reopens the document with its changes still unsaved, and **Delete** removes the copy. A copy never leaves the device.

### Limits

- Comments and tracked changes cannot be edited; they are kept in the file.
- There is no spelling check.
- A screen reader reads the text of the page, but the editor library does not mark headings and lists there; the outline lists the headings. `F6` moves between the document and the toolbar.
- A document protected for filling in opens read-only.
- Text is laid out with the fonts that are packaged with Opendeck or installed on the computer, so line breaks can differ from Word.
- Opendeck is for everyday documents. Check anything important in Word or LibreOffice before you rely on it.

## Architecture

The project has three runtime parts that talk through the browser, not through shared code:

| Part | Where | Responsibility |
| --- | --- | --- |
| **Service worker** | `public/background.js` | Notices presentation downloads and right-clicked links, fetches the file, and hands it to the viewer through IndexedDB. Asks the user to enable website access. |
| **Viewer app** | `src/` (React) | The UI: slide list, canvas, search, slideshow, settings, printing, export. |
| **Renderer** | `src/renderer/` (plain JS) | Turns the bytes of a presentation into a slide model and draws that model on a canvas. It has no dependency on React. |

Word documents are handled by the viewer app, in `src/word/`. That folder is loaded only when a Word file is opened, and only `src/word/editor.tsx` and `src/word/print.ts` import the editor library (`@docx-editor.dev`, open packages only). The renderer is not used for Word documents.

Size (measured on the 2.0 build): the Word screen adds about 5.8 MB of JavaScript (about 1.8 MB compressed), which is loaded only when a Word file is opened. The main viewer script is 329 KB (108 KB compressed) and does not include it. The package also carries about 10 MB of font files for the editor.

```mermaid
flowchart LR
  subgraph Browser
    W[Web page / download / link]
    SW[Service worker<br/>background.js]
    IDB[(IndexedDB<br/>pptx_viewer)]
    V[Viewer app<br/>React]
    R[Renderer<br/>unzip, parse, draw]
    C[Canvas]
    REC[(IndexedDB<br/>pptx_recent)]
  end
  U[User: picker, drop, recent] --> V
  W -->|download or right-click| SW
  SW -->|fetch once, store under a one-time key| IDB
  SW -->|open viewer.html?handoff=key| V
  IDB -->|read and delete| V
  V -->|bytes| R
  R -->|slide model| V
  R -->|pixels| C
  V <--> REC
```

### Service worker (`public/background.js`)

```mermaid
sequenceDiagram
  participant B as Browser
  participant SW as Service worker
  participant DB as IndexedDB
  participant V as Viewer tab
  B->>SW: downloads.onCreated (and onChanged when the name arrives late)
  SW->>SW: Is it a presentation? (extension, MIME type or URL path)
  SW->>SW: Turned on, and this site allowed? If not, leave the download alone
  SW->>B: fetch(url) with the user's cookies
  SW->>SW: Bytes start like a PDF or ZIP? If not, stop here
  SW->>DB: store bytes under a random key
  SW->>B: file:// only: cancel the copy into Downloads
  SW->>V: open viewer.html?mode=intercepted&handoff=key
  V->>DB: read the record and delete it
```

- **Detection** uses the file extension, the MIME type or the URL path. A download without a file name yet stays undecided and is checked again in `onChanged` once the browser names it. Downloads in private windows are ignored (the manifest sets `"incognito": "not_allowed"`).
- **Downloads are never lost:** the browser's download of a web address is never cancelled or erased; the viewer opens a copy. Only the download of a `file://` address, which copies a file already on the computer, is cancelled once the bytes are stored, and its entry removed only if the cancel took effect. Bytes that do not start with the PDF or ZIP signature are not stored and open no viewer.
- **Names:** the viewer gets the name from `Content-Disposition` when the server sends one, then the browser's chosen name, then the URL, so a `.ppsx` found by its MIME type alone still opens as a slideshow.
- **Handoff:** only an opaque random key travels in the URL. Records that were never read are swept each time the worker starts, once they are an hour old.
- **Worker restarts:** the browser stops the idle worker, so the downloads still waiting for a name and the "notified once" flag are kept in `storage.session`. The two settings are in `storage.local`.
- **PDF redirect:** `declarativeNetRequestWithHostAccess` rules, present only while *Open PDF links* is on and access exists, redirect GET page loads of `http(s)` `.pdf` addresses, and `file://` ones, to `viewer.html?mode=url`. If the bytes are not a PDF, the viewer offers the original page, with a session rule that lets that tab load it. Forms posted to a `.pdf` address are not redirected.
- **Right-click menu:** `contextMenus` adds *Open in Opendeck* for links ending in a presentation extension.
- **Permissions:** website access is an *optional* host permission, and may cover some sites only; each download is checked against the sites allowed. The right-click item asks for the link's site within the click.
- **Firefox containers:** an extension's fetch sends the default cookies, not the container's, so a container download is not fetched again, and a right-clicked link is fetched without cookies.

### Viewer app (`src/`)

Each area of the viewer keeps its state in a hook in `hooks/` and draws through its own components; `App.tsx` only connects them:

| Module | Role |
| --- | --- |
| `hooks/useDocument.ts`, `useRecent.ts`, `useOpenFromUrl.ts`, `useLaunchQueue.ts` | The open document (loading, slides, current slide, errors, PDF password requests), the recent-files list, opening the file named in the URL (intercepted download, PDF link or recent file), and files handed to the installed web app. |
| `hooks/useShortcuts.ts`, `useZoom.ts`, `useWheelNavigation.ts`, `useDragDrop.ts` | Keyboard shortcuts of the normal view, zoom and fit, mouse-wheel paging and zoom, drag and drop. |
| `hooks/useSearch.ts`, `useExports.ts`, `useNotice.ts` | Search state and matches; copy, print, download and export actions; the header's status message. |
| `components/viewer/` | `StartScreen`, `DocumentView` (the open document), `Header`, `MoreMenu` with its `RecentFiles` and `ExportMenuItems` sections, `SlideList`, `FileInput`. |
| `components/SlideCanvas.tsx` | The main slide and slide-list thumbnails. Thumbnails render lazily (`IntersectionObserver`) through a shared queue. |
| `components/slideshow/` | The full-screen slideshow: `Presenter.tsx` (position, builds, transitions), `SpeakerPanel`, `Timer`, `SlideGrid`, `PenLayer`, `Laser`, `HelpOverlay`, `useSlideshowKeys`, `useSlideshowWheel`, and the presenter window (`usePresenterWindow`, `SpeakerWindow`). |
| `components/SlideTextLayer.tsx` | The invisible text layer over a slide: selectable words, clickable links and search highlights. |
| `components/SearchBar.tsx`, `SettingsDialog.tsx`, `PasswordDialog.tsx`, `PrintPages.tsx` | Search UI, permission and privacy settings, the PDF password prompt, print stylesheet content. |
| `lib/pptx.ts` | `loadPptx()` pipeline (bytes to slide models) and PNG-ZIP export. |
| `lib/pdfExport.ts`, `lib/download.ts` | Writes a PDF file (one JPEG page per slide, sized like the slide) and saves blobs as downloads. |
| `lib/useSlideRender.ts` | Hook that draws a slide on a canvas; latest request wins, aborted renders never touch the canvas. |
| `lib/prefetch.ts`, `lib/renderQueue.ts` | Decode neighbouring slides' images ahead of time; limit thumbnail work to two at a time. |
| `lib/slideText.ts` | Plain-text extraction for search, copy and the outline. |
| `lib/recent.ts`, `lib/idb.ts` | Recent files (`pptx_recent` database) and the service-worker handoff reader (`pptx_viewer` database). |
| `lib/recovery.ts` | Recovery copies of unsaved Word documents (`opendeck-recovery` database), kept on this device. |
| `word/` | The Word screen (loaded on demand): `WordView` and its header, toolbar, outline, search, notice and print parts; `useWordFile` and `save.ts` (saving and its checks); `useRecovery` (copies while unsaved); `scan.ts` and `WordNotice` (content kept but not shown); `charts.tsx` and `chartSource.ts` (drawn charts); `editor.tsx`, which with `print.ts` is the only place that imports the editor library. |
| `lib/transitions.ts`, `lib/permissions.ts`, `lib/files.ts`, `lib/slideImage.ts` | Slide transitions, optional-permission helpers, accepted file types, slide-to-image helpers. |
| `components/ui/` | shadcn/ui components (Base UI primitives) with Tailwind CSS. |

## How a presentation is rendered

A `.pptx` is a ZIP archive of XML parts and media. The renderer turns it into pixels in five stages.

```mermaid
flowchart TD
  A[bytes] --> B[unzip.js<br/>read parts and relationships]
  B --> C[parse-theme.js<br/>colours, fonts, style lists]
  B --> D[parse-slide.js<br/>slide + layout + master to slide model]
  D --> E[parse-chart.js<br/>chart part to chart model]
  C --> D
  D --> F[Slide model<br/>shapes, background, animation, transition, notes]
  F --> G[render-canvas.js<br/>preload images]
  G --> H[draw off-screen<br/>shapes, text, charts]
  H --> I[copy to the visible canvas in one step]
```

### 1. Unzip (`unzip.js`)

JSZip opens the package. A single relationship reader resolves every `.rels` file, giving:

- slides in **presentation order** (from `sldIdLst`, not file names), each slide's layout and master, and each master's own theme;
- image relationships for slides, layouts and masters;
- **lazy media loaders**: a picture's bytes are only read when a shape that uses it is drawn;
- speaker notes, chart parts, SmartArt fallback drawings and `tableStyles.xml`.

### 2. Theme (`parse-theme.js`, `color.js`)

Builds a theme context per slide: the colour scheme, the **colour map** (so `bg1`/`tx1` follow the master and any layout or slide override, which is how dark layouts work), the font scheme, and the theme's fill, line and background style lists. `color.js` resolves colours with their modifiers (tint, shade, lumMod, lumOff, satMod, alpha).

### 3. Slide model (`parse-slide.js`)

Converts the XML of a slide, its layout and its master into a renderer-neutral model with all coordinates in points. Inheritance follows PowerPoint's rules:

| What | Resolution order (lowest to highest priority) |
| --- | --- |
| Placeholder position, fill, line | master placeholder, layout placeholder, slide shape |
| Text style | master `txStyles` (title, body or other), master placeholder list style, layout list style, slide list style, paragraph properties, run properties |
| Text box properties (insets, anchor, autofit) | master, layout, slide `bodyPr` |
| Default fill, line and font colour | the shape's theme `style` references |
| Background | slide, layout, master (solid, gradient, picture or theme reference; a theme picture is recoloured with the theme's duotone) |
| Colours | theme scheme through the colour map, with layout and slide overrides |

The slide model is `{ width, height, background, shapes[], animation, transition, notes }`. Shapes are one of: `shape` (any preset or freeform geometry, with optional text, fill, line, shadow), `image` (with crop), `table` (with table-style fills and borders), `chart`, `group` (children already mapped into slide coordinates) or `unsupported` (drawn as a badge). Master and layout graphics are prepended behind the slide's own shapes, honouring "hide background graphics".

Animations are reduced to what decides visibility: each shape (or, for a build by paragraph, each paragraph) the main sequence reveals starts hidden, and click steps list which shapes and paragraphs appear or disappear. Shape ids are only kept on slide shapes, since layout and master ids would collide.

### 4. Charts (`parse-chart.js`, `render-chart.js`)

Chart parts carry their data in cached values, so no workbook is needed. The parser produces series, categories, colours, legend, title and axis settings; the chart renderer lays out title, legend and axes, scales the value axis to "nice" limits and draws bars (clustered, stacked, percent), lines, areas and pie or doughnut slices.

### 5. Drawing (`render-canvas.js`)

`renderSlide(slide, canvas, scale, dpr, { signal, step, cache })` is deliberately atomic, so a slide never appears piece by piece:

1. **Preload.** Every image the slide needs is decoded in parallel (`createImageBitmap`, with a bounded cache).
2. **Draw off-screen.** The whole slide is drawn synchronously on a detached canvas. Hidden animated shapes for the requested build `step` are skipped. Text is laid out by a small paragraph engine (word wrapping across runs, indents, bullets, numbering, spacing, alignment, anchoring, shrink-on-overflow).
3. **Commit.** The result replaces the visible canvas contents in a single step. If a newer request arrived meanwhile, the stale render is dropped without touching the canvas.

Finished slides are kept in a small least-recently-used cache so paging back and forth is instant.

**Dark mode** passes `invert: true` to `renderSlide`, which wraps the off-screen 2D context in a Proxy (`dark.js`). Every colour set through `fillStyle`, `strokeStyle` or a gradient stop has its lightness flipped (hue and alpha kept), so shapes, text, tables and charts follow without touching each draw call. Pictures are drawn as they are, and light and dark renders are cached separately.

### Slideshow (`components/slideshow/`)

The slideshow holds a position `{ index, step }`. A click advances the step until the slide's builds are exhausted, then moves to the next slide that is not hidden. A build by paragraph is one step per paragraph: the whole text is laid out and the paragraphs not shown yet are not painted, so the shown ones keep their place. Moving to a new slide plays its transition: the outgoing slide is copied to an overlay canvas, the new slide is drawn, and the Web Animations API animates the two layers (opacity, translation or clip). Transitions are skipped when the system asks for reduced motion. The speaker view, pen layer and laser pointer are overlays on the same stage. The presenter window is a pop-up into which the speaker view is rendered through a React portal, so both windows share one state.

## Project structure

```text
public/                 copied unchanged into dist/
  manifest.json         Manifest V3
  background.js         service worker
  icons/
viewer.html             Vite entry for the viewer page
src/
  main.tsx, App.tsx     application shell (connects the hooks and components)
  hooks/                viewer state, one hook per area (document, recent, shortcuts, zoom, search, exports, …)
  components/           SearchBar, SettingsDialog, PasswordDialog, SlideCanvas, SlideTextLayer, PrintPages
  word/                 the Word screen and saving (loaded only for Word files); see Word documents
    viewer/             start screen, document view, header, More menu, slide list
    slideshow/          Presenter and its parts (speaker panel, presenter window, grid, pen, laser, keys, wheel)
    ui/                 shadcn/ui components
  lib/                  pipeline, hooks, storage and helpers (see Architecture)
    theme.ts            Auto / Light / Dark state
    wheelNav.ts         mouse-wheel to slide navigation
  renderer/
    xml.js              DOM helpers (matching by local name, cached parsing)
    color.js            colour resolution and modifiers
    unzip.js            package, relationships, media, notes, charts, SmartArt, table styles
    parse-theme.js      theme context
    parse-slide.js      slide model, inheritance, animations, transitions
    parse-chart.js      chart model
    render-canvas.js    drawing pipeline, text layout, shapes, tables, images
    render-chart.js     chart drawing
    tiff.js             TIFF pictures (loaded only when a deck has one)
    dark.js             colour inversion for dark mode (wraps the 2D context)
    fallback-notice.js  badge for unsupported content
site/                   marketing site (built to docs/, served by GitHub Pages)
  app/                  installable web app: entry, manifest, icons, service worker (built to docs/app/)
tests/
  make-fixtures.mjs     generates an 8-slide test deck (--cjk: a one-slide Chinese and Japanese deck)
  make-pdf.mjs          generates a two-page test PDF
  make-stress-deck.mjs  generates the 300-slide deck for the benchmark
  smoke.mjs             runs every file in checks/ (npm test)
  harness.mjs           shared server, browser, fixtures and check helpers
  checks/               end-to-end checks in real Chrome, one file per area
                        (see Testing)
  extension.mjs         loads dist/ as an unpacked extension (PDF links, downloads)
  webapp.mjs            installs and checks the web app in docs/app/ (offline, file handling, updates)
  visual.mjs            pixel comparison against stored reference images (baseline/<platform>/)
  bench.mjs             load-time benchmark
  README.md             what the test deck covers
PRIVACY.md
```

## Supported content and limitations

| Area | Supported | Not supported |
| --- | --- | --- |
| Text | Style inheritance, bullets and numbering, spacing, alignment, anchoring, shrink-on-overflow, fields (slide number), super and subscript, hyperlinks (web and email), Chinese and Japanese line breaking | Right-to-left and vertical text, text effects, WordArt, links to other slides |
| Shapes | Many presets, freeform paths, groups, rotation and flips, connectors with arrowheads and dashes, shadows | Glow, reflection, 3D |
| Fills | Solid, linear and radial gradient, picture (stretched or tiled); pattern fills approximated by their foreground colour | |
| Pictures | PNG, JPEG, GIF, BMP, WebP, SVG; TIFF (8-bit grey, RGB, RGBA or palette, and 1-bit; uncompressed, PackBits, LZW or Deflate); cropping and shape clipping; the stored preview picture of embedded (OLE) objects | EMF, WMF, previews in those formats included; other kinds of TIFF (16-bit, CMYK, JPEG or fax compression) |
| Tables | Table styles, banding, first/last row and column, merged cells, explicit borders and fills, rows that grow to fit their text | |
| Charts | Column, bar, line, area, pie, doughnut; clustered, stacked and 100% stacked; several types on shared axes; titles, legends, data labels, number formats; categories that are dates (1900 and 1904 systems, crowded labels thinned out) | Scatter, bubble, radar, stock, 3D appearance, secondary axes |
| SmartArt | Drawn from the fallback drawing PowerPoint saves | Diagrams saved without one |
| Animation | Entrance and exit effects of whole shapes or of single paragraphs (builds by paragraph), one click at a time | Emphasis, motion paths, timing and easing, triggers |
| Transitions | Fade, push, cover, wipe (other effects fall back to a fade) | Other effect types and sounds |
| Media | | Video and audio |
| PDF | Viewing, text selection and search, slideshow, printing, dark mode; password-protected files (the password is asked for) | Forms, annotations, signing. Links are taken over for addresses ending in `.pdf`, including local `file://` PDFs when "Allow access to file URLs" is on |
| Word documents | Text and styles, lists, tables, pictures, text boxes, tabs, headers and footers, notes, contents, fields, sections, form controls, charts of the common kinds; editing and saving (see [Word documents](#word-documents)) | Editing comments and tracked changes, spelling check, `.doc`, `.odt`, `.rtf`; macros are kept and never run; embedded audio and video are kept and not shown |

Text metrics depend on the fonts installed on your computer, so line breaks can differ slightly from PowerPoint. To show the speaker view on another screen, open the presenter window (`O`) and move it there.

## Permissions and privacy

| Permission | Why |
| --- | --- |
| `downloads` | Notice a presentation, PDF or Word download and open a copy in the viewer. The download itself finishes as usual. |
| `contextMenus` | The *Open in Opendeck* item on links. |
| `declarativeNetRequestWithHostAccess` | Redirect rules, active only while *Open PDF links* is on and access exists, that send page loads of `.pdf` addresses to the viewer. No install warning. |
| `notifications` | Report a file that could not be opened, or how to enable opening downloads. |
| `storage` | Session-only memory for the service worker (downloads waiting for a name, the one-time notice), and the settings. |
| Website access (optional) | Fetch the file you downloaded, right-clicked or opened as a `.pdf` address (or, for Word, downloaded or right-clicked), with that site's cookies. Requested from Settings or the right-click item, never at install. |

Presentations, PDFs and Word documents are never sent anywhere, and the extension does not run in private windows. Recent files (up to five, 60 MB each) stay in this browser's local database until newer files replace them or you clear them in Settings. Recovery copies of unsaved Word changes stay on this device as described in [Recovery copies](#recovery-copies). Opening, editing and saving a Word file make no network request. Full details: [PRIVACY.md](PRIVACY.md).

## Development

To report a file that looks wrong, or to send a change, see [CONTRIBUTING.md](CONTRIBUTING.md).

```bash
npm run dev         # Vite dev server for the viewer page (no service worker)
npm run typecheck   # TypeScript check
npm run build       # typecheck and build into dist/
```

Stack: React 19, TypeScript, Vite, Tailwind CSS 4, shadcn/ui on Base UI, JSZip. The renderer is plain JavaScript (checked through its call sites in TypeScript) so it can be read and reused without the UI.

Where to change things:

- **A new preset shape**: add a case to `buildPath` in `render-canvas.js`.
- **A new kind of content**: parse it in `parse-slide.js` into a shape type, then add a case to `drawShapeDispatch` in `render-canvas.js`.
- **A Word feature**: the screen and saving are in `src/word/`. Import the editor library only in `src/word/editor.tsx` (and `print.ts`) and use what it exports elsewhere.
- **A new chart type**: map its element in `parse-chart.js` and draw it in `render-chart.js`.
- **A new relationship-backed part** (for example another media type): read it in `unzip.js` and pass it through `loadPptx` in `lib/pptx.ts`.

Tip: the dev server shows the UI and renderer but not the service worker; use the built extension to test downloads, the link menu and the permission prompt.

## Testing

```bash
npm run build
npm test                     # generated fixture deck
npm test -- path/to/decks    # also open every .pptx/.ppsx in a folder, or single files
npm test -- --only=slideshow,export   # only these files of tests/checks/
```

`npm test` runs the built viewer in a real Chrome (via `playwright-core`; set `CHROME_PATH` if Chrome is not in a standard location, for example `CHROME_PATH=/usr/bin/chromium npm test`). It generates a deck that exercises inheritance, groups, crops, colour maps, tables, SmartArt, freeforms, shadows, charts, notes and animations; checks pixels on the canvas, search, the slideshow, the speaker view and recent files; and fails on any console error. With extra paths it opens each deck and checks that every slide draws. See [tests/README.md](tests/README.md) for the deck contents.

The Word checks (`tests/checks/word-*.mjs`) run in the same way. They open the sample documents that `node tests/word/make-samples.mjs <folder>` writes (the same bytes on every run) and the hostile files of `tests/word/hostile.mjs`. They edit through the screen and save with `Ctrl+S` to a pretend disk, then check the saved XML: nothing else may change, undo must bring the original back, and the saved file must open again. The save dialog cannot be clicked from a test, so the page is given a pretend disk instead. `npm test -- --only=word-open,word-save` runs only some of them.

The checks are grouped by area in `tests/checks/`, one file each: the renderer and the slide model (`renderer`, `model`, `parser`, `canvas`, `color`, `charts`, `cjk`, `builds`), the normal view (`viewer`, `viewer-input`, `navigation`, `search`, `highlight`, `links`, `text`, `dark`, `recent`, `export`), the slideshow (`slideshow`, `slideshow-input`, `presenter-window`), PDF (`pdf`, `pdf-images`) and your own decks (`decks`). Several of them import the renderer straight from `src/renderer/` and draw hand-built slide models, so they need no fixture deck. `tests/smoke.mjs` runs every file there in name order, so a new area gets a new file and no shared file changes. The server, browser, fixtures and helpers such as `check()`, `settle()` and `openFixture()` are in `tests/harness.mjs`.

`npm run test:webapp` serves the built site (`npm run site:build` first) and checks the web app in Chrome: it is installable and declares its file types, it works offline after the first visit, opening a `.pptx` or PDF makes no network request, a broken or new deployment never replaces the working copy while it runs, and an installed app renders a `.pptx` handed to it as the file manager would (through Chrome's DevTools protocol). It also checks that the marketing pages load without the service worker.

`npm run test:extension` loads the built extension in Edge (or Chromium) and checks the service worker: the PDF link redirect (GET only), PDF, `.pptx` and `.ppsx` downloads (the download completes and a copy opens in one new viewer tab, a `.ppsx` straight into the slideshow; a web page at a `.pdf` address opens nothing), late file names, `Content-Disposition` names, local files, the two settings, access to some sites only, the link menu's permission request, the handoff sweep and state across a worker restart, and, in a second profile without website access, the one-time notice. Downloads go to a temporary folder. Without `CHROME_PATH` it looks for Edge or Chromium and is skipped (exit 0) where none is found or the one found cannot load unpacked extensions. With `CHROME_PATH` set, the test fails (exit 1) when that browser is missing or cannot load the extension, for example branded Google Chrome 137 or later. CI runs it in the Chromium build that matches `playwright-core` (`npx playwright-core install chromium`). The rest of the extension-only behaviour (the link menu, the permission prompt, private windows) is checked by hand in the built extension; see the checklist in [store/RELEASING.md](store/RELEASING.md).

### Visual regression

```bash
npm run test:visual              # compare every slide with the stored reference image
npm run test:visual -- --update  # accept the current rendering as the new reference
```

`tests/visual.mjs` renders each slide of the fixture deck, of a one-slide Chinese and Japanese deck (`make-fixtures.mjs --cjk`) and of the sample deck in `store/sample/` in real Chrome and compares the canvas pixels with `tests/baseline/<platform>/` (using `pixelmatch`). A slide fails when more than 1% of its pixels differ, and a diff image is written to `tests/output/diff/`. References are kept per operating system because fonts differ; the CJK slide needs Chinese and Japanese fonts (CI installs `fonts-noto-cjk`), and has a reference only for Linux so far (`--allow-missing` reports a missing reference without failing).

GitHub Actions (`.github/workflows/ci.yml`) runs on pushes to `master` and on pull requests: the build, `npm test`, the visual test, the extension test in Chromium, the site build, the web app test and both packaging commands.

### Performance

`npm run bench` measures, in real Chrome, how long it takes from choosing a file until the slide list appears and until the first slide is drawn (median of several runs). It also generates a 500-page PDF; `npm run bench -- path/to/decks` adds your own files. Results on the development laptop (Windows, headless Chrome):

| Deck | Slides | Size | Slide list | First slide |
| --- | --- | --- | --- | --- |
| Sample deck | 6 | 0.3 MB | 0.27 s | 0.30 s |
| Fixture with four large noisy pictures | 8 | 24 MB | 0.35 s | 0.41 s |
| Generated stress deck | 300 | 0.3 MB | 0.69 s | 0.71 s |
| 19 real lecture and project decks | 1 to 36 | 0.1 to 34 MB | 0.17 to 0.65 s | 0.23 to 0.90 s |

Slides are drawn on demand and thumbnails are drawn only when scrolled into view, so loading stays quick even for long decks. A move to a Web Worker was considered and rejected: the numbers do not justify it, and the XML parser (`DOMParser`) is not available in workers.

## Releasing

Store listing text, images and the release checklist live in [`store/`](store): [LISTING.md](store/LISTING.md) and [RELEASING.md](store/RELEASING.md). `npm run package` builds the upload zip.

## License

MIT. See [LICENSE](LICENSE). Third-party licences: [public/THIRD_PARTY_LICENSES.txt](public/THIRD_PARTY_LICENSES.txt).

PowerPoint is a trademark of Microsoft Corporation. Opendeck is an independent project and is not affiliated with or endorsed by Microsoft.
