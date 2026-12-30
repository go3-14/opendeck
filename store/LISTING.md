# Store listing

Everything to paste into the Chrome Web Store developer dashboard (and Microsoft Edge Add-ons, which asks for the same information). Images are in `screenshots/` and `promo/`; the upload zip comes from `npm run package`.

## Basics

| Field | Value |
| --- | --- |
| Name | Opendeck |
| Summary (132 characters max) | View PowerPoint and PDF files, and edit Word documents. Free and open source, with a slideshow. Files never leave your device. |
| Category | Productivity |
| Language | English |
| Icon | `public/icons/icon128.png` (also in the zip) |
| Homepage URL | https://github.com/go3-14/opendeck |
| Support URL | https://github.com/go3-14/opendeck/issues |
| Privacy policy URL | https://github.com/go3-14/opendeck/blob/master/PRIVACY.md |

## Description

```text
Opendeck opens PowerPoint presentations, Word documents and PDF files right in your browser, and lets you edit and save Word documents. No upload, no account, no server: your files are read, edited and drawn on your own computer.

OPEN FILES YOUR WAY
• Click the toolbar icon, choose a file, or drop it on the page
• Right-click a presentation, Word or PDF link and choose "Open in Opendeck"
• Optional: open presentations, Word documents and PDFs you download, or links to .pdf files, straight in the viewer (turn it off any time to get the browser's own PDF viewer back)
• Recent files are one click away
• Supports .pptx, .ppsx, .potx, macro-enabled variants, .docx, .docm, .dotx, .dotm and .pdf

WORD DOCUMENTS
• Read, edit and save everyday documents: text, styles, lists, tables, pictures, headers and footers
• Save writes back to the file you chose in Chrome and Edge; in Firefox each save downloads a copy
• Unsaved changes are kept on your device until you save or discard them
• Macros are never run; comments and tracked changes are kept in the file but cannot be edited
• Built for everyday documents, not a full replacement for Word

VIEW AND FIND
• Fits the slide to your window; zoom when you need to
• Slide list with thumbnails; scroll the mouse wheel to change slides
• Dark mode with colour-inverted slides (switch Auto, Light or Dark, and turn inversion off if you like)
• Select and copy text straight from a slide or PDF page
• Search slide text, tables and speaker notes (Ctrl+F)

PRESENT
• Full-screen slideshow that plays animation builds and slide transitions
• Speaker view with notes, the next slide and a timer
• Laser pointer, pen, slide grid, black and white screens, jump to any slide

USE THE CONTENT
• Copy a slide as an image or as text
• Copy a text outline of the whole presentation, notes included
• Download the original file you opened
• Export a presentation as a PDF file (every page keeps its slide's size and orientation)
• Print, or export every slide as PNG images

WHAT IT DRAWS
Text with master and layout styles, shapes, pictures, tables with table styles, charts (column, bar, line, area, pie, doughnut), and SmartArt. Word pages with their text, tables, pictures and common charts. Rare content it cannot draw is clearly marked instead of silently dropped.

PRIVATE BY DESIGN
• Nothing is uploaded and nothing is tracked
• Access to websites is optional and off until you allow it, in Settings or when you first use "Open in Opendeck" on a link; it is used only to fetch the presentation, PDF or Word file you download, right-click or open
• Editing and saving Word documents make no network request, and macros in them never run
• Downloads from the web are never cancelled: the viewer opens a copy and the file stays in your downloads
• Does not run in private windows
• Recent files (the last five) stay in your browser and can be cleared at any time
• Word recovery copies stay on your device and are deleted when you save or discard them, or the first time you open Opendeck after 30 days

Open source (MIT): https://github.com/go3-14/opendeck

PowerPoint is a trademark of Microsoft Corporation. Opendeck is an independent project and is not affiliated with or endorsed by Microsoft.
```

## Single purpose

> Open and edit office documents (PowerPoint presentations and Word documents) and view PDF files, all on the user's device. Every feature (opening, editing, saving, searching, presenting, copying, printing) serves that one purpose.

## Permission justifications

| Permission | Justification to paste |
| --- | --- |
| `downloads` | Detects when a PowerPoint, PDF or Word file starts downloading so a copy can be opened in the viewer. The browser's download is left to finish, so the user always keeps the file. Only when the file is opened from the user's own computer is the duplicate copy into the Downloads folder cancelled. |
| `contextMenus` | Adds the single "Open in Opendeck" item when the user right-clicks a link to a presentation or PDF file. |
| `declarativeNetRequestWithHostAccess` | A redirect rule, active only while the user has turned on "Open PDF links in Opendeck" (off by default): a page load (GET) of a .pdf address opens in the extension's viewer instead of the browser's PDF viewer. The rule only rewrites the address of the page being opened; it does not read or change any page content, it applies only to sites the user granted access to, and it is removed when the user turns the option off or takes the access away. |
| `notifications` | Tells the user when a file could not be opened, and (once per browser session) how to turn on opening downloads. |
| `storage` | Keeps the user's settings in `storage.local`, and uses `storage.session` (memory only, cleared when the browser closes) to remember downloads that are still waiting for their file name and whether the notice above was shown, because the browser stops the idle service worker. |
| Host access (`optional_host_permissions`, `<all_urls>`) | Optional, never requested at install. When the user turns on one of the three options in Settings ("Open downloaded presentations and PDFs", "Open downloaded Word files", "Open PDF links in Opendeck") or chooses "Open in Opendeck" on a link (which asks for that site only), the extension fetches the specific presentation, PDF or Word file the user just downloaded, right-clicked or opened as a .pdf address, so it can be shown. The request carries the site's cookies, as the browser's own request does, so files that need a sign-in open too. The address can be on any website, which is why all sites are requested. It is not used to read or modify web pages, and it can be turned off at any time. |

**Remote code:** No. All code ships in the package.

**Data usage:** the extension does not collect, transmit or sell any user data. Leave every data-collection box unchecked and tick the three certifications (no sale of data, no use unrelated to the single purpose, no use for creditworthiness or lending).

## Instructions for reviewers

```text
No account or login is needed.

1. Install and open the extension: a Settings page opens on first install. (Optional features need the two checkboxes there; everything else works without them.)
2. Click the toolbar icon, choose "Choose file", and select store/sample/Quarterly Business Review.pptx from the source repository (https://github.com/go3-14/opendeck/tree/master/store/sample), or any .pptx file.
3. Use the slide list, Search (Ctrl+F, try "growth"), and the More menu (copy, print, export). For Word: open any .docx file (or choose New Word document on the start screen), choose Edit, type, and press Ctrl+S. Chrome and Edge ask where to save; Firefox downloads a copy.
4. Click Present (or press F5) for the slideshow; press S for the speaker view, ? for all shortcuts, Esc to leave.
5. Optional features: in Settings check "Open downloaded presentations and PDFs", then click a link to any .pptx file on the web; it downloads as usual and also opens in the viewer. "Open downloaded Word files" does the same for .docx files and is a separate setting. Check "Open PDF links in Opendeck", and a link to a .pdf file opens in the viewer instead of the browser's PDF viewer. Right-clicking such a link also offers "Open in Opendeck".

The extension sends no data anywhere. Only after the user grants the optional access does it fetch files: a presentation, PDF or Word file the user downloads, right-clicks or opens as a .pdf address. Word documents are edited and saved on the device, with no network request. It does not run in private windows.
```

## Screenshots (1280 x 800)

Upload in this order and add the captions if the dashboard asks for them.

| File | Caption |
| --- | --- |
| `screenshots/1-view.jpg` | Fits every slide to your window, with a slide list and charts drawn from the file |
| `screenshots/2-search.jpg` | Search slide text, tables and speaker notes |
| `screenshots/3-more-menu.jpg` | Copy a slide as an image or text, download the original, export as PDF, print, export PNGs |
| `screenshots/4-dark.jpg` | Dark mode inverts slide colours; pictures stay as they are |
| `screenshots/5-speaker-view.jpg` | Full-screen slideshow with speaker notes, next slide and a timer |
| `screenshots/6-word.jpg` | Edit a Word document and save it back to the file |

Promotional images: `promo/small-tile.jpg` (440 x 280) and `promo/marquee.jpg` (1400 x 560).
