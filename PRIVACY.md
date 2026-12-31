# Privacy

Opendeck opens PowerPoint, PDF and Word files, and edits Word files, entirely on your device.

- **No uploads, no servers, no analytics.** Presentations, PDFs and Word documents are read and drawn inside your browser. The extension contains no tracking and never sends your files, or anything about you, anywhere.
- **Files are fetched only when you have asked for it.** Settings has three options, all off until you choose them: "Open downloaded presentations and PDFs", "Open downloaded Word files" and "Open PDF links in Opendeck". The extension requests a file in four cases: a PowerPoint or PDF file starts downloading while the first is on, a Word file starts downloading while "Open downloaded Word files" is on, you open the address of a .pdf file in a tab while the third is on, or you right-click a link and choose "Open in Opendeck" (your browser asks you for access to that site the first time). Each time it requests only that one address: the file being downloaded, the link you right-clicked, or the .pdf address you opened. The Word option is separate from the presentation option, and an update never turns the Word option on. Both download options need the same access to websites. Nothing else is requested. The request includes the cookies your browser holds for that site, as a request from your browser would, so files that need you to be signed in open too. In a Firefox container, a download is left to the browser and not fetched again, and a right-clicked link is fetched without cookies, so another account's file is never shown. A download from the web still finishes as usual, so you always keep the file. When you open a file from your computer, the browser starts copying it into your Downloads folder; once the viewer has read the file, the extension cancels that copy. If the copy had already finished, or the file could not be opened, the copy stays in Downloads.
- **Word documents stay on your device.** Opening, editing and saving a Word file makes no network request. Macros in a document are kept in the file and never run. Pictures and other content that a document loads from the web are never loaded. Saving writes to the file you chose in Chrome or Edge, or, in Firefox, downloads a copy through your browser.
- **Recovery copies of unsaved Word changes stay on this device.** While a Word document has unsaved changes, a copy of it is kept in this browser's local database (`opendeck-recovery`), a few seconds after the last change. The copy is removed when you save, when you choose "Don't save", when you delete it from the recovery prompt, or the first time you open Opendeck after 30 days. If the browser or the tab is closed with unsaved changes, the copy is offered again on the next start. Copies are not kept for documents over 100 MB. A copy is never sent anywhere.
- **Private windows are left alone.** The extension does not run in private (incognito) windows, so nothing you download or open there reaches it.
- **Recent files stay in your browser.** The last files you opened in the viewer, presentations, PDFs and Word documents (up to 5, at most 60 MB each and 200 MB together) are stored in this browser's local database, with their names, sizes, when you opened them and the slide you last viewed, so you can reopen them. They stay until newer files take their place or you delete them, one at a time from the list or all with Settings → Clear recent files. Removing the extension deletes them too.
- **Your choices** of light or dark theme, and that you have closed the welcome card, are kept in this browser too.
- **Nothing is sent unless you follow a link.** Links in a document, and the form opened from More → Report a problem, open only when you click them. Report a problem first shows you the text the GitHub form will be filled in with, which you can change: the Opendeck version, extension or web app, your browser's name and major version, the file's extension and, for a Word file, the kinds of content it holds that are not shown. It never includes a file's name, text, size or address, or your settings. The text goes to GitHub when you press "Open the form on GitHub", and nothing is posted until you submit the form.
- **Temporary copies.** To hand a download or a right-clicked link to the viewer, the extension keeps a copy in the same local database. The viewer deletes it as soon as it reads it. A copy that was never read (for example because the tab was closed at once) is deleted the next time the extension runs after it is an hour old.

## Permissions and why

| Permission | Why |
| --- | --- |
| `downloads` | Notice when a PowerPoint, PDF or Word file starts downloading, so a copy can open in the viewer. The download itself is not stopped, except for a file opened from your computer, which is already on your disk. |
| `contextMenus` | The "Open in Opendeck" item when you right-click a presentation or PDF link. |
| `declarativeNetRequestWithHostAccess` | While "Open PDF links in Opendeck" is on, a redirect rule sends pages with a .pdf address to Opendeck's viewer. It applies only to plain page loads (not forms you submit), only rewrites the address of the page you are opening, works only on sites the extension has access to, and is removed when you turn the option off or take the access away. |
| `notifications` | Tell you when a file could not be opened, or (once per browser session) how to turn on opening downloads. |
| `storage` | Keep your options in this browser. Remember, in memory until the browser closes, which downloads are still waiting for a name and whether that notice was already shown. |
| Access to websites (`<all_urls>`, **optional**) | Fetch the file you downloaded, right-clicked or opened as a .pdf address (for Word files, the one you downloaded or right-clicked). Not requested at install: you grant it from Settings (all sites) or from the right-click item (that site), and can limit or remove it at any time. |

Opening local files by double-clicking needs Chrome's separate "Allow access to file URLs" switch for the extension; the extension never turns that on for you.

## Contact and changes

Questions or concerns: open an issue at <https://github.com/go3-14/opendeck/issues>. If this policy changes, the change is recorded in this file's history on GitHub.

Last updated: 2026-12-31
