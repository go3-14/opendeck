// background.js — Opendeck Extension Service Worker

'use strict';

// ─── Constants ────────────────────────────────────────────────────────────────
const VIEWER_URL = chrome.runtime.getURL('viewer.html');
const IDB_DB_NAME = 'pptx_viewer';
const IDB_STORE_NAME = 'pptx_store';
// OOXML presentations: presentation, slideshow and template files (and their macro-enabled variants).
// PDFs are handled too (rendered with pdf.js in the viewer).
const PRESENTATION_EXTENSIONS = ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'pdf'];
// Word documents and templates (and their macro-enabled variants), opened in the viewer's editor.
const WORD_EXTENSIONS = ['docx', 'docm', 'dotx', 'dotm'];
const EXTENSION_RE = new RegExp(`\\.(${[...PRESENTATION_EXTENSIONS, ...WORD_EXTENSIONS].join('|')})$`, 'i');
// Media types of the same files, with the extension each one stands for.
const MIME_EXTENSIONS = {
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow': 'ppsx',
  'application/vnd.openxmlformats-officedocument.presentationml.template': 'potx',
  'application/vnd.ms-powerpoint.presentation.macroenabled.12': 'pptm',
  'application/vnd.ms-powerpoint.slideshow.macroenabled.12': 'ppsm',
  'application/vnd.ms-powerpoint.template.macroenabled.12': 'potm',
  'application/pdf': 'pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template': 'dotx',
  'application/vnd.ms-word.document.macroenabled.12': 'docm',
  'application/vnd.ms-word.template.macroenabled.12': 'dotm',
};
const DOCUMENT_MIMES = new Set(Object.keys(MIME_EXTENSIONS));
/** 'word' for Word files, 'deck' for presentations and PDFs: each kind has its own setting. */
const familyOfExt = (ext) => (WORD_EXTENSIONS.includes(ext.toLowerCase()) ? 'word' : 'deck');
const familyOfName = (name) => {
  const match = EXTENSION_RE.exec(name || '');
  return match ? familyOfExt(match[1]) : null;
};
const STALE_HANDOFF_MS = 60 * 60 * 1000; // 1 hour

// Access to websites is optional: the user turns it on in the viewer's settings, and the
// browser may limit it to some sites.
const hasSomeAccess = async () => ((await chrome.permissions.getAll()).origins || []).length > 0;

/** The match pattern that covers an address. It has no port, which Firefox does not allow. */
function originPattern(url) {
  const { protocol, hostname } = new URL(url);
  return protocol === 'file:' ? 'file:///*' : `${protocol}//${hostname}/*`;
}

/** Whether the address may be fetched. */
async function canFetch(url) {
  // Local files also need "Allow access to file URLs"; the fetch itself says whether that is on.
  if (/^file:/i.test(url)) return hasSomeAccess();
  return chrome.permissions.contains({ origins: [originPattern(url)] });
}

/**
 * True for a Firefox container. A container has its own cookies, but a fetch from here
 * sends the default ones, so it could get another account's file.
 */
const inContainer = (cookieStoreId) => !!cookieStoreId && cookieStoreId !== 'firefox-default';

// ─── Settings ─────────────────────────────────────────────────────────────────
// Set on the settings page (src/lib/permissions.ts). Each takes effect only with access.
const DOWNLOADS_KEY = 'openDownloads'; // open downloaded presentations and PDFs
const WORD_DOWNLOADS_KEY = 'openWordDownloads'; // open downloaded Word files (off unless chosen)
const PDF_LINKS_KEY = 'openPdfLinks'; // open links to .pdf files here (off unless chosen)
const setting = async (key) => (await chrome.storage.local.get(key))[key];

// Versions before these settings had one switch: whoever had it on keeps their downloads
// opening here. PDF links and Word files stay off until chosen.
chrome.runtime.onInstalled.addListener(async ({ reason }) => {
  // A new install has nothing to carry over. null (not chosen yet) keeps a later update
  // from taking access given for one right-clicked link as the old switch being on.
  if (reason === 'install') {
    await chrome.storage.local.set({ [DOWNLOADS_KEY]: null, [WORD_DOWNLOADS_KEY]: null });
  }
  if (reason !== 'update') return;
  if ((await setting(DOWNLOADS_KEY)) === undefined && (await hasSomeAccess())) {
    await chrome.storage.local.set({ [DOWNLOADS_KEY]: true });
  }
});

const SETTINGS_URL = `${VIEWER_URL}?mode=manual&settings=1`;

// ─── State that outlives the worker ──────────────────────────────────────────
// The browser stops an idle worker and starts a fresh one for the next event, so
// anything that must last for the browser session is kept in storage.session
// (memory only, cleared when the browser closes). The in-memory copies cover
// events that arrive before a storage write has finished.
const session = chrome.storage.session;
const NOTIFIED_KEY = 'notifiedNoAccess';
const undecidedKey = (id) => `undecided:${id}`;
let notifiedNoAccess = false;

/** Tells the user (once per browser session) how to allow opening downloads. */
async function notifyNeedsAccess() {
  if (notifiedNoAccess) return;
  notifiedNoAccess = true;
  if ((await session.get(NOTIFIED_KEY))[NOTIFIED_KEY]) return;
  await session.set({ [NOTIFIED_KEY]: true });
  chrome.notifications.create('pptx-needs-access', {
    type: 'basic',
    iconUrl: chrome.runtime.getURL('icons/icon128.png'),
    title: 'Opendeck — one more step',
    message: 'Click here to allow opening downloaded documents in the viewer. The file downloads normally until then.',
    priority: 1,
  });
}

chrome.notifications.onClicked.addListener((id) => {
  if (id === 'pptx-needs-access' || id.startsWith('pptx-other-site-')) {
    chrome.tabs.create({ url: SETTINGS_URL });
    chrome.notifications.clear(id);
  }
});

// First install: show the settings so access can be granted right away.
chrome.runtime.onInstalled.addListener((details) => {
  if (details.reason === 'install') chrome.tabs.create({ url: SETTINGS_URL });
});

// ─── Take over links to .pdf files ───────────────────────────────────────────
// With "Open PDF links" on and website access granted, opening a URL that ends in .pdf
// is redirected to the viewer, which fetches and draws the file. The redirect rule is
// removed again when either goes, which restores the browser's own viewer. With access
// to some sites only, the browser applies the rule to those sites.
const PDF_RULE_ID = 1; // web addresses
const LOCAL_PDF_RULE_ID = 2; // files on the computer

/** A rule that sends .pdf addresses matching the scheme pattern to the viewer. */
function pdfRule(id, schemes, extraCondition) {
  return {
    id,
    priority: 1,
    action: { type: 'redirect', redirect: { regexSubstitution: VIEWER_URL + '?mode=url&src=\\1' } },
    condition: {
      regexFilter: `^((?:${schemes})://[^?#]*\\.pdf(?:\\?[^#]*)?)(?:#.*)?$`,
      isUrlFilterCaseSensitive: false,
      resourceTypes: ['main_frame'],
      ...extraCondition,
    },
  };
}

async function applyPdfRule() {
  try {
    const enabled = (await setting(PDF_LINKS_KEY)) === true && (await hasSomeAccess());
    await chrome.declarativeNetRequest.updateDynamicRules({
      removeRuleIds: [PDF_RULE_ID, LOCAL_PDF_RULE_ID],
      addRules: enabled
        ? [
            // Only plain page loads: a form sent to a .pdf address goes to the site as usual.
            pdfRule(PDF_RULE_ID, 'https?', { requestMethods: ['get'] }),
            // PDFs opened from the computer (with "Allow access to file URLs" on). These
            // requests have no HTTP method, so they get a rule of their own.
            pdfRule(LOCAL_PDF_RULE_ID, 'file'),
          ]
        : [],
    });
  } catch (err) {
    console.warn('[Opendeck] Could not update the PDF rule:', err);
  }
}

// One at a time, so a slower earlier run cannot overwrite the result of a later one.
let syncing = Promise.resolve();
const syncPdfRule = () => { syncing = syncing.then(applyPdfRule); };

chrome.storage.onChanged.addListener((changes, area) => {
  if (area === 'local' && PDF_LINKS_KEY in changes) syncPdfRule();
});
chrome.runtime.onInstalled.addListener(syncPdfRule);
chrome.runtime.onStartup.addListener(syncPdfRule);
chrome.permissions.onAdded.addListener(syncPdfRule);
chrome.permissions.onRemoved.addListener(syncPdfRule);

// Each download is handled at most once. Two events for the same download can
// arrive close together (a name and a media type, say), and the worker may have
// restarted in between, so the claim is kept both in memory, taken before any
// await, and in storage.session.
const claimedIds = new Set();
const claimedKey = (id) => `claimed:${id}`;

/** Resolves to true for the first caller only, in this worker and across restarts. */
function claimDownload(id) {
  if (claimedIds.has(id)) return Promise.resolve(false);
  claimedIds.add(id); // synchronous: a second caller in this worker stops above
  const key = claimedKey(id);
  return session.get(key).then(async (stored) => {
    if (stored[key]) return false;
    await session.set({ [key]: true });
    return true;
  }).catch(() => true); // storage failed: the claim in memory still holds
}
// Downloads that had no file name yet at onCreated time.
const undecidedIds = new Set();

async function markUndecided(id) {
  undecidedIds.add(id);
  await session.set({ [undecidedKey(id)]: true });
}

async function isMarkedUndecided(id) {
  if (undecidedIds.has(id)) return true;
  return !!(await session.get(undecidedKey(id)))[undecidedKey(id)];
}

async function forgetUndecided(id) {
  undecidedIds.delete(id);
  await session.remove(undecidedKey(id));
}

// ─── Toolbar icon click → manual mode ────────────────────────────────────────
chrome.action.onClicked.addListener(() => {
  chrome.tabs.create({ url: `${VIEWER_URL}?mode=manual` });
});

// ─── PPTX detection ──────────────────────────────────────────────────────────
/** The kind ('word' or 'deck') that the address's file name says, or null. */
function familyOfUrl(url) {
  if (!url) return null;
  try {
    return familyOfName(new URL(url).pathname);
  } catch {
    return null;
  }
}

/**
 * The kind a download is taken to be, from its name, then its media type, then its address.
 * Only a first guess: the file name chosen once the bytes are in has the last word.
 */
function familyOfItem(item) {
  const mimeExt = mimeExtension(item.mime);
  return familyOfName(item.filename)
    || (mimeExt ? familyOfExt(mimeExt) : null)
    || familyOfUrl(item.finalUrl) || familyOfUrl(item.url);
}

/** The extension a media type stands for, or undefined. */
const mimeExtension = (type) => MIME_EXTENSIONS[(type || '').split(';')[0].trim().toLowerCase()];

function isSupportedDocument(item) {
  return familyOfItem(item) !== null;
}

/**
 * True while the browser has not chosen a file name yet. A media type alone does
 * not settle it: files are often sent as application/octet-stream, and then only
 * the name (from Content-Disposition, filled in later) says what they are.
 */
function isUndecided(item) {
  return !item.filename;
}

/**
 * The service worker can re-fetch network URLs, and local files when the user
 * has turned on "Allow access to file URLs" for the extension (otherwise the
 * fetch fails and the normal download carries on).
 */
function isFetchable(url) {
  return /^(https?|file):\/\//i.test(url || '');
}

/** The last part of a path, without folders. */
const baseName = (path) => (path || '').split(/[\\/]/).pop().trim();

function nameFromUrl(url) {
  try {
    return baseName(decodeURIComponent(new URL(url).pathname));
  } catch {
    return '';
  }
}

/** The file name a server gave in its Content-Disposition header, or ''. */
function nameFromDisposition(header) {
  if (!header) return '';
  // RFC 6266: filename*=charset'lang'percent-encoded takes precedence over filename=.
  const extended = /filename\*\s*=\s*[^']*'[^']*'([^;]+)/i.exec(header);
  if (extended) {
    try {
      return baseName(decodeURIComponent(extended[1].trim().replace(/^"(.*)"$/, '$1')));
    } catch {
      // Malformed encoding: fall back to the plain parameter.
    }
  }
  const plain = /filename\s*=\s*(?:"((?:\\.|[^"\\])*)"|([^;]+))/i.exec(header);
  if (!plain) return '';
  return baseName(plain[1] !== undefined ? plain[1].replace(/\\(.)/g, '$1') : plain[2]);
}

/**
 * Picks the file name to show, from the candidates in order of trust. The first
 * one with a known extension wins (null if it promises a different kind of file
 * than the bytes are). Without any, the first name gets the extension of the media
 * type or, for a ZIP, the one zipKind() finds in the package (null when it is no
 * document at all).
 */
function chooseName(candidates, fromMime, kind, zipKind) {
  const names = candidates.filter(Boolean);
  const named = names.find((n) => EXTENSION_RE.test(n));
  if (named) return nameFitsKind(named, kind) ? named : null;
  let ext = null;
  if (kind === 'pdf') ext = 'pdf';
  else if (fromMime && fromMime !== 'pdf') ext = fromMime;
  else ext = zipKind();
  return ext ? `${names[0] || 'document'}.${ext}` : null;
}

// ─── ZIP directory ───────────────────────────────────────────────────────────
// Word and PowerPoint files are both ZIP packages. The names of their parts are listed at
// the end of the file (the central directory), so the kind can be read without unpacking.
// Damaged or cut-off input gives no names; it never throws.
const EOCD_SIGNATURE = 0x06054b50; // end of central directory record
const CENTRAL_SIGNATURE = 0x02014b50; // one entry of the central directory
const EOCD_SIZE = 22; // the record without its comment
const MAX_COMMENT = 0xffff; // a ZIP comment is at most this long

/** The part names listed in a ZIP file's central directory, or [] when it cannot be read. */
function zipEntryNames(buffer) {
  try {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);
    const lowest = Math.max(0, bytes.length - EOCD_SIZE - MAX_COMMENT);
    // Searched from the end: the record is last, unless a comment contains the signature.
    for (let at = bytes.length - EOCD_SIZE; at >= lowest; at--) {
      if (view.getUint32(at, true) !== EOCD_SIGNATURE) continue;
      const count = view.getUint16(at + 10, true);
      const size = view.getUint32(at + 12, true);
      const offset = view.getUint32(at + 16, true);
      if (count === 0xffff || offset === 0xffffffff) return []; // ZIP64 is not needed here
      if (offset + size > at) continue; // this is not the real record
      const names = readCentralDirectory(view, bytes, offset, count, at);
      if (names) return names;
    }
    return [];
  } catch {
    return [];
  }
}

/** The names of `count` entries between `start` and `end`, or null if they do not fit there. */
function readCentralDirectory(view, bytes, start, count, end) {
  const names = [];
  const decoder = new TextDecoder();
  let at = start;
  for (let i = 0; i < count; i++) {
    if (at + 46 > end || view.getUint32(at, true) !== CENTRAL_SIGNATURE) return null;
    const nameEnd = at + 46 + view.getUint16(at + 28, true);
    const next = nameEnd + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
    if (nameEnd > end) return null;
    names.push(decoder.decode(bytes.subarray(at + 46, nameEnd)));
    at = next;
  }
  return names;
}

/** 'docx' when the ZIP has Word parts, 'pptx' when it has presentation parts, otherwise null. */
function zipDocumentKind(buffer) {
  const names = zipEntryNames(buffer);
  if (names.some((n) => n.startsWith('word/'))) return 'docx';
  if (names.some((n) => n.startsWith('ppt/'))) return 'pptx';
  return null;
}

// ─── Download interception ────────────────────────────────────────────────────
// The browser's own download is never cancelled for a web address, so the user
// keeps the file whatever happens in the viewer.
chrome.downloads.onCreated.addListener((item) => {
  // Downloads in private windows are left to the browser. The manifest already keeps
  // the extension out of them; this guards against a browser that still reports them.
  if (item.incognito) return;
  if (isSupportedDocument(item)) {
    handlePptxDownload(item);
  } else if (isUndecided(item)) {
    markUndecided(item.id).catch((err) => console.warn('[Opendeck] Could not remember a download:', err));
  }
});

// The name and media type are often filled in only after onCreated. A download
// stays undecided until it has a name, or until it ends without one.
chrome.downloads.onChanged.addListener(async (delta) => {
  if (!delta.filename && !delta.mime && !delta.state) return;
  try {
    if (!(await isMarkedUndecided(delta.id))) return;
    const [item] = await chrome.downloads.search({ id: delta.id });
    if (!item || item.incognito) {
      await forgetUndecided(delta.id);
    } else if (isSupportedDocument(item)) {
      await forgetUndecided(delta.id);
      handlePptxDownload(item);
    } else if (!isUndecided(item) || item.state !== 'in_progress') {
      await forgetUndecided(delta.id);
    }
  } catch (err) {
    console.error('[Opendeck] Could not look up download:', err);
  }
});

chrome.downloads.onErased.addListener((id) => {
  forgetUndecided(id).catch(() => {});
  claimedIds.delete(id);
  session.remove(claimedKey(id)).catch(() => {});
});

// ─── IndexedDB helpers ────────────────────────────────────────────────────────
function openIdb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_DB_NAME, 1);
    req.onupgradeneeded = (e) => e.target.result.createObjectStore(IDB_STORE_NAME);
    req.onsuccess = (e) => resolve(e.target.result);
    req.onerror = (e) => reject(e.target.error);
  });
}

function writeIdb(db, key, value) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(IDB_STORE_NAME, 'readwrite');
    tx.objectStore(IDB_STORE_NAME).put(value, key);
    tx.oncomplete = resolve;
    tx.onerror = (e) => reject(e.target.error);
    tx.onabort = (e) => reject(e.target.error);
  });
}

/** Removes handoff records the viewer never consumed (e.g. tab closed early). */
async function sweepStaleHandoffs() {
  try {
    const db = await openIdb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE_NAME, 'readwrite');
      const req = tx.objectStore(IDB_STORE_NAME).openCursor();
      req.onsuccess = (e) => {
        const cursor = e.target.result;
        if (!cursor) return;
        const ts = cursor.value?.timestamp;
        if (typeof ts !== 'number' || Date.now() - ts > STALE_HANDOFF_MS) cursor.delete();
        cursor.continue();
      };
      tx.oncomplete = resolve;
      tx.onerror = (e) => reject(e.target.error);
    });
    db.close();
  } catch (err) {
    console.warn('[Opendeck] Handoff sweep failed:', err);
  }
}

// Every time the worker starts (the browser stops it when idle), not only at
// browser start-up, so no copy outlives the hour by much.
sweepStaleHandoffs();

// ─── Fetch + store ────────────────────────────────────────────────────────────
/** Thrown when the fetched bytes are not a document (a web page, say). */
class NotADocumentError extends Error {}

const startsWith = (bytes, at, signature) => signature.every((b, i) => bytes[at + i] === b);
const ZIP_SIGNATURE = [0x50, 0x4b, 0x03, 0x04]; // "PK\3\4": presentations are ZIP packages
const PDF_SIGNATURE = [0x25, 0x50, 0x44, 0x46, 0x2d]; // "%PDF-"

/** 'zip' or 'pdf' when the bytes start like one, otherwise null. */
function documentKind(buffer) {
  const bytes = new Uint8Array(buffer, 0, Math.min(buffer.byteLength, 1024));
  if (startsWith(bytes, 0, ZIP_SIGNATURE)) return 'zip';
  // PDF readers accept a header that follows a few stray bytes, so look a little further in.
  for (let i = 0; i + PDF_SIGNATURE.length <= bytes.length; i++) {
    if (startsWith(bytes, i, PDF_SIGNATURE)) return 'pdf';
  }
  return null;
}

/** True when the name's extension promises the kind of file the bytes are. */
function nameFitsKind(name, kind) {
  const ext = (name.match(EXTENSION_RE) || [])[1];
  return !ext || (ext.toLowerCase() === 'pdf') === (kind === 'pdf');
}

/**
 * Fetches the file and keeps it in IndexedDB for the viewer, which gets only an
 * opaque key in its address. Throws NotADocumentError, and stores nothing, when
 * the bytes are not a document. Resolves to null, and stores nothing, when
 * `accepts(kind)` says no to the kind the file name gives ('word' or 'deck').
 *
 * The name comes from the server's Content-Disposition header when it sends one,
 * then from `names` (in order; a function is called once the bytes are in), so a file
 * found by its media type alone keeps its real name and extension (a .ppsx then opens
 * as a slideshow).
 */
async function fetchAndStore(url, names = [], mime = '', credentials = 'include', accepts = () => true) {
  const response = await fetch(url, { credentials });
  if (!response.ok) throw new Error(`Fetch failed: ${response.status} ${response.statusText}`);

  const bytes = await response.arrayBuffer();
  const kind = documentKind(bytes);
  const filename = kind && chooseName(
    [nameFromDisposition(response.headers.get('content-disposition')), ...(typeof names === 'function' ? await names() : names)],
    mimeExtension(response.headers.get('content-type')) || mimeExtension(mime),
    kind,
    () => zipDocumentKind(bytes),
  );
  if (!filename) throw new NotADocumentError(`Not a document: ${url}`);
  if (!accepts(familyOfName(filename))) return null;

  const handoffId = crypto.randomUUID();
  const db = await openIdb();
  try {
    await writeIdb(db, handoffId, { filename, bytes, timestamp: Date.now() });
  } finally {
    db.close();
  }
  return handoffId;
}

/**
 * Opening a file from the computer makes the browser copy it into Downloads. The
 * original stays where it was, so that copy is cancelled. A copy that already
 * finished is left alone; only the cancelled entry is removed from the list.
 */
async function dropLocalCopy(id) {
  try {
    await chrome.downloads.cancel(id);
    const [after] = await chrome.downloads.search({ id });
    if (after && after.state === 'interrupted') await chrome.downloads.erase({ id });
  } catch (err) {
    console.warn('[Opendeck] Could not cancel the copy of a local file:', err);
  }
}

// ─── Main handler ─────────────────────────────────────────────────────────────
// The browser's own download always carries on: the viewer opens a copy of the
// file, so nothing is lost if the viewer fails or the file turns out not to be
// a presentation. Only downloads of files already on the computer are cancelled.
async function handlePptxDownload(item) {
  if (item.incognito) return;
  // Claimed before the first await, so a second event for this download stops here.
  const claimed = claimDownload(item.id);
  const url = item.finalUrl || item.url;
  try {
    if (!(await claimed)) return;
    if (!isFetchable(url)) {
      // blob:/data: URLs can't be re-fetched from the service worker.
      console.warn('[Opendeck] Not opening a download with an unsupported URL:', url);
      return;
    }
    // Not opened, because a fetch from here could get another account's file.
    if (!/^file:/i.test(url) && inContainer(item.cookieStoreId)) return;
    const [deckSetting, wordSetting] = await Promise.all([setting(DOWNLOADS_KEY), setting(WORD_DOWNLOADS_KEY)]);
    // Each kind has its own switch; only true turns it on.
    const on = { deck: deckSetting === true, word: wordSetting === true };
    const family = familyOfItem(item);
    // Word is off unless chosen: nothing at all happens, not even a notice.
    if (family === 'word' && !on.word) return;
    if (family === 'deck' && deckSetting === false) return; // turned off in the settings
    if (!on[family] || !(await hasSomeAccess())) {
      // Not turned on yet: explain how to.
      notifyNeedsAccess();
      return;
    }
    if (!(await canFetch(url))) return; // a site the user did not allow

    // Looked up once the bytes have arrived: by then the browser has usually chosen
    // the file name, even if it had none when the download started.
    const names = () => chrome.downloads.search({ id: item.id })
      .then(([now]) => [baseName(now?.filename), baseName(item.filename), nameFromUrl(url)])
      .catch(() => [baseName(item.filename), nameFromUrl(url)]);
    // The kind the final file name gives must be one that is turned on.
    const handoffId = await fetchAndStore(url, names, item.mime, 'include', (kind) => on[kind]);
    if (!handoffId) return;
    await chrome.tabs.create({
      url: `${VIEWER_URL}?mode=intercepted&handoff=${encodeURIComponent(handoffId)}`,
    });
    // Only now, when the viewer has the file: a local copy is cancelled.
    if (/^file:/i.test(url)) await dropLocalCopy(item.id);
  } catch (err) {
    if (err instanceof NotADocumentError) {
      // Not something the viewer can show: the download is all the user needs.
      console.warn('[Opendeck]', err.message);
      return;
    }
    console.error('[Opendeck] Could not open download:', err);
    chrome.notifications.create(`pptx-error-${item.id}`, {
      type: 'basic',
      iconUrl: chrome.runtime.getURL('icons/icon128.png'),
      title: 'Opendeck — Could not open file',
      message: /^file:/i.test(url)
        ? 'To open local files directly, turn on "Allow access to file URLs" for this extension. The file will download normally.'
        : 'The file is still in your downloads. You can open it later with the toolbar button.',
      priority: 1,
    });
  }
}

// ─── Right-click a link → "Open in Opendeck" ───────────────────────────────
const MENU_ID = 'open-in-viewer';

// Rebuilt on every install and update, so an updated extension gets the current file types.
chrome.runtime.onInstalled.addListener(() => {
  chrome.contextMenus.removeAll(() => chrome.contextMenus.create({
    id: MENU_ID,
    title: 'Open in Opendeck',
    contexts: ['link'],
    targetUrlPatterns: [...PRESENTATION_EXTENSIONS, ...WORD_EXTENSIONS].flatMap((ext) => [
      `*://*/*.${ext}`, `*://*/*.${ext}?*`, `file:///*.${ext}`,
    ]),
  }));
});

chrome.contextMenus.onClicked.addListener((info, tab) => {
  if (info.menuItemId !== MENU_ID || !info.linkUrl) return;
  const url = info.linkUrl;
  // Asked before any await, while the click still counts: only then does the browser show
  // its prompt. It answers at once when the site is already allowed.
  const asked = chrome.permissions.request({ origins: [originPattern(url)] });
  openLink(url, tab, asked);
});

async function openLink(url, tab, asked) {
  const local = /^file:/i.test(url);
  try {
    if (!(await asked)) return; // the user said no
  } catch (err) {
    console.warn('[Opendeck] Could not ask for access:', err);
    if (!local) { // a local file: let the fetch say whether it can be read
      chrome.tabs.create({ url: SETTINGS_URL });
      return;
    }
  }
  const container = !local && inContainer(tab?.cookieStoreId);
  try {
    // From a container, no cookies are sent rather than another account's.
    const handoffId = await fetchAndStore(url, [nameFromUrl(url)], '', container ? 'omit' : 'include');
    await chrome.tabs.create({
      url: `${VIEWER_URL}?mode=intercepted&handoff=${encodeURIComponent(handoffId)}`,
    });
  } catch (err) {
    console.error('[Opendeck] Could not open link:', err);
    // With only some sites allowed, a link that leads on to another site cannot be fetched.
    const otherSite = !local && !container && !(err instanceof NotADocumentError)
      && !(await chrome.permissions.contains({ origins: ['<all_urls>'] }));
    chrome.notifications.create(`pptx-${otherSite ? 'other-site' : 'link-error'}-${Date.now()}`, {
      type: 'basic',
      iconUrl: chrome.runtime.getURL('icons/icon128.png'),
      title: 'Opendeck — Could not open link',
      message: local
        ? 'Turn on "Allow access to file URLs" for this extension to open local files.'
        : container
          ? 'This file may need your sign-in in this container. Download it and open it with the toolbar button.'
          : err instanceof NotADocumentError
            ? 'The link does not lead to a presentation, document or PDF file.'
            : otherSite
              ? 'The file could not be fetched. It may be on another site: click here to allow all sites.'
              : 'The file could not be fetched.',
      priority: 1,
    });
  }
}
