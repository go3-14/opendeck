// Optional host access: the service worker can only fetch a downloaded presentation or
// a linked PDF from its address if the user has granted access to websites. It is asked
// for here, from the settings, instead of at install time. Two settings say what the
// access is used for; public/background.js reads the same storage keys.

const ALL_SITES = { origins: ['<all_urls>'] }
const DOWNLOADS_KEY = 'openDownloads'
const WORD_DOWNLOADS_KEY = 'openWordDownloads'
const PDF_LINKS_KEY = 'openPdfLinks'

const api = typeof chrome !== 'undefined' ? chrome.permissions : undefined

/** False when the page is not running as an extension (for example the dev server). */
export const permissionsSupported = !!api

/** Firefox has no "Allow access to file URLs" switch, so its settings do not mention one. */
export const isFirefox = !!api && chrome.runtime.getURL('').startsWith('moz-extension:')

export interface Takeover {
  /** Which sites the browser lets the extension read: the user may allow only some. */
  access: 'all' | 'some' | 'none'
  /** Downloaded presentations and PDFs open here. */
  downloads: boolean
  /** Downloaded Word files open here. Off unless chosen. */
  wordDownloads: boolean
  /** Links to .pdf files open here instead of in the browser's own PDF viewer. */
  pdfLinks: boolean
}

export type Feature = 'downloads' | 'wordDownloads' | 'pdfLinks'

/** What is in effect now: without access, neither setting does anything. */
export async function readTakeover(): Promise<Takeover> {
  if (!api) return { access: 'none', downloads: false, wordDownloads: false, pdfLinks: false }
  const [all, { origins = [] }, stored] = await Promise.all([
    api.contains(ALL_SITES),
    api.getAll(),
    chrome.storage.local.get([DOWNLOADS_KEY, WORD_DOWNLOADS_KEY, PDF_LINKS_KEY]),
  ])
  const access = all ? 'all' : origins.length ? 'some' : 'none'
  return {
    access,
    downloads: access !== 'none' && stored[DOWNLOADS_KEY] === true,
    wordDownloads: access !== 'none' && stored[WORD_DOWNLOADS_KEY] === true,
    pdfLinks: access !== 'none' && stored[PDF_LINKS_KEY] === true,
  }
}

/** Must be called directly from a click handler (the browser requires a user gesture). */
export const requestAllSites = (): Promise<boolean> => (api ? api.request(ALL_SITES) : Promise.resolve(false))

/** Calls `changed` when a setting or the access changes, here or elsewhere. Returns the unsubscribe. */
export function watchTakeover(changed: () => void): () => void {
  if (!api) return () => {}
  chrome.storage.local.onChanged.addListener(changed)
  api.onAdded.addListener(changed)
  api.onRemoved.addListener(changed)
  return () => {
    chrome.storage.local.onChanged.removeListener(changed)
    api.onAdded.removeListener(changed)
    api.onRemoved.removeListener(changed)
  }
}

/**
 * Turns one setting on or off, asking for access when there is none and giving it back
 * when both are off. Must be called directly from a click handler.
 */
export function setTakeover(current: Takeover, feature: Feature, on: boolean): Promise<void> {
  const keys = { downloads: DOWNLOADS_KEY, wordDownloads: WORD_DOWNLOADS_KEY, pdfLinks: PDF_LINKS_KEY }
  // With access, only this setting is written: the page may be older than the other ones.
  // Without it, all are, so that granting it turns on only what was asked for.
  const changes = current.access === 'none'
    ? { [DOWNLOADS_KEY]: false, [WORD_DOWNLOADS_KEY]: false, [PDF_LINKS_KEY]: false, [keys[feature]]: on }
    : { [keys[feature]]: on }
  const allowed = on && current.access === 'none' ? requestAllSites() : Promise.resolve(true)
  return allowed.then(async (ok) => {
    if (!ok || !api) return
    await chrome.storage.local.set(changes)
    if (on) return
    const now = await readTakeover()
    if (now.downloads || now.wordDownloads || now.pdfLinks) return
    const { origins = [] } = await api.getAll()
    // Access the browser will not give back stays; both settings are off either way.
    if (origins.length) await api.remove({ origins }).catch(() => false)
  })
}
