// Service worker of the web app. The build (vite.app.config.ts) fills in VERSION and two
// lists of every file of the app, each with the SHA-256 of its content:
//   FILES       the viewer for presentations and PDFs. Kept on install, so after the first
//               visit those files work offline and opening them makes no network request.
//   WORD_FILES  the Word editor and its fonts, about 19 MB, needed only by the Word screen. Nothing is
//               downloaded for it on the first visit. When the page first asks for one of
//               them, that file is fetched, checked and kept, and answered with; the rest
//               are fetched in the background, so Word works offline after its first use.
//               A file that fails its check or cannot be fetched is not kept, and the
//               request fails like a network error; the next use tries again.
// Updates are safe: a new version is downloaded into its own cache, all or nothing, while
// the old one keeps serving. Every file must match the hash this worker was built with, so
// a deployment caught half-way (say, a new worker with the previous index.html) is never
// installed; the next visit tries again. A new version takes over only when no window runs
// the old one (no skipWaiting), so a page never mixes files of two versions. Then the old
// cache is deleted. When the old cache holds Word files, the new version downloads its
// WORD_FILES during install too, so Word keeps working offline after an update; when it
// does not, the new version downloads none of them.
const VERSION = '__VERSION__'
/** [url relative to this script, hex SHA-256 of its content] */
const FILES = __FILES__
/** The same, for the Word editor: kept when first used, see above. */
const WORD_FILES = __WORD_FILES__
const PREFIX = 'opendeck-app-'
const CACHE = PREFIX + VERSION
/** The app's page; the only address answered with it. */
const PAGE = new URL('./', self.location.href)
const PAGES = new Set([PAGE.pathname, `${PAGE.pathname}index.html`])
/** The Word files by address (pathname), each with its own relative url and hash. */
const WORD = new Map(WORD_FILES.map(([url, hash]) => [new URL(url, self.location.href).pathname, [url, hash]]))
/** Kept with the Word files, so that an update can tell they were used, whatever their names are. */
const WORD_USED = './word-files-kept'
/** Downloads at a time. */
const PARALLEL = 8
/** Word files being downloaded now, by url: a file asked for twice is downloaded once. */
const downloads = new Map()

const hex = (buffer) => Array.from(new Uint8Array(buffer), (b) => b.toString(16).padStart(2, '0')).join('')

async function fetchVerified(cache, url, hash) {
  // 'reload' skips the HTTP cache, which may still hold files of the previous version.
  const response = await fetch(new Request(url, { cache: 'reload' }))
  if (!response.ok) throw new Error(`${url}: ${response.status}`)
  const body = await response.arrayBuffer()
  if (hex(await crypto.subtle.digest('SHA-256', body)) !== hash) throw new Error(`${url} does not match this version`)
  await cache.put(url, new Response(body, { status: response.status, statusText: response.statusText, headers: response.headers }))
}

/**
 * Fetches and keeps a file, once: a second request waits for the first download. The cache is
 * looked at after taking the url's place in `downloads`, because a download may have finished
 * since the caller found the file missing. Whatever is in the cache was checked before.
 */
function fetchOnce(cache, url, hash) {
  if (!downloads.has(url)) {
    const fetchMissing = async () => {
      if (!(await cache.match(url))) await fetchVerified(cache, url, hash)
    }
    downloads.set(url, fetchMissing().finally(() => downloads.delete(url)))
  }
  return downloads.get(url)
}

/** Fetches the listed files, PARALLEL at a time. The first failure stops the others and fails the call. */
async function fetchAll(cache, list) {
  const queue = [...list]
  let failure = null
  const worker = async () => {
    while (queue.length && !failure) {
      const [url, hash] = queue.shift()
      try {
        await fetchOnce(cache, url, hash)
      } catch (err) {
        failure ??= err
      }
    }
  }
  // Waits for the downloads in progress too, so none writes into a cache that is deleted.
  await Promise.all(Array.from({ length: PARALLEL }, worker))
  if (failure) throw failure
}

/** Whether an earlier version of the app, still cached, holds Word files. */
async function usedWordBefore() {
  for (const key of await caches.keys()) {
    if (key.startsWith(PREFIX) && key !== CACHE && await (await caches.open(key)).match(WORD_USED)) return true
  }
  return false
}

/** Answers a request for a Word file, from the cache or after checking a fresh download. */
async function serveWord(path) {
  const [url, hash] = WORD.get(path)
  const cache = await caches.open(CACHE)
  let response = await cache.match(url)
  if (!response) {
    await fetchOnce(cache, url, hash)
    await cache.put(WORD_USED, new Response(''))
    response = await cache.match(url)
    if (!response) throw new Error(`${url} is not kept`)
  }
  return response
}

/** Downloads the Word files that are not kept yet. A failure here is left for the next use. */
async function keepWordFiles() {
  const cache = await caches.open(CACHE)
  const missing = []
  for (const [url, hash] of WORD_FILES) {
    if (!(await cache.match(url))) missing.push([url, hash])
  }
  await fetchAll(cache, missing).catch((err) => console.warn('[Opendeck] Word files are not all kept yet:', err))
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      const cache = await caches.open(CACHE)
      try {
        const word = await usedWordBefore()
        await fetchAll(cache, word ? [...FILES, ...WORD_FILES] : FILES)
        if (word) await cache.put(WORD_USED, new Response(''))
      } catch (err) {
        await caches.delete(CACHE) // a partial copy is never used
        throw err
      }
    })(),
  )
})

/** Deletes the copies of other versions, unless one of them is being installed right now. */
async function dropOldCopies() {
  const others = (await caches.keys()).filter((k) => k.startsWith(PREFIX) && k !== CACHE)
  // Looked at after the names: a newer version whose copy is among them has started by now.
  // Its copy must stay, and what is old is deleted when it takes over.
  const { installing, waiting } = self.registration
  if (!installing && !waiting) await Promise.all(others.map((k) => caches.delete(k)))
}

/** Fetches what is missing from this version's copy, which an older version may have deleted. */
async function completeCopy() {
  const cache = await caches.open(CACHE)
  if ((await cache.keys()).length < FILES.length) await fetchAll(cache, FILES)
}

self.addEventListener('activate', (event) => {
  event.waitUntil(
    completeCopy()
      .catch((err) => console.warn('[Opendeck] The offline copy is not complete:', err))
      .then(dropOldCopies)
      .then(() => self.clients.claim()),
  )
})

self.addEventListener('fetch', (event) => {
  const { request } = event
  if (request.method !== 'GET') return
  const url = new URL(request.url)
  if (url.origin !== self.location.origin) return
  if (WORD.has(url.pathname)) {
    // Answered now; the other Word files are kept after this one, while the worker stays alive.
    const answer = serveWord(url.pathname)
    event.respondWith(answer)
    event.waitUntil(answer.then(keepWordFiles, () => {}))
    return
  }
  event.respondWith(
    caches.open(CACHE).then(async (cache) => {
      // The app's page, whatever its query (which only says what to open).
      if (PAGES.has(url.pathname)) {
        const page = await cache.match(PAGE.href)
        if (page) return page
      }
      return (await cache.match(request, { ignoreSearch: true })) ?? fetch(request)
    }),
  )
})
