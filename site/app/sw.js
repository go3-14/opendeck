// Service worker of the web app. The build (vite.app.config.ts) fills in VERSION and
// FILES: every file of the app with the SHA-256 of its content, so after the first visit
// the app works offline and opening a file makes no network request.
//
// Updates are safe: a new version is downloaded into its own cache, all or nothing, while
// the old one keeps serving. Every file must match the hash this worker was built with, so
// a deployment caught half-way (say, a new worker with the previous index.html) is never
// installed; the next visit tries again. A new version takes over only when no window runs
// the old one (no skipWaiting), so a page never mixes files of two versions. Then the old
// cache is deleted.
const VERSION = '__VERSION__'
/** [url relative to this script, hex SHA-256 of its content] */
const FILES = __FILES__
const PREFIX = 'opendeck-app-'
const CACHE = PREFIX + VERSION
/** The app's page; the only address answered with it. */
const PAGE = new URL('./', self.location.href)
const PAGES = new Set([PAGE.pathname, `${PAGE.pathname}index.html`])
/** Downloads at a time while installing. */
const PARALLEL = 8

const hex = (buffer) => Array.from(new Uint8Array(buffer), (b) => b.toString(16).padStart(2, '0')).join('')

async function fetchVerified(cache, url, hash) {
  // 'reload' skips the HTTP cache, which may still hold files of the previous version.
  const response = await fetch(new Request(url, { cache: 'reload' }))
  if (!response.ok) throw new Error(`${url}: ${response.status}`)
  const body = await response.arrayBuffer()
  if (hex(await crypto.subtle.digest('SHA-256', body)) !== hash) throw new Error(`${url} does not match this version`)
  await cache.put(url, new Response(body, { status: response.status, statusText: response.statusText, headers: response.headers }))
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    (async () => {
      const cache = await caches.open(CACHE)
      try {
        const queue = [...FILES]
        const worker = async () => {
          while (queue.length) {
            const [url, hash] = queue.shift()
            await fetchVerified(cache, url, hash)
          }
        }
        await Promise.all(Array.from({ length: PARALLEL }, worker))
      } catch (err) {
        await caches.delete(CACHE) // a partial copy is never used
        throw err
      }
    })(),
  )
})

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k.startsWith(PREFIX) && k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim()),
  )
})

self.addEventListener('fetch', (event) => {
  const { request } = event
  if (request.method !== 'GET') return
  const url = new URL(request.url)
  if (url.origin !== self.location.origin) return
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
