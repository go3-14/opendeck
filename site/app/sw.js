// Service worker of the web app. The build (vite.app.config.ts) fills in VERSION and
// FILES: every file of the app, so after the first visit the app works offline and
// opening a file makes no network request.
//
// Updates are safe: a new version is downloaded into its own cache, all or nothing, while
// the old one keeps serving. It takes over only when no window runs the old version (no
// skipWaiting), so a page never mixes files of two versions. Then the old cache is deleted.
const VERSION = '__VERSION__'
const FILES = __FILES__
const PREFIX = 'opendeck-app-'
const CACHE = PREFIX + VERSION

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE).then((cache) =>
      // 'reload' skips the HTTP cache, which may still hold files of the previous version.
      cache.addAll(FILES.map((file) => new Request(file, { cache: 'reload' }))),
    ).catch(async (err) => {
      await caches.delete(CACHE) // a partial copy is never used; the next visit retries
      throw err
    }),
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
      // Every page of the app is the same page; the query only says what to open.
      if (request.mode === 'navigate') {
        const page = await cache.match('./', { ignoreSearch: true })
        if (page) return page
      }
      return (await cache.match(request, { ignoreSearch: true })) ?? fetch(request)
    }),
  )
})
