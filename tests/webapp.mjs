// tests/webapp.mjs
// End-to-end checks of the installable web app (site/app/ -> docs/app/) and of the
// marketing site around it. Serves docs/ the way GitHub Pages does and drives Chrome.
//   npm run site:build && npm run test:webapp
//
// Checks: the app is installable and declares the file types; once installed, a .pptx
// handed to it by the operating system renders; after the first visit it works offline and
// opening a file makes no network request; service worker updates are all or nothing; the
// marketing site is not taken over by the service worker.

import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { chromium } from 'playwright-core'

const root = path.resolve(import.meta.dirname, '..')
const docs = path.join(root, 'docs')
if (!fs.existsSync(path.join(docs, 'index.html'))) {
  console.error('docs/ is missing: run "npm run site:build" first.')
  process.exit(2)
}

// ─── Fixtures ─────────────────────────────────────────────────────────────────

const work = fs.mkdtempSync(path.join(os.tmpdir(), 'opendeck-webapp-'))
const deck = path.join(work, 'rich.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), deck], { stdio: 'pipe' })
const pdf = path.join(work, 'test.pdf')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdf], { stdio: 'pipe' })

// ─── Server (like GitHub Pages: folders serve their index.html) ───────────────

const MIME = {
  '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.json': 'application/json',
  '.webmanifest': 'application/manifest+json', '.png': 'image/png', '.jpg': 'image/jpeg', '.svg': 'image/svg+xml',
  '.woff2': 'font/woff2', '.wasm': 'application/wasm', '.txt': 'text/plain',
}
/** Paths the server was asked for since the last reset. */
let served = []
/** Rewrites docs/app/sw.js before sending it, to stage a new version of the app. */
let swRewrite = null
/** Paths answered with 404, to stage a broken deployment. */
let missing = new Set()
/** Bodies sent instead of a file's own, by path, to stage files left over from an older deployment. */
let stale = new Map()

const server = http.createServer((req, res) => {
  let pathname = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  served.push(pathname)
  if (pathname.endsWith('/')) pathname += 'index.html'
  const file = path.join(docs, pathname)
  if (missing.has(pathname) || !file.startsWith(docs) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
    res.writeHead(404, { 'content-type': 'text/plain' }).end('Not found')
    return
  }
  let body = fs.readFileSync(file)
  if (pathname === '/app/sw.js' && swRewrite) body = swRewrite(body.toString())
  if (stale.has(pathname)) body = stale.get(pathname)
  res.writeHead(200, { 'content-type': MIME[path.extname(file)] || 'application/octet-stream', 'cache-control': 'max-age=600' })
  res.end(body)
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
const origin = `http://127.0.0.1:${server.address().port}`
const appUrl = `${origin}/app/`

// ─── Browser ──────────────────────────────────────────────────────────────────

const executablePath = [
  process.env.CHROME_PATH,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/usr/bin/google-chrome',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
].filter(Boolean).find((p) => fs.existsSync(p))
if (!executablePath) {
  console.error('Chrome not found. Install Google Chrome or set CHROME_PATH.')
  process.exit(2)
}
// A persistent context, so windows the browser opens itself (an installed app) are pages of it.
const context = await chromium.launchPersistentContext(path.join(work, 'profile'), {
  executablePath,
  headless: true,
  viewport: { width: 1200, height: 800 },
})

let failures = 0
const check = (name, ok, detail = '') => {
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${ok || !detail ? '' : `  (${detail})`}`)
  if (!ok) {
    failures++
    if (process.env.GITHUB_ACTIONS) console.log(`::error title=Web app check failed::${name} ${detail}`.replace(/\n/g, ' '))
  }
}
/** Runs one group of checks; an exception fails it instead of stopping the run. */
async function step(name, fn) {
  try {
    await fn()
  } catch (err) {
    check(name, false, String(err?.message || err).split('\n')[0])
  }
}

const IGNORED = [/getImageData/, /requestFullscreen/, /willReadFrequently/]
function watch(page) {
  const problems = []
  page.on('pageerror', (err) => problems.push(`pageerror: ${err.message}`))
  page.on('console', (msg) => {
    if (msg.type() !== 'error' && msg.type() !== 'warning') return
    if (IGNORED.some((re) => re.test(msg.text()))) return
    problems.push(`${msg.type()}: ${msg.text()}`)
  })
  return problems
}

/** Requests the page made to anywhere but this server (blob: and data: URLs are local). */
function watchForeign(page) {
  const foreign = []
  page.on('request', (req) => {
    const url = req.url()
    if (!url.startsWith(origin) && !/^(blob|data):/.test(url)) foreign.push(url)
  })
  return foreign
}

const cacheNames = (page) => page.evaluate(() => caches.keys())
const swFile = path.join(docs, 'app', 'sw.js')
const swSource = () => (fs.existsSync(swFile) ? fs.readFileSync(swFile, 'utf8') : '')
const swVersion = () => /const VERSION = "([0-9a-f]+)"/.exec(swSource())?.[1]
const oldVersion = swVersion()
const oldCache = `opendeck-app-${oldVersion}`
/** [url, sha256] of every file the service worker keeps. */
const appFiles = JSON.parse(/const FILES = (\[.*\])/.exec(swSource())?.[1] ?? '[]').map((e) => (Array.isArray(e) ? e : [e, '']))

/** Waits until the slide list shows slide 1 (or an error) and the main canvas is drawn. */
async function rendered(page) {
  await page.waitForSelector('[aria-label="Slide 1"], [role=alert]', { timeout: 60000 })
  if (await page.$('[role=alert]')) throw new Error(await page.textContent('[role=alert]'))
  await page.waitForFunction(() => {
    const c = document.querySelector('main canvas')
    if (!c || c.width === 300) return false
    const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
    for (let i = 0; i < d.length; i += 4 * 97) if (d[i + 3] && (d[i] < 240 || d[i + 1] < 240 || d[i + 2] < 240)) return true
    return false
  }, null, { timeout: 30000 })
}

// ─── Marketing site ───────────────────────────────────────────────────────────

await step('marketing site loads', async () => {
  const links = new Set()
  for (const [name, url, heading] of [
    ['home', '/', /PowerPoint, Word and PDF/],
    ['how it works', '/how-it-works/', /How Opendeck works/],
    ['privacy', '/privacy/', /Your files are yours/],
    ['what works', '/what-works/', /What works/],
  ]) {
    const page = await context.newPage()
    const problems = watch(page)
    const foreign = watchForeign(page)
    await page.goto(`${origin}${url}`)
    await page.waitForSelector('h1')
    check(`marketing site, ${name}: renders its heading`, heading.test(await page.textContent('h1')))
    check(`marketing site, ${name}: links to the web app`, (await page.$('a[href="./app/"], a[href="../app/"]')) !== null)
    for (const href of await page.$$eval('a[href]', (as) => as.map((a) => a.href))) links.add(href)
    check(`marketing site, ${name}: no console errors`, problems.length === 0, problems.join(' | '))
    check(`marketing site, ${name}: no requests to other sites`, foreign.length === 0, foreign.join(' '))
    await page.close()
  }

  // Every link within the site leads to a file, and every #anchor on the home page to a section.
  const home = await context.newPage()
  await home.goto(`${origin}/`)
  await home.waitForSelector('h1')
  const broken = []
  for (const link of links) {
    if (!link.startsWith(origin)) continue
    const url = new URL(link)
    if (!(await context.request.get(url.origin + url.pathname)).ok()) broken.push(link)
    else if (url.pathname === '/' && url.hash && !(await home.$(url.hash))) broken.push(link)
  }
  check('marketing site: links within the site resolve', broken.length === 0, broken.join(' '))
  await home.close()
})

await step('marketing site demo', async () => {
  const page = await context.newPage()
  const problems = watch(page)
  const foreign = watchForeign(page)
  await page.goto(`${origin}/`)
  await page.locator('#demo').scrollIntoViewIfNeeded()
  const counter = page.locator('[data-demo] .tabular-nums')
  await page.waitForSelector('[data-demo] canvas[aria-label="Current slide"]')
  check('demo: opens the sample deck', (await counter.textContent()) === '1 / 6', await counter.textContent())
  await page.click('[data-demo] [aria-label="Next slide"]')
  check('demo: moves to the next slide', (await counter.textContent()) === '2 / 6')
  await page.setInputFiles('[data-demo] input[type=file]', { name: 'broken.pptx', mimeType: 'application/octet-stream', buffer: Buffer.from('not a zip') })
  await page.waitForSelector('[data-demo] [role=status]:has-text("Could not open broken.pptx")')
  check('demo: keeps the deck when a file cannot be opened', (await counter.textContent()) === '2 / 6')
  await page.setInputFiles('[data-demo] input[type=file]', path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx'))
  await page.waitForFunction(() => document.querySelector('[data-demo] .tabular-nums')?.textContent === '1 / 6')
  check('demo: opens a chosen file', true)
  check('demo: no requests to other sites', foreign.length === 0, foreign.join(' '))
  const unexpected = problems.filter((p) => !/could not open a file/i.test(p))
  check('demo: no console errors', unexpected.length === 0, unexpected.join(' | '))
  await page.close()
})

// ─── First visit: install the offline copy ────────────────────────────────────

const page = await context.newPage()
const problems = watch(page)
const foreign = watchForeign(page)

await step('web app: first visit', async () => {
  await page.goto(appUrl)
  await page.waitForSelector('input[type=file]', { state: 'attached' })
  await page.evaluate(() => navigator.serviceWorker.ready)
  await page.waitForFunction(() => !!navigator.serviceWorker.controller, null, { timeout: 30000 })
  check('web app: service worker controls the page after the first visit', true)
  const scope = await page.evaluate(async () => (await navigator.serviceWorker.getRegistration())?.scope)
  check('web app: service worker scope is the app folder only', scope === appUrl, scope)
  const caches1 = await cacheNames(page)
  check('web app: one offline copy, named after the build', caches1.length === 1 && caches1[0] === `opendeck-app-${swVersion()}`, caches1.join(','))
})

await step('web app: installable', async () => {
  const cdp = await context.newCDPSession(page)
  const { installabilityErrors } = await cdp.send('Page.getInstallabilityErrors')
  check('web app: Chrome reports no installability errors', installabilityErrors.length === 0, JSON.stringify(installabilityErrors))
  const manifest = await cdp.send('Page.getAppManifest')
  check('web app: manifest parses without errors', manifest.errors.length === 0, JSON.stringify(manifest.errors))
  const data = JSON.parse(manifest.data)
  const accepted = (data.file_handlers ?? []).flatMap((h) => Object.values(h.accept).flat())
  check('web app: manifest handles .pptx, .ppsx and .pdf', ['.pptx', '.ppsx', '.pdf'].every((e) => accepted.includes(e)), accepted.join(' '))
  check('web app: manifest handles .docx, .docm, .dotx and .dotm', ['.docx', '.docm', '.dotx', '.dotm'].every((e) => accepted.includes(e)), accepted.join(' '))
  await cdp.detach()
})

// ─── Offline: opening files makes no network request ──────────────────────────

await step('web app: offline', async () => {
  served = []
  await context.setOffline(true)
  await page.reload()
  await page.waitForSelector('input[type=file]', { state: 'attached' })
  check('web app: loads offline', true)

  await page.setInputFiles('input[type=file]', deck)
  await rendered(page)
  await page.waitForSelector('[aria-label="Slide 8"]')
  check('web app: a .pptx renders offline', true)

  await page.setInputFiles('input[type=file]', pdf)
  await page.waitForSelector('[aria-label="Slide 2"]', { timeout: 60000 })
  await page.waitForFunction(() => !document.querySelector('[aria-label="Slide 3"]'))
  await rendered(page)
  check('web app: a PDF renders offline', true)

  check('web app: opening files made no network request', served.length === 0, served.join(' '))
  check('web app: no requests to other sites', foreign.length === 0, foreign.join(' '))
  await context.setOffline(false)
})

check('web app: no console errors', problems.length === 0, problems.join(' | '))

await step('web app: other addresses are not answered with the app', async () => {
  const other = await context.newPage()
  const response = await other.goto(`${appUrl}missing-page`)
  check('web app: an unknown address under /app/ is a 404, not the app', response?.status() === 404, String(response?.status()))
  await other.close()
})

// ─── Word: the editor is kept the first time a Word file is opened ─────────────

const samples = path.join(work, 'word')
execFileSync(process.execPath, [path.join(root, 'tests', 'word', 'make-samples.mjs'), samples], { stdio: 'pipe' })
const markers = JSON.parse(fs.readFileSync(path.join(samples, 'markers.json'), 'utf8'))
const styles = path.join(samples, '02-styles.docx')
const plain = path.join(samples, '01-plain.docx')
/** The Word files the service worker keeps on first use, by address and by path. */
const wordUrls = JSON.parse(/const WORD_FILES = (\[.*\])/.exec(swSource())?.[1] ?? '[]').map(([url]) => new URL(url, appUrl).href)
const wordPaths = wordUrls.map((u) => new URL(u).pathname)
/** The requests for files, not the browser's check of the worker script, which runs whenever a page opens. */
const fileRequests = () => served.filter((s) => s !== '/app/sw.js')
const wordChunk = wordPaths.find((p) => /\/WordView-[^/]*\.js$/.test(p))
/** Word's font and language notices are expected on the console (see tests/word/open.mjs). */
const WORD_NOISE = /No font file for|automatic hyphenation/
/** How many Word files are in the app's caches. */
const keptWord = (p) => p.evaluate(async (urls) => {
  let kept = 0
  for (const u of urls) {
    for (const key of await caches.keys()) {
      if (await (await caches.open(key)).match(u)) { kept += 1; break }
    }
  }
  return kept
}, wordUrls)
const keptInCaches = (p, url) => p.evaluate(async (u) => {
  for (const key of await caches.keys()) {
    if (await (await caches.open(key)).match(u)) return true
  }
  return false
}, url)
/** Waits for the Word screen to show a text, or for an error message. */
const wordShows = (p, text, timeout = 90000) => p.waitForFunction((t) => document.querySelector('.opendeck-word-pages')?.textContent.includes(t)
  || !!document.querySelector('[role=alert]'), text, { timeout })

await step('web app: the first visit keeps no Word file', async () => {
  check('web app: no Word file is requested on the first visit', !served.some((p) => wordPaths.includes(p)), served.filter((p) => wordPaths.includes(p)).join(' '))
  check('web app: no Word file is kept after the first visit', (await keptWord(page)) === 0)
})

await step('web app: Word offline before its first use shows a message', async () => {
  const p = await context.newPage()
  await context.setOffline(true)
  await p.goto(appUrl)
  await p.waitForSelector('input[type=file]', { state: 'attached' })
  await p.setInputFiles('input[type=file]', styles)
  await p.waitForSelector('[role=alert]', { timeout: 30000 })
  const text = await p.locator('[role=alert]').first().innerText()
  check('web app: offline before its first use, a .docx says the Word editor could not load', text.includes('Opendeck could not load its Word editor. Check your connection and reload the page. If that does not help, close every Opendeck window and open it again.'), text)
  check('web app: that message has a Reload button', await p.getByRole('button', { name: 'Reload' }).count() === 1)
  check('web app: nothing of the Word editor is kept after that', (await keptWord(p)) === 0)
  await context.setOffline(false)
  await p.close()
})

await step('web app: a Word file that fails its check, or is missing, is not kept', async () => {
  for (const [label, setup] of [
    ['does not match its hash', () => { stale = new Map([[wordChunk, 'not the file the build made']]) }],
    ['cannot be fetched', () => { missing = new Set([wordChunk]) }],
  ]) {
    setup()
    const p = await context.newPage()
    await p.goto(appUrl)
    await p.waitForSelector('input[type=file]', { state: 'attached' })
    await p.setInputFiles('input[type=file]', styles)
    await p.waitForSelector('[role=alert]', { timeout: 60000 })
    const text = await p.locator('[role=alert]').first().innerText()
    check(`web app: a Word file that ${label} gives the message`, text.includes('could not load its Word editor'), text)
    check(`web app: a Word file that ${label} is not kept`, !(await keptInCaches(p, new URL(wordChunk, appUrl).href)))
    stale = new Map()
    missing = new Set()
    await p.close()
  }
})

await step('web app: a .docx opens online, and every Word file is kept', async () => {
  const p = await context.newPage()
  const noise = watch(p)
  served = []
  await p.goto(appUrl)
  await p.waitForSelector('input[type=file]', { state: 'attached' })
  await p.setInputFiles('input[type=file]', styles)
  await wordShows(p, markers['02-styles.docx'][0])
  check('web app: a .docx opens online', (await p.locator('.opendeck-word-pages').innerText()).includes(markers['02-styles.docx'][0]))
  for (let i = 0; i < 120 && (await keptWord(p)) < wordUrls.length; i++) await p.waitForTimeout(500)
  check('web app: after its first use every Word file is kept', (await keptWord(p)) === wordUrls.length, `${await keptWord(p)} of ${wordUrls.length}`)
  check('web app: the Word files are fetched on first use', wordPaths.some((x) => served.includes(x)))
  const twice = wordPaths.filter((x) => served.filter((s) => s === x).length > 1)
  check('web app: each Word file is fetched once', twice.length === 0, twice.join(' '))
  const unexpected = noise.filter((m) => !WORD_NOISE.test(m))
  check('web app: no console errors in the Word screen', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))
  await p.close()
})

await step('web app: offline, a .docx opens, is drawn with its fonts, and can be edited and printed', async () => {
  const p = await context.newPage()
  const noise = watch(p)
  await p.goto(appUrl)
  await p.waitForSelector('input[type=file]', { state: 'attached' })
  await p.evaluate(() => { window.print = () => { window.__printed = (window.__printed ?? 0) + 1 } })
  await context.setOffline(true)
  served = []
  await p.setInputFiles('input[type=file]', plain)
  await wordShows(p, markers['01-plain.docx'][0], 60000)
  check('web app: offline, another .docx opens', (await p.locator('.opendeck-word-pages').innerText()).includes(markers['01-plain.docx'][0]))
  check('web app: opening it made no network request', fileRequests().length === 0, fileRequests().join(' '))
  const fonts = await p.evaluate(() => [...document.fonts].filter((f) => f.status === 'loaded').length)
  check('web app: its fonts are drawn from the offline copy', fonts > 0, `${fonts} loaded`)
  await p.getByRole('button', { name: 'Edit', exact: true }).click()
  await p.locator('.opendeck-word-pages .docx-line', { hasText: markers['01-plain.docx'][0] }).first().click()
  await p.keyboard.press('End')
  await p.keyboard.type(' OFFLINEEDIT')
  await p.waitForFunction(() => document.querySelector('.opendeck-word-pages').textContent.includes('OFFLINEEDIT'), null, { timeout: 10000 })
  check('web app: offline, the .docx can be edited', true)
  await p.getByRole('button', { name: 'More actions' }).click()
  await p.getByRole('menuitem', { name: 'Print…' }).click()
  await p.waitForFunction(() => window.__printed === 1, null, { timeout: 60000 }).catch(() => {})
  check('web app: offline, the .docx can be printed', (await p.evaluate(() => window.__printed)) === 1)
  check('web app: editing and printing made no network request', fileRequests().length === 0, fileRequests().join(' '))
  const unexpected = noise.filter((m) => !WORD_NOISE.test(m))
  check('web app: no console errors while editing and printing offline', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))
  await context.setOffline(false)
  await p.close()
})

await step('licence notices are published', async () => {
  for (const url of [`${origin}/THIRD_PARTY_LICENSES.txt`, `${appUrl}THIRD_PARTY_LICENSES.txt`]) {
    const res = await fetch(url)
    const text = res.ok ? await res.text() : ''
    const absent = ['pdfjs-dist', 'jszip', 'react ', 'react-dom', '@base-ui/react', '@fontsource-variable/geist'].filter((n) => !text.includes(n))
    check(`licences: ${new URL(url).pathname} lists pdf.js, JSZip, React, Base UI and Geist`, res.ok && absent.length === 0, `${res.status} missing ${absent.join(' ')}`)
  }
  const precached = appFiles.some(([f]) => f === './THIRD_PARTY_LICENSES.txt')
  check('licences: the web app keeps them offline', precached)
})

// ─── Updates: all or nothing, and only once no window runs the old version ────


/** Offers the app a new version staged by setup(); it must not be installed. */
async function failedUpdate(name, setup) {
  await step(`web app: ${name}`, async () => {
    if (!oldVersion) throw new Error('docs/app/sw.js is missing')
    swRewrite = (sw) => sw.replace(oldVersion, 'broken')
    setup()
    const state = await page.evaluate(async () => {
      const reg = await navigator.serviceWorker.getRegistration()
      await reg.update().catch(() => {})
      const worker = reg.installing
      // Settles as redundant (rejected) or installed (accepted, which is the failure here).
      if (worker && !['redundant', 'installed'].includes(worker.state)) {
        await new Promise((resolve) => worker.addEventListener('statechange', () => ['redundant', 'installed'].includes(worker.state) && resolve()))
      }
      return { waiting: !!reg.waiting, caches: await caches.keys() }
    })
    check(`web app: ${name}: no waiting version`, !state.waiting)
    check(`web app: ${name}: only the working copy is kept`, state.caches.join() === oldCache, state.caches.join())
    missing = new Set()
    stale = new Map()
    swRewrite = null
  })
}

await failedUpdate('a deployment with a missing file is not installed', () => {
  const script = appFiles.find(([f]) => f.startsWith('./assets/') && f.endsWith('.js'))?.[0]
  if (!script) throw new Error('docs/app/sw.js lists no scripts')
  missing = new Set([`/app/${script.slice(2)}`])
})

// GitHub Pages can serve the new worker while index.html is still the previous one.
await failedUpdate('a new worker with a stale index.html is not installed', () => {
  const html = fs.readFileSync(path.join(docs, 'app', 'index.html'), 'utf8')
  stale = new Map([['/app/index.html', html.replace(/assets\/index-[\w-]+\.js/, 'assets/index-previous.js')]])
})

await step('web app: an update waits for the old windows to close', async () => {
  swRewrite = (sw) => sw.replace(oldVersion, 'next')
  const state = await page.evaluate(async () => {
    const reg = await navigator.serviceWorker.getRegistration()
    await reg.update()
    const worker = reg.installing
    if (worker) await new Promise((resolve) => worker.addEventListener('statechange', () => worker.state === 'installed' && resolve()))
    return { waiting: !!reg.waiting, caches: await caches.keys() }
  })
  check('web app: the new version waits while a window runs the old one', state.waiting)
  check('web app: both copies exist while the old version runs', state.caches.includes(oldCache) && state.caches.includes('opendeck-app-next'), state.caches.join())

  await page.close()
  const next = await context.newPage()
  await next.goto(appUrl)
  await next.waitForFunction(async () => {
    const keys = await caches.keys()
    return keys.length === 1 && keys[0] === 'opendeck-app-next'
  }, null, { timeout: 15000 })
  check('web app: after the old windows close, the new version takes over and the old copy is removed', true)
  await next.close()
  // Still served as 'next', so that no update starts while the installed app is checked.
})

// ─── Installed app: a file from the file manager opens ────────────────────────

await step('installed app: opens a .pptx', async () => {
  // Chrome's DevTools protocol can install a web app and hand it files, as the file
  // manager does after the user picks "Open with Opendeck".
  const tab = await context.newPage()
  // Right after an update, Google Chrome sometimes never finishes the next load (in about 1 of
  // 200 updates; never in 36,000 loads without one). The page then loads at the second try.
  // Changing when the worker takes over and tidies up made no difference.
  await tab.goto(appUrl, { timeout: 10000 }).catch(async (err) => {
    if (!/Timeout/.test(String(err))) throw err
    console.log('NOTE  installed app: the first load after the update hung; trying once more')
    await tab.goto(appUrl)
  })
  await tab.evaluate(() => navigator.serviceWorker.ready)
  const tabCdp = await context.newCDPSession(tab)
  const { appId } = await tabCdp.send('Page.getAppId')
  check('installed app: the app id is the app folder', appId === appUrl, appId)
  await tabCdp.send('PWA.install', { manifestId: appId })
  await tabCdp.detach()
  await tab.close()

  const browserCdp = await context.browser().newBrowserCDPSession()
  const { fileHandlers } = await browserCdp.send('PWA.getOsAppState', { manifestId: appId })
  const accepted = (fileHandlers ?? []).flatMap((h) => h.accepts.flatMap((a) => a.fileExtensions))
  check('installed app: registered for .pptx, .ppsx and .pdf', ['.pptx', '.ppsx', '.pdf'].every((e) => accepted.includes(e)), accepted.join(' '))
  check('installed app: registered for .docx, .docm, .dotx and .dotm', ['.docx', '.docm', '.dotx', '.dotm'].every((e) => accepted.includes(e)), accepted.join(' '))

  served = []
  await context.setOffline(true)
  const opened = context.waitForEvent('page', { timeout: 30000 })
  await browserCdp.send('PWA.launchFilesInApp', { manifestId: appId, files: [deck] })
  const app = await opened
  const appProblems = watch(app)
  const appForeign = watchForeign(app)
  await rendered(app)
  await app.waitForSelector('[aria-label="Slide 8"]')
  check('installed app: a .pptx handed to the app renders (offline)', true)
  // The browser itself looks for a new worker script whenever the app opens.
  const asked = [...served.filter((p) => p !== '/app/sw.js'), ...appForeign]
  check('installed app: opening the file made no network request', asked.length === 0, asked.join(' '))
  check('installed app: no console errors', appProblems.length === 0, appProblems.join(' | '))
  // A Word file handed over the same way opens in the app, from the offline copy.
  const openedWord = context.waitForEvent('page', { timeout: 30000 })
  await browserCdp.send('PWA.launchFilesInApp', { manifestId: appId, files: [styles] })
  const word = await openedWord
  const wordProblems = watch(word)
  await wordShows(word, markers['02-styles.docx'][0])
  check('installed app: a .docx handed to the app opens (offline)', (await word.locator('.opendeck-word-pages').innerText()).includes(markers['02-styles.docx'][0]))
  const unexpected = wordProblems.filter((m) => !WORD_NOISE.test(m))
  check('installed app: no console errors in the Word screen', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))
  await context.setOffline(false)
  await browserCdp.detach()
})

// ─── Updates after Word was used, and an update without it ────────────────────

/** A swRewrite that gives the worker script the version name, so checks control when an update starts. */
const versionOf = (name) => (sw) => sw.replace(/const VERSION = "[^"]+"/, `const VERSION = "${name}"`)

await step('web app: after an update, Word still works offline', async () => {
  // The worker script keeps the active version until the update is asked for, so no other update starts.
  swRewrite = versionOf('next')
  const p = await context.newPage()
  await p.goto(appUrl)
  await p.waitForFunction(() => !!navigator.serviceWorker.controller, null, { timeout: 30000 })
  swRewrite = versionOf('wordupdate')
  const state = await p.evaluate(async () => {
    const reg = await navigator.serviceWorker.getRegistration()
    await reg.update()
    const worker = reg.installing
    if (worker) await new Promise((resolve) => worker.addEventListener('statechange', () => worker.state === 'installed' && resolve()))
    return { waiting: !!reg.waiting, caches: await caches.keys() }
  })
  check('web app: the update with Word used before is installed', state.waiting, state.caches.join())
  const copy = 'opendeck-app-wordupdate'
  const kept = await p.evaluate(async ({ name, urls }) => {
    const c = await caches.open(name)
    let n = 0
    for (const u of urls) if (await c.match(u)) n++
    return n
  }, { name: copy, urls: wordUrls })
  check('web app: the new copy holds every Word file', state.caches.includes(copy) && kept === wordUrls.length, `${kept} of ${wordUrls.length}`)

  for (const other of context.pages()) if (other !== p) await other.close().catch(() => {})
  await p.close()
  const next = await context.newPage()
  await next.goto(appUrl)
  await next.waitForFunction(async () => (await caches.keys()).join() === 'opendeck-app-wordupdate', null, { timeout: 15000 })
  check('web app: the update takes over, and the old copy is removed', true)
  await context.setOffline(true)
  served = []
  await next.setInputFiles('input[type=file]', plain)
  await wordShows(next, markers['01-plain.docx'][0], 60000)
  check('web app: after the update, a .docx opens offline', (await next.locator('.opendeck-word-pages').innerText()).includes(markers['01-plain.docx'][0]), await next.locator('[role=alert]').count() ? 'an error is shown' : '')
  check('web app: after the update, opening a .docx requests no file', fileRequests().length === 0, fileRequests().join(' '))
  await context.setOffline(false)
  await next.close()
})

await step('web app: an update without Word used before downloads no Word file', async () => {
  // A page outside the app's folder: it controls nothing, so it starts no update of its own.
  const outside = await context.newPage()
  await outside.goto(`${origin}/privacy/`)
  // As if Word had never been opened: no copy keeps a Word file.
  await outside.evaluate(async (urls) => {
    for (const key of await caches.keys()) {
      const c = await caches.open(key)
      for (const u of urls) await c.delete(u)
    }
  }, [...wordUrls, new URL('word-files-kept', appUrl).href])
  served = []
  swRewrite = versionOf('nowordupdate')
  const state = await outside.evaluate(async ({ scope, urls, files }) => {
    const reg = await navigator.serviceWorker.getRegistration(scope)
    // An update check already under way answers with the script from before: ask again then.
    let name
    for (let i = 0; i < 20 && !name; i++) {
      await reg.update()
      const worker = reg.installing
      if (worker) {
        await new Promise((resolve) => {
          const done = () => { if (worker.state !== 'installing') resolve() }
          worker.addEventListener('statechange', done)
          done()
        })
      }
      name = (await caches.keys()).find((k) => k.endsWith('nowordupdate'))
      if (!name) await new Promise((resolve) => setTimeout(resolve, 250))
    }
    const c = name ? await caches.open(name) : null
    let kept = 0
    for (const u of urls) if (c && await c.match(u)) kept++
    let inFiles = 0
    for (const u of files) if (c && await c.match(u)) inFiles++
    return { installed: !!name, kept, files: inFiles }
  }, { scope: appUrl, urls: wordUrls, files: appFiles.map(([u]) => new URL(u, appUrl).href) })
  // Nothing controls the old copy any more, so the new one takes over at once.
  check('web app: the update without Word used before is installed', state.installed && state.files === appFiles.length, JSON.stringify(state))
  check('web app: it keeps no Word file', state.kept === 0, `${state.kept} kept`)
  check('web app: it requests no Word file', !served.some((s) => wordPaths.includes(s)), served.filter((s) => wordPaths.includes(s)).join(' '))
  swRewrite = null
  await outside.close()
})

await context.close()
server.close()
fs.rmSync(work, { recursive: true, force: true })
console.log(failures ? `\n${failures} check(s) failed` : '\nAll checks passed')
process.exit(failures ? 1 : 0)
