// Loads the built extension in a real browser and checks the service worker's PDF take-over:
// a .pdf URL (with a query string) is redirected to the viewer, which draws both pages.
// Host access is forced on in a copy of the manifest, because the optional permission needs a click.
// Needs a browser that still allows --load-extension (Microsoft Edge, or Chromium via CHROME_PATH);
// branded Chrome 137+ does not. Without CHROME_PATH the test is skipped when no such browser is
// found or the one found does not load the extension. With CHROME_PATH set, both are failures.
// Run: npm run build && node tests/extension.mjs
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import http from 'node:http'
import { pathToFileURL } from 'node:url'
import { execFileSync } from 'node:child_process'
import { createRequire } from 'node:module'

const root = path.resolve(import.meta.dirname, '..')
const { chromium } = createRequire(path.join(root, 'package.json'))('playwright-core')

// CHROME_PATH is a request to test with that browser, so it must work; the others are best effort.
const explicit = process.env.CHROME_PATH
if (explicit && !fs.existsSync(explicit)) {
  console.log('FAIL  CHROME_PATH does not exist: ' + explicit)
  process.exit(1)
}
const candidates = [explicit, 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', 'C:/Program Files/Microsoft/Edge/Application/msedge.exe', '/usr/bin/microsoft-edge', '/usr/bin/chromium', '/usr/bin/chromium-browser']
const browserPath = candidates.find((p) => p && fs.existsSync(p))
if (!browserPath) {
  console.log('SKIP  no browser that can load unpacked extensions was found')
  process.exit(0)
}

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'opendeck-ext-'))
const ext = path.join(tmp, 'ext')
fs.cpSync(path.join(root, 'dist'), ext, { recursive: true })
const mf = JSON.parse(fs.readFileSync(path.join(ext, 'manifest.json'), 'utf8'))
mf.host_permissions = ['<all_urls>'] // stand-in for the user granting the optional permission
delete mf.optional_host_permissions
fs.writeFileSync(path.join(ext, 'manifest.json'), JSON.stringify(mf))

const pdf = path.join(tmp, 'test.pdf')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdf])

const sample = path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx')
const deck = fs.readFileSync(sample)

const server = http.createServer((req, res) => {
  if (req.url.startsWith('/files/test.pdf') && req.method === 'POST') {
    // A form sent to a .pdf address: the server's answer must reach the page unchanged.
    req.resume()
    res.writeHead(200, { 'content-type': 'text/html' })
    res.end('<!doctype html><title>posted</title><p id="posted">posted</p>')
  } else if (req.url.startsWith('/files/test.pdf')) {
    res.writeHead(200, { 'content-type': 'application/pdf' })
    res.end(fs.readFileSync(pdf))
  } else if (req.url.startsWith('/dl')) {
    // A download link: no .pdf in the address, sent as an attachment.
    res.writeHead(200, { 'content-type': 'application/pdf', 'content-disposition': 'attachment; filename="report.pdf"' })
    res.end(fs.readFileSync(pdf))
  } else if (req.url.startsWith('/page/report.pdf')) {
    // A web page at a .pdf address (a login or error page, say): not a document.
    res.writeHead(200, { 'content-type': 'text/html' })
    res.end('<!doctype html><title>Sign in</title><p>Please sign in')
  } else if (req.url.startsWith('/octet')) {
    // A presentation sent with a generic media type: only the file name says what it is.
    res.writeHead(200, { 'content-type': 'application/octet-stream', 'content-disposition': 'attachment; filename="Octet deck.pptx"' })
    res.end(deck)
  } else if (req.url.startsWith('/note.txt')) {
    res.writeHead(200, { 'content-type': 'text/plain', 'content-disposition': 'attachment; filename="note.txt"' })
    res.end('just a note')
  } else if (req.url === '/start') {
    res.writeHead(200, { 'content-type': 'text/html' })
    res.end('<!doctype html><title>start</title>')
  } else res.writeHead(404).end()
})
await new Promise((r) => server.listen(0, '127.0.0.1', r))
const port = server.address().port

// Downloads go to a folder of the test's own, never the user's Downloads folder.
const downloadsDir = path.join(tmp, 'downloads')
fs.mkdirSync(downloadsDir)
fs.mkdirSync(path.join(tmp, 'profile', 'Default'), { recursive: true })
fs.writeFileSync(path.join(tmp, 'profile', 'Default', 'Preferences'), JSON.stringify({ download: { default_directory: downloadsDir, prompt_for_download: false, directory_upgrade: true } }))

const ctx = await chromium.launchPersistentContext(path.join(tmp, 'profile'), {
  executablePath: browserPath,
  headless: false,
  args: [`--disable-extensions-except=${ext}`, `--load-extension=${ext}`, '--disable-features=DisableLoadExtensionCommandLineSwitch', '--headless=new'],
})
let sw = ctx.serviceWorkers()[0]
if (!sw) sw = await ctx.waitForEvent('serviceworker', { timeout: 15000 }).catch(() => null)
if (!sw) {
  await ctx.close()
  server.close()
  fs.rmSync(tmp, { recursive: true, force: true })
  if (explicit) {
    console.log('FAIL  the extension\'s service worker did not start in ' + browserPath + ' (CHROME_PATH)')
    process.exit(1)
  }
  console.log('SKIP  this browser did not load the extension: ' + browserPath)
  process.exit(0)
}
let failures = 0
const check = (name, ok, detail = '') => {
  console.log((ok ? 'PASS' : 'FAIL') + '  ' + name + (ok || !detail ? '' : '  (' + detail + ')'))
  if (!ok) failures++
}
const extId = new URL(sw.url()).host
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
// An extension page, for asking the browser about downloads, rules and stored records.
const extPage = await ctx.newPage()
await extPage.goto(`chrome-extension://${extId}/viewer.html?mode=manual`)
const api = (fn, arg) => extPage.evaluate(fn, arg)
// Playwright saves downloads under random names; let the browser name them as it normally
// would, so the extension sees the real file name.
{
  const cdp = await ctx.newCDPSession(extPage)
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: downloadsDir })
  await cdp.detach()
}
// Starts a download of the address from a page on the same site, as a click on a link with a
// download attribute (browsers ignore that attribute on links to other sites).
async function startDownload(url) {
  const page = await ctx.newPage()
  await page.goto(new URL('/start', url).href)
  await page.evaluate((u) => { const a = document.createElement('a'); a.href = u; a.download = ''; document.body.append(a); a.click() }, url)
  return page
}
// Whether the extension's service worker is running, as the browser reports it.
async function workerRunning() {
  const cdp = await ctx.newCDPSession(extPage)
  const { targetInfos } = await cdp.send('Target.getTargets')
  await cdp.detach()
  return targetInfos.some((t) => t.type === 'service_worker' && t.url.includes(extId))
}
async function waitForWorker(running, ms = 10000) {
  for (let t = 0; t < ms; t += 100) {
    if ((await workerRunning()) === running) return true
    await sleep(100)
  }
  return false
}
// Stops the extension's service worker, as the browser does when it has been idle.
async function stopWorker() {
  const cdp = await ctx.newCDPSession(extPage)
  const versions = new Map()
  cdp.on('ServiceWorker.workerVersionUpdated', (e) => e.versions.forEach((v) => versions.set(v.versionId, v)))
  await cdp.send('ServiceWorker.enable')
  for (let i = 0; i < 20 && ![...versions.values()].some((v) => v.runningStatus === 'running'); i++) await sleep(100)
  for (const v of versions.values()) {
    if (v.runningStatus === 'running') await cdp.send('ServiceWorker.stopWorker', { versionId: v.versionId })
  }
  await cdp.detach()
  return waitForWorker(false)
}
// Starts the worker again with an event it listens to: an unrelated download.
let wakeCount = 0
async function wakeWorker() {
  await startDownload('http://127.0.0.1:' + port + '/note.txt?n=' + ++wakeCount)
  return waitForWorker(true)
}
// The handoff records waiting in IndexedDB for a viewer tab.
const handoffKeys = () => api(() => new Promise((resolve, reject) => {
  const open = indexedDB.open('pptx_viewer', 1)
  open.onupgradeneeded = () => open.result.createObjectStore('pptx_store')
  open.onerror = () => reject(open.error)
  open.onsuccess = () => {
    const req = open.result.transaction('pptx_store').objectStore('pptx_store').getAllKeys()
    req.onsuccess = () => { open.result.close(); resolve(req.result) }
    req.onerror = () => reject(req.error)
  }
}))
const putHandoff = (key, timestamp) => api(([k, ts]) => new Promise((resolve, reject) => {
  const open = indexedDB.open('pptx_viewer', 1)
  open.onupgradeneeded = () => open.result.createObjectStore('pptx_store')
  open.onerror = () => reject(open.error)
  open.onsuccess = () => {
    const tx = open.result.transaction('pptx_store', 'readwrite')
    tx.objectStore('pptx_store').put({ filename: 'old.pptx', bytes: new ArrayBuffer(4), timestamp: ts }, k)
    tx.oncomplete = () => { open.result.close(); resolve() }
    tx.onerror = () => reject(tx.error)
  }
}), [key, timestamp])
// The browser's download entries for an address.
const downloadsFor = (url) => api((u) => chrome.downloads.search({ url: u }), url)
// Waits until the download of the address has finished; returns its entry, or null.
async function finishedDownload(url, ms = 15000) {
  for (let t = 0; t < ms; t += 250) {
    const done = (await downloadsFor(url)).find((d) => d.state === 'complete')
    if (done) return done
    await sleep(250)
  }
  return null
}
// Waits for a viewer tab opened from a caught download. Tabs that were already open do not
// count, so a check cannot pass on the tab an earlier check opened.
async function newViewerTab(before) {
  for (let i = 0; i < 60; i++) {
    const tab = ctx.pages().find((p) => !before.has(p) && p.url().includes('mode=intercepted'))
    if (tab) return tab
    await new Promise((r) => setTimeout(r, 250))
  }
  return null
}
{
  await new Promise((r) => setTimeout(r, 1500))
  const rules = await sw.evaluate(() => chrome.declarativeNetRequest.getDynamicRules())
  check('the PDF redirect rules are installed when website access exists', rules.length === 2, JSON.stringify(rules.map((r) => r.condition.regexFilter)))
  check('the redirect for web addresses applies to GET requests only', rules.some((r) => /https/.test(r.condition.regexFilter) && JSON.stringify(r.condition.requestMethods) === '["get"]'))
  // Private windows are left to the browser: the extension does not run there.
  check('the manifest keeps the extension out of private windows', mf.incognito === 'not_allowed', String(mf.incognito))
  // This permission works only where website access was granted, so it adds no warning at install.
  check('the redirect permission is declarativeNetRequestWithHostAccess', mf.permissions.includes('declarativeNetRequestWithHostAccess') && !mf.permissions.includes('declarativeNetRequest'), mf.permissions.join(', '))
  const page = await ctx.newPage()
  await page.goto('http://127.0.0.1:' + port + '/files/test.pdf?x=1&y=2').catch(() => undefined)
  await page.waitForSelector('aside button[aria-label^=Slide]', { timeout: 15000 }).catch(() => undefined)
  check('opening a .pdf URL redirects to the viewer', page.url().startsWith('chrome-extension://') && page.url().includes('mode=url'), page.url())
  check('the query string of the link is kept', page.url().includes('?x=1&y=2'), page.url())
  check('the viewer draws the PDF pages', (await page.locator('aside button[aria-label^=Slide]').count()) === 2)

  // Only plain page loads are redirected: a form sent with POST to a .pdf address stays on the site.
  const form = await ctx.newPage()
  await form.goto('http://127.0.0.1:' + port + '/start')
  await Promise.all([
    form.waitForURL((u) => !u.href.endsWith('/start'), { timeout: 15000 }).catch(() => undefined),
    form.evaluate((u) => { const f = document.createElement('form'); f.method = 'post'; f.action = u; document.body.append(f); f.submit() }, 'http://127.0.0.1:' + port + '/files/test.pdf'),
  ])
  await form.waitForLoadState().catch(() => undefined)
  check('a form posted to a .pdf address is not redirected', form.url().startsWith('http://') && (await form.locator('#posted').count()) === 1, form.url())

  // A PDF sent as a download (attachment, no .pdf in the address): the download listener catches it.
  // The browser's own download is left to finish, and a copy opens in the viewer.
  const dlUrl = 'http://127.0.0.1:' + port + '/dl?id=7'
  const beforeDl = new Set(ctx.pages())
  await startDownload(dlUrl)
  const dlViewer = await newViewerTab(beforeDl)
  await dlViewer?.waitForSelector('aside button[aria-label^=Slide]', { timeout: 20000 }).catch(() => undefined)
  check('a PDF sent as a download opens in the viewer', !!dlViewer && (await dlViewer.locator('aside button[aria-label^=Slide]').count()) === 2, dlViewer ? dlViewer.url() : 'no viewer tab')
  const dlDone = await finishedDownload(dlUrl)
  check('a PDF sent as a download also completes as a normal download', !!dlDone && dlDone.exists, JSON.stringify(await downloadsFor(dlUrl)))

  // A web page at a .pdf address, downloaded: its bytes are not a PDF, so the viewer stays out
  // of the way and the download completes as usual.
  const pageUrl = 'http://127.0.0.1:' + port + '/page/report.pdf'
  const beforePage = new Set(ctx.pages())
  await startDownload(pageUrl)
  const pageDone = await finishedDownload(pageUrl)
  await sleep(2000)
  const pageViewer = ctx.pages().find((p) => !beforePage.has(p) && p.url().includes('mode=intercepted'))
  check('an HTML file at a .pdf address leaves a completed download', !!pageDone && pageDone.exists, JSON.stringify(await downloadsFor(pageUrl)))
  check('an HTML file at a .pdf address opens no viewer tab', !pageViewer, pageViewer?.url())

  // A presentation sent as application/octet-stream: undecided until the browser knows its name.
  const beforeOctet = new Set(ctx.pages())
  await startDownload('http://127.0.0.1:' + port + '/octet?id=3')
  const octetViewer = await newViewerTab(beforeOctet)
  await octetViewer?.waitForSelector('aside button[aria-label^=Slide]', { timeout: 20000 }).catch(() => undefined)
  check('a download with a generic media type is rechecked once its name is known', !!octetViewer && (await octetViewer.locator('aside button[aria-label^=Slide]').count()) > 0, octetViewer ? octetViewer.url() : 'no viewer tab')

  // A PDF opened from the computer (a file:// address): redirected too.
  const local = await ctx.newPage()
  await local.goto(pathToFileURL(pdf).href).catch(() => undefined)
  await local.waitForSelector('aside button[aria-label^=Slide]', { timeout: 15000 }).catch(() => undefined)
  check('a local .pdf (file://) opens in the viewer', local.url().startsWith('chrome-extension://') && (await local.locator('aside button[aria-label^=Slide]').count()) === 2, local.url())

  // A PowerPoint file opened from the computer is a download in the browser: the extension catches it.
  {
    const nav = await ctx.newPage()
    const beforeNav = new Set(ctx.pages())
    await nav.goto(pathToFileURL(sample).href).catch(() => undefined)
    const viewer = await newViewerTab(beforeNav)
    await viewer?.waitForSelector('aside button[aria-label^=Slide]', { timeout: 20000 }).catch(() => undefined)
    check('a local .pptx (file://) opens in the viewer', !!viewer && viewer.url().includes('mode=intercepted') && (await viewer.locator('aside button[aria-label^=Slide]').count()) > 0, viewer ? viewer.url() : 'no viewer tab')
    // The file is already on the computer, so the browser's copy of it is cancelled.
    const copies = (await downloadsFor(pathToFileURL(sample).href)).filter((d) => d.state === 'complete')
    check('a local .pptx is not also copied into Downloads', copies.length === 0, JSON.stringify(copies))
  }

  // A copy the viewer never read is removed whenever the worker starts, not only when the
  // browser does, so none outlives the hour the privacy policy promises.
  await putHandoff('test-stale', Date.now() - 2 * 60 * 60 * 1000)
  await putHandoff('test-fresh', Date.now())
  const stopped = await stopWorker()
  const restarted = await wakeWorker()
  let keys = []
  for (let i = 0; i < 20; i++) {
    keys = await handoffKeys()
    if (!keys.includes('test-stale')) break
    await sleep(250)
  }
  check('the worker stopped and restarted for the sweep check', stopped && restarted)
  check('a stale handoff is swept when the worker starts', !keys.includes('test-stale'), JSON.stringify(keys))
  check('a recent handoff is kept by the sweep', keys.includes('test-fresh'), JSON.stringify(keys))
}
await ctx.close()
server.close()
fs.rmSync(tmp, { recursive: true, force: true })
if (failures) process.exit(1)
console.log('All extension checks passed')
