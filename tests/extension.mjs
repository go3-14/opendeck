// Loads the built extension in a real browser and checks the service worker: a .pdf URL (with a
// query string) is redirected to the viewer, which draws both pages, and PDF and PowerPoint
// downloads open a copy in one new viewer tab (a .ppsx straight into the slideshow) while the
// browser's own download completes. Also: the two settings, partial site access, the link menu's
// permission request, late file names, the handoff sweep, state across a worker restart, and the one-time notice without website access.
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
const require = createRequire(path.join(root, 'package.json'))
const { chromium } = require('playwright-core')
const JSZip = require('jszip')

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
// Keeps the onInstalled listeners, so the test can run them as an update would.
const mainSw = path.join(ext, 'background.js')
fs.writeFileSync(mainSw, fs.readFileSync(mainSw, 'utf8').replace("'use strict';", `'use strict';
self.__installed = []
{
  const add = chrome.runtime.onInstalled.addListener.bind(chrome.runtime.onInstalled)
  chrome.runtime.onInstalled.addListener = (fn) => { self.__installed.push(fn); add(fn) }
}`))

const pdf = path.join(tmp, 'test.pdf')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdf])

const sample = path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx')
const deck = fs.readFileSync(sample)
// A PowerPoint Show (.ppsx): the sample deck with the slideshow content type, as PowerPoint saves it.
const ppsx = await JSZip.loadAsync(deck).then(async (zip) => {
  const types = await zip.file('[Content_Types].xml').async('string')
  zip.file('[Content_Types].xml', types.replace('presentationml.presentation.main+xml', 'presentationml.slideshow.main+xml'))
  return zip.generateAsync({ type: 'nodebuffer' })
})

const SLIDESHOW_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.slideshow'
// The viewer's full-screen slideshow, which .ppsx files open straight into.
const SHOW = '.fixed.inset-0.z-50 canvas[aria-label^="Slide"]'
// A slide button in the normal view's slide list.
const SLIDE = 'aside button[aria-label^=Slide]'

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
  } else if (req.url.startsWith('/page/')) {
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
  } else if (req.url.startsWith('/held')) {
    res.writeHead(200, { 'content-type': 'application/octet-stream', 'content-disposition': 'attachment; filename="Held deck.pptx"' })
    res.end(deck)
  } else if (req.url.startsWith('/show/named')) {
    // A slideshow named only by Content-Disposition and its media type: no extension in the address.
    res.writeHead(200, { 'content-type': SLIDESHOW_MIME, 'content-disposition': 'attachment; filename="Show deck.ppsx"' })
    res.end(ppsx)
  } else if (req.url.startsWith('/show/bare')) {
    // A slideshow named by nothing but its media type.
    res.writeHead(200, { 'content-type': SLIDESHOW_MIME })
    res.end(ppsx)
  } else if (req.url.startsWith('/files/show.ppsx')) {
    // A slideshow at an address that ends in .ppsx.
    res.writeHead(200, { 'content-type': SLIDESHOW_MIME })
    res.end(ppsx)
  } else if (req.url === '/start') {
    res.writeHead(200, { 'content-type': 'text/html' })
    res.end('<!doctype html><title>start</title>')
  } else res.writeHead(404).end()
})
await new Promise((r) => server.listen(0, '127.0.0.1', r))
const port = server.address().port

const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
let failures = 0
const check = (name, ok, detail = '') => {
  console.log((ok ? 'PASS' : 'FAIL') + '  ' + name + (ok || !detail ? '' : '  (' + detail + ')'))
  if (!ok) failures++
}

// Starts the browser with the extension in a fresh profile and returns helpers bound to it, or
// null when the extension's service worker does not start.
async function launch(extDir, name) {
  // Downloads go to a folder of the test's own, never the user's Downloads folder.
  const profile = path.join(tmp, name)
  const downloadsDir = path.join(tmp, name + '-downloads')
  fs.mkdirSync(downloadsDir)
  fs.mkdirSync(path.join(profile, 'Default'), { recursive: true })
  fs.writeFileSync(path.join(profile, 'Default', 'Preferences'), JSON.stringify({ download: { default_directory: downloadsDir, prompt_for_download: false, directory_upgrade: true } }))

  const xdgConfig = path.join(tmp, name + '-config')
  fs.mkdirSync(xdgConfig)
  fs.writeFileSync(path.join(xdgConfig, 'user-dirs.dirs'), `XDG_DOWNLOAD_DIR="${downloadsDir}"\n`)
  const ctx = await chromium.launchPersistentContext(profile, {
    executablePath: browserPath,
    headless: false,
    // On Linux the browser also probes the user's download folder at start (from the XDG user
    // directories); give it a configuration where that folder is the test's own.
    env: { ...process.env, XDG_CONFIG_HOME: xdgConfig },
    args: [`--disable-extensions-except=${extDir}`, `--load-extension=${extDir}`, '--disable-features=DisableLoadExtensionCommandLineSwitch', '--headless=new'],
  })
  let sw = ctx.serviceWorkers()[0]
  if (!sw) sw = await ctx.waitForEvent('serviceworker', { timeout: 15000 }).catch(() => null)
  if (!sw) {
    await ctx.close()
    return null
  }
  const extId = new URL(sw.url()).host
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
  // Whether an instance of the extension's service worker is running.
  async function workerRunning() {
    const cdp = await ctx.newCDPSession(extPage)
    const { targetInfos } = await cdp.send('Target.getTargets')
    await cdp.detach()
    return targetInfos.some((t) => t.type === 'service_worker' && t.url.includes(extId))
  }
  // Stops the extension's service worker, as the browser does when it has been idle. True once
  // the browser reports it stopped (an event may start a new instance straight away).
  async function stopWorker() {
    const cdp = await ctx.newCDPSession(extPage)
    const versions = new Map()
    let stopped = false
    cdp.on('ServiceWorker.workerVersionUpdated', (e) => e.versions.forEach((v) => {
      versions.set(v.versionId, v)
      if (v.runningStatus === 'stopped' && v.scriptURL.includes(extId)) stopped = true
    }))
    await cdp.send('ServiceWorker.enable')
    for (let i = 0; i < 20 && ![...versions.values()].some((v) => v.runningStatus === 'running'); i++) await sleep(100)
    stopped = false
    for (const v of versions.values()) {
      if (v.runningStatus === 'running') await cdp.send('ServiceWorker.stopWorker', { versionId: v.versionId })
    }
    for (let t = 0; t < 10000 && !stopped; t += 100) await sleep(100)
    await cdp.detach()
    return stopped
  }
  // Starts the worker again with an event it listens to: an unrelated download.
  let wakeCount = 0
  async function wakeWorker() {
    await startDownload('http://127.0.0.1:' + port + '/note.txt?n=' + ++wakeCount)
    for (let t = 0; t < 10000; t += 100) {
      if (await workerRunning()) return true
      await sleep(100)
    }
    return false
  }
  // The handoff records waiting in IndexedDB for a viewer tab, and a way to add one.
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
  // Viewer tabs opened since `before` was taken. Tabs that were already open do not count, so a
  // check cannot pass on the tab an earlier check opened.
  const viewerPrefix = `chrome-extension://${extId}/viewer.html`
  const newViewers = (before) => ctx.pages().filter((p) => !before.has(p) && p.url().startsWith(viewerPrefix))
  // Waits for the viewer tab a caught download opens, and for it to finish opening the file. Once
  // the file is open the viewer rewrites its address to ?mode=recent&id=… (so a reload reopens
  // it), so the address the tab was opened with is read from its navigation entry, which
  // history.replaceState does not change.
  // Returns null, or { tab, opened: the address it was opened with, count: new viewer tabs }.
  async function newViewerTab(before, ready = SLIDE) {
    let tab = null
    for (let i = 0; i < 60 && !tab; i++) {
      tab = newViewers(before)[0] ?? null
      if (!tab) await sleep(250)
    }
    if (!tab) return null
    await tab.waitForSelector(ready, { timeout: 20000 }).catch(() => undefined)
    await tab.waitForURL(/[?&]mode=recent/, { timeout: 5000 }).catch(() => undefined)
    const opened = await tab.evaluate(() => performance.getEntriesByType('navigation')[0]?.name ?? '').catch(() => '')
    return { tab, opened, count: newViewers(before).length }
  }
  // The settings page, and the checkbox of one of its two options once it can be used.
  async function openSettings() {
    const page = await ctx.newPage()
    await page.goto(`chrome-extension://${extId}/viewer.html?mode=manual&settings=1`)
    const option = async (name) => {
      const box = page.getByRole('checkbox', { name })
      await box.waitFor()
      for (let i = 0; i < 40 && (await box.isDisabled()); i++) await sleep(100)
      return box
    }
    return { page, downloads: () => option(/^Open downloaded presentations/), pdfLinks: () => option(/^Open PDF links/) }
  }
  const redirectRules = () => api(() => chrome.declarativeNetRequest.getDynamicRules())
  // Waits until there are this many redirect rules; returns how many there are.
  async function ruleCount(expected) {
    let count = -1
    for (let i = 0; i < 40; i++) {
      count = (await redirectRules()).length
      if (count === expected) break
      await sleep(100)
    }
    return count
  }
  return { ctx, sw, api, openSettings, redirectRules, ruleCount, startDownload, stopWorker, wakeWorker, handoffKeys, putHandoff, downloadsFor, finishedDownload, newViewers, newViewerTab }
}

const main = await launch(ext, 'profile')
if (!main) {
  server.close()
  fs.rmSync(tmp, { recursive: true, force: true })
  if (explicit) {
    console.log('FAIL  the extension\'s service worker did not start in ' + browserPath + ' (CHROME_PATH)')
    process.exit(1)
  }
  console.log('SKIP  this browser did not load the extension: ' + browserPath)
  process.exit(0)
}
const { ctx, sw, api, openSettings, redirectRules, ruleCount, startDownload, stopWorker, wakeWorker, handoffKeys, putHandoff, downloadsFor, finishedDownload, newViewers, newViewerTab } = main
/** True if the tab was opened by the service worker with a stored download. */
const fromHandoff = (v) => !!v && /[?&]mode=intercepted&handoff=[^&]+/.test(v.opened)
const describe = (v) => (v ? `opened ${v.opened}, now ${v.tab.url()}, ${v.count} new viewer tab(s)` : 'no viewer tab')
/** True when the viewer tab opened from a download shows the file in one new tab. */
const opensOnce = async (v, selector = SLIDE) => fromHandoff(v) && v.count === 1 && (await v.tab.locator(selector).count()) > 0
{
  await new Promise((r) => setTimeout(r, 1500))
  const pdfUrl = 'http://127.0.0.1:' + port + '/files/test.pdf?x=1&y=2'
  check('PDF links are not taken over until chosen', (await redirectRules()).length === 0)
  const untouched = await ctx.newPage()
  await untouched.goto(pdfUrl).catch(() => undefined)
  await sleep(1000)
  check('a .pdf link stays in the browser by default', !untouched.url().includes('viewer.html'), untouched.url())

  // Updating from the version with one switch: access that was granted keeps downloads on.
  // This profile is a new install, so its stored choice is cleared to look like an old one.
  await api(() => chrome.storage.local.remove('openDownloads'))
  await sw.evaluate(() => self.__installed.forEach((fn) => fn({ reason: 'update' })))
  await sleep(1000)
  // Any website can send a tab to the viewer's address: with the option off, nothing is fetched.
  const direct = await ctx.newPage()
  await direct.goto(sw.url().replace('background.js', 'viewer.html?mode=url&src=') + pdfUrl)
  await direct.getByText('is off in Settings').waitFor({ timeout: 10000 }).catch(() => undefined)
  check('the viewer does not fetch a linked PDF while the option is off', (await direct.getByText('is off in Settings').count()) === 1 && (await direct.locator(SLIDE).count()) === 0)
  const settings = await openSettings()
  check('an update keeps downloads opening for whoever had access', await (await settings.downloads()).isChecked())
  check('an update leaves PDF links off', !(await (await settings.pdfLinks()).isChecked()) && (await ruleCount(0)) === 0)
  await (await settings.pdfLinks()).check()
  await ruleCount(2)
  const rules = await redirectRules()
  check('the PDF redirect rules are installed when website access exists', rules.length === 2, JSON.stringify(rules.map((r) => r.condition.regexFilter)))
  check('the redirect for web addresses applies to GET requests only', rules.some((r) => /https/.test(r.condition.regexFilter) && JSON.stringify(r.condition.requestMethods) === '["get"]'))
  // Private windows are left to the browser: the extension does not run there.
  check('the manifest keeps the extension out of private windows', mf.incognito === 'not_allowed', String(mf.incognito))
  // This permission works only where website access was granted, so it adds no warning at install.
  check('the redirect permission is declarativeNetRequestWithHostAccess', mf.permissions.includes('declarativeNetRequestWithHostAccess') && !mf.permissions.includes('declarativeNetRequest'), mf.permissions.join(', '))
  const page = await ctx.newPage()
  await page.goto(pdfUrl).catch(() => undefined)
  await page.waitForSelector('aside button[aria-label^=Slide]', { timeout: 15000 }).catch(() => undefined)
  check('opening a .pdf URL redirects to the viewer', page.url().startsWith('chrome-extension://') && page.url().includes('mode=url'), page.url())
  check('the query string of the link is kept', page.url().includes('?x=1&y=2'), page.url())
  check('the viewer draws the PDF pages', (await page.locator('aside button[aria-label^=Slide]').count()) === 2)

  // A web page at a .pdf address: the viewer says so and offers the page itself.
  const webPage = await ctx.newPage()
  await webPage.goto('http://127.0.0.1:' + port + '/page/terms.pdf?v=2').catch(() => undefined)
  const openOriginal = webPage.getByRole('button', { name: 'Open the original page' })
  await openOriginal.waitFor({ timeout: 15000 }).catch(() => undefined)
  check('a web page at a .pdf address gets an error offering the page', webPage.url().includes('mode=url') && (await openOriginal.count()) === 1, webPage.url())
  if (await openOriginal.count()) {
    await openOriginal.click()
    await webPage.waitForURL((u) => u.protocol === 'http:', { timeout: 15000 }).catch(() => undefined)
    await webPage.waitForLoadState().catch(() => undefined)
    await sleep(1000)
  }
  check('the original page then opens without being redirected', webPage.url().startsWith('http://') && (await webPage.getByText('Please sign in').count()) === 1, webPage.url())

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
  check('a PDF sent as a download opens in the viewer', (await opensOnce(dlViewer)) && (await dlViewer.tab.locator(SLIDE).count()) === 2, describe(dlViewer))
  // The address has no file name; the server's Content-Disposition gives it.
  const dlTitle = dlViewer ? await dlViewer.tab.title() : ''
  check('a PDF sent as a download keeps the name from Content-Disposition', dlTitle.includes('report.pdf'), dlTitle)
  const dlDone = await finishedDownload(dlUrl)
  check('a PDF sent as a download also completes as a normal download', !!dlDone && dlDone.exists, JSON.stringify(await downloadsFor(dlUrl)))

  // A web page at a .pdf address, downloaded: its bytes are not a PDF, so the viewer stays out
  // of the way and the download completes as usual.
  const pageUrl = 'http://127.0.0.1:' + port + '/page/report.pdf'
  const beforePage = new Set(ctx.pages())
  await startDownload(pageUrl)
  const pageDone = await finishedDownload(pageUrl)
  await sleep(2000)
  const pageViewers = newViewers(beforePage)
  check('an HTML file at a .pdf address leaves a completed download', !!pageDone && pageDone.exists, JSON.stringify(await downloadsFor(pageUrl)))
  check('an HTML file at a .pdf address opens no viewer tab', pageViewers.length === 0, pageViewers.map((p) => p.url()).join(', '))

  // A presentation sent as application/octet-stream: undecided until the browser knows its name.
  const beforeOctet = new Set(ctx.pages())
  await startDownload('http://127.0.0.1:' + port + '/octet?id=3')
  const octetViewer = await newViewerTab(beforeOctet)
  check('a download with a generic media type is rechecked once its name is known', fromHandoff(octetViewer) && (await octetViewer.tab.locator(SLIDE).count()) > 0, describe(octetViewer))
  // Its name and media type change in separate events; only one viewer tab may open.
  await sleep(1500)
  const octetTabs = newViewers(beforeOctet)
  check('a download rechecked by several events opens one viewer tab', octetTabs.length === 1, String(octetTabs.length))

  // A .ppsx opens straight into the slideshow, on its first slide. One whose address has no
  // extension keeps its real name, so it opens as a slideshow too.
  for (const [label, url, navigate] of [
    ['at a .ppsx address', 'http://127.0.0.1:' + port + '/files/show.ppsx', true],
    ['named by Content-Disposition', 'http://127.0.0.1:' + port + '/show/named?id=4', false],
    ['named only by its media type', 'http://127.0.0.1:' + port + '/show/bare?id=4', false],
  ]) {
    const before = new Set(ctx.pages())
    if (navigate) await (await ctx.newPage()).goto(url).catch(() => undefined)
    else await startDownload(url)
    const show = await newViewerTab(before, SHOW)
    const painted = show && await show.tab.locator(SHOW).evaluate((c) => {
      const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
      for (let i = 0; i < d.length; i += 4) if (d[i] < 240 || d[i + 1] < 240 || d[i + 2] < 240) return true
      return false
    }).catch(() => false)
    check(`a .ppsx ${label} opens as a slideshow showing its first slide`, (await opensOnce(show, SHOW)) && !!painted && (await show.tab.locator(SHOW).getAttribute('aria-label')) === 'Slide 1', describe(show))
    const done = await finishedDownload(url)
    check(`a .ppsx ${label} also completes as a normal download`, !!done && done.exists, JSON.stringify(await downloadsFor(url)))
  }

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
    check('a local .pptx (file://) opens in the viewer', await opensOnce(viewer), describe(viewer))
    check('a .pptx opens in the normal view, not the slideshow', !!viewer && (await viewer.tab.locator(SHOW).count()) === 0)
    // The file is already on the computer, so the browser's copy of it is cancelled. A small file
    // is often copied before the viewer has read it; that finished copy must then stay, so the
    // check accepts either outcome but no cancelled entry left behind and no erased copy.
    await sleep(500)
    const entries = await downloadsFor(pathToFileURL(sample).href)
    const ok = entries.length === 0 || (entries.length === 1 && entries[0].state === 'complete' && entries[0].exists)
    check('a local .pptx copy is cancelled, or kept if it had already finished', ok, JSON.stringify(entries))
  }

  // A download that is still waiting for its name when the browser stops the idle worker is
  // opened by the next worker. The test holds the name back until the worker has stopped.
  await sw.evaluate(() => {
    chrome.downloads.onDeterminingFilename.addListener((item, suggest) => {
      if (item.url.includes('/held')) return true // never answered: the name stays unknown
    })
  })
  const heldUrl = 'http://127.0.0.1:' + port + '/held?id=1'
  const beforeHeld = new Set(ctx.pages())
  await startDownload(heldUrl)
  for (let i = 0; i < 40 && !(await downloadsFor(heldUrl)).length; i++) await sleep(100)
  await sleep(500)
  const heldStopped = await stopWorker()
  const heldViewer = await newViewerTab(beforeHeld)
  check('the worker stopped while a download waited for its name', heldStopped)
  await sleep(1500)
  const heldTabs = newViewers(beforeHeld)
  check('a download pending across a worker restart opens one viewer tab', heldTabs.length === 1, String(heldTabs.length))
  check('a download pending when the worker stopped still opens in the viewer', fromHandoff(heldViewer) && (await heldViewer.tab.locator(SLIDE).count()) > 0, heldViewer ? describe(heldViewer) : JSON.stringify(await downloadsFor(heldUrl)))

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

  // Each option can be turned off on its own.
  const again = await openSettings()
  // A settings page follows changes made in another, so it cannot write old values back.
  const other = await openSettings()
  await (await other.pdfLinks()).uncheck()
  await sleep(500)
  check('an open settings page follows a change made in another', !(await (await again.pdfLinks()).isChecked()))
  await (await other.pdfLinks()).check()
  await ruleCount(2)
  await sleep(500)
  await (await again.pdfLinks()).uncheck()
  check('turning the PDF link option off removes the redirect', (await ruleCount(0)) === 0)
  check('turning PDF links off leaves downloads on', await (await again.downloads()).isChecked())
  await (await again.downloads()).uncheck()
  await sleep(500)
  const quietUrl = 'http://127.0.0.1:' + port + '/dl?id=11'
  const beforeQuiet = new Set(ctx.pages())
  await startDownload(quietUrl)
  await finishedDownload(quietUrl)
  await sleep(2000)
  check('with downloads turned off, a download opens no viewer tab', newViewers(beforeQuiet).length === 0)
}
await ctx.close()

// Access to one site only (the browser lets the user limit it): that site's files open here.
const partExt = path.join(tmp, 'ext-some-sites')
fs.cpSync(path.join(root, 'dist'), partExt, { recursive: true })
fs.writeFileSync(path.join(partExt, 'manifest.json'), JSON.stringify({ ...mf, host_permissions: ['http://127.0.0.1/*'] }))
const part = await launch(partExt, 'some-sites')
if (!part) check('the extension starts with access to one site', false)
else {
  const settings = await part.openSettings()
  check('the settings say when only some sites are allowed', (await settings.page.getByText('some sites only').count()) === 1)
  await (await settings.downloads()).check()
  await (await settings.pdfLinks()).check()
  check('the PDF rules are installed with access to some sites', (await part.ruleCount(2)) === 2)
  const allowed = await part.ctx.newPage()
  await allowed.goto('http://127.0.0.1:' + port + '/files/test.pdf').catch(() => undefined)
  await allowed.waitForSelector(SLIDE, { timeout: 15000 }).catch(() => undefined)
  check('a .pdf link on an allowed site opens in the viewer', (await allowed.locator(SLIDE).count()) === 2, allowed.url())
  const other = await part.ctx.newPage()
  await other.goto('http://localhost:' + port + '/files/test.pdf').catch(() => undefined)
  await sleep(1000)
  check('a .pdf link on another site stays in the browser', !other.url().includes('viewer.html'), other.url())
  const before = new Set(part.ctx.pages())
  await part.startDownload('http://127.0.0.1:' + port + '/dl?id=31')
  const viewer = await part.newViewerTab(before)
  check('a download from an allowed site opens in the viewer', !!viewer && (await viewer.tab.locator(SLIDE).count()) === 2, describe(viewer))
  const otherUrl = 'http://localhost:' + port + '/dl?id=32'
  const beforeOther = new Set(part.ctx.pages())
  await part.startDownload(otherUrl)
  const done = await part.finishedDownload(otherUrl)
  await sleep(2000)
  check('a download from another site is left to the browser', !!done && part.newViewers(beforeOther).length === 0)
  await part.ctx.close()
}

// Without website access (the manifest as shipped, nothing granted): a presentation download
// shows the "one more step" notice once per browser session, even after the worker restarts.
// This copy records notifications in a test database instead of showing them.
const plainExt = path.join(tmp, 'ext-no-access')
fs.cpSync(path.join(root, 'dist'), plainExt, { recursive: true })
const plainSw = path.join(plainExt, 'background.js')
fs.writeFileSync(plainSw, fs.readFileSync(plainSw, 'utf8').replace("'use strict';", `'use strict';
// The link menu cannot be clicked from a test: keep its listener, and note what it asks for.
self.__asked = []
chrome.permissions.request = (wanted) => { self.__asked.push(...wanted.origins); return Promise.resolve(false) }
{
  const add = chrome.contextMenus.onClicked.addListener.bind(chrome.contextMenus.onClicked)
  chrome.contextMenus.onClicked.addListener = (fn) => { self.__menu = fn; add(fn) }
}
chrome.notifications.create = (id, options) => new Promise((resolve) => {
  const open = indexedDB.open('opendeck_test', 1)
  open.onupgradeneeded = () => open.result.createObjectStore('notifications', { autoIncrement: true })
  open.onsuccess = () => {
    const tx = open.result.transaction('notifications', 'readwrite')
    tx.objectStore('notifications').add(id)
    tx.oncomplete = () => { open.result.close(); resolve(id) }
  }
})`))
const plain = await launch(plainExt, 'no-access')
if (!plain) check('the extension starts without website access', false)
else {
  const notices = () => plain.api(() => new Promise((resolve) => {
    const open = indexedDB.open('opendeck_test', 1)
    open.onupgradeneeded = () => open.result.createObjectStore('notifications', { autoIncrement: true })
    open.onsuccess = () => {
      const req = open.result.transaction('notifications').objectStore('notifications').getAll()
      req.onsuccess = () => { open.result.close(); resolve(req.result) }
    }
  }))
  const countNotices = async () => (await notices()).filter((id) => id === 'pptx-needs-access').length
  const firstUrl = 'http://127.0.0.1:' + port + '/dl?id=21'
  await plain.startDownload(firstUrl)
  const firstDone = await plain.finishedDownload(firstUrl)
  for (let t = 0; t < 5000 && (await countNotices()) === 0; t += 250) await sleep(250)
  check('a download without website access shows how to turn it on', (await countNotices()) === 1, JSON.stringify(await notices()))
  check('a download without website access completes normally', !!firstDone)
  const stopped = await plain.stopWorker()
  const secondUrl = 'http://127.0.0.1:' + port + '/dl?id=22'
  await plain.startDownload(secondUrl)
  await plain.finishedDownload(secondUrl)
  await sleep(2000)
  check('the worker stopped between the two downloads', stopped)
  check('the notice is not repeated after the worker restarts', (await countNotices()) === 1, JSON.stringify(await notices()))
  // A new install has nothing to migrate, however access is given before the next update.
  const fresh = await plain.api(() => chrome.storage.local.get('openDownloads'))
  check('a new install stores that downloads are not chosen yet', fresh.openDownloads === null, JSON.stringify(fresh))
  await plain.api(() => chrome.storage.local.set({ openPdfLinks: true }))
  await sleep(1000)
  check('without website access there is no PDF redirect, even when chosen', (await plain.ruleCount(0)) === 0)
  // A permission prompt appears only if it is asked for before the click handler first waits.
  const worker = plain.ctx.serviceWorkers().at(-1)
  const asked = await worker.evaluate(() => {
    self.__asked.length = 0
    self.__menu({ menuItemId: 'open-in-viewer', linkUrl: 'https://example.com:8443/a/deck.pptx' }, {})
    return [...self.__asked]
  })
  check('the link menu asks for the site within the click', JSON.stringify(asked) === '["https://example.com/*"]', JSON.stringify(asked))
  await plain.ctx.close()
}

server.close()
fs.rmSync(tmp, { recursive: true, force: true })
if (failures) process.exit(1)
console.log('All extension checks passed')
