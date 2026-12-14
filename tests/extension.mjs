// Loads the built extension in a real browser and checks the service worker's take-over:
// a .pdf URL (with a query string) is redirected to the viewer, which draws both pages, and
// PDF and PowerPoint downloads are caught, cancelled and opened in one new viewer tab
// (a .ppsx straight into the slideshow).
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

const pdf = path.join(tmp, 'test.pdf')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdf])

// A PowerPoint Show (.ppsx): the sample deck with the slideshow content type, as PowerPoint saves it.
const sample = path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx')
let ppsx = null
if (fs.existsSync(sample)) {
  const zip = await JSZip.loadAsync(fs.readFileSync(sample))
  const types = await zip.file('[Content_Types].xml').async('string')
  zip.file('[Content_Types].xml', types.replace('presentationml.presentation.main+xml', 'presentationml.slideshow.main+xml'))
  ppsx = await zip.generateAsync({ type: 'nodebuffer' })
}

const server = http.createServer((req, res) => {
  if (req.url.startsWith('/files/show.ppsx') && ppsx) {
    res.writeHead(200, { 'content-type': 'application/vnd.openxmlformats-officedocument.presentationml.slideshow' })
    res.end(ppsx)
  } else if (req.url.startsWith('/files/test.pdf')) {
    res.writeHead(200, { 'content-type': 'application/pdf' })
    res.end(fs.readFileSync(pdf))
  } else if (req.url.startsWith('/dl')) {
    // A download link: no .pdf in the address, sent as an attachment.
    res.writeHead(200, { 'content-type': 'application/pdf', 'content-disposition': 'attachment; filename="report.pdf"' })
    res.end(fs.readFileSync(pdf))
  } else res.writeHead(404).end()
})
await new Promise((r) => server.listen(0, '127.0.0.1', r))
const port = server.address().port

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
const viewerPrefix = sw.url().replace(/background\.js$/, 'viewer.html')
const SLIDE = 'aside button[aria-label^=Slide]'
const SHOW = '.fixed.inset-0.z-50 canvas[aria-label^="Slide"]'

// Waits for the viewer tab a caught download opens, and for it to finish opening the file.
// Tabs that were already open do not count, so a check cannot pass on the tab an earlier
// check opened. Once the file is open the viewer rewrites its address to ?mode=recent&id=…
// (so a reload reopens it), so the address the tab was opened with is read from its
// navigation entry, which history.replaceState does not change.
// Returns null, or { tab, opened: the address it was opened with, count: new viewer tabs }.
async function newViewerTab(before, ready = SLIDE) {
  const isNewViewer = (p) => !before.has(p) && p.url().startsWith(viewerPrefix)
  let tab = null
  for (let i = 0; i < 60 && !tab; i++) {
    tab = ctx.pages().find(isNewViewer) ?? null
    if (!tab) await new Promise((r) => setTimeout(r, 250))
  }
  if (!tab) return null
  await tab.waitForSelector(ready, { timeout: 20000 }).catch(() => undefined)
  await tab.waitForURL(/[?&]mode=recent/, { timeout: 5000 }).catch(() => undefined)
  const opened = await tab.evaluate(() => performance.getEntriesByType('navigation')[0]?.name ?? '').catch(() => '')
  return { tab, opened, count: ctx.pages().filter(isNewViewer).length }
}
/** True if the tab was opened by the service worker with a stored download. */
const fromHandoff = (v) => !!v && /[?&]mode=intercepted&handoff=[^&]+/.test(v.opened)
const describe = (v) => (v ? `opened ${v.opened}, now ${v.tab.url()}, ${v.count} new viewer tab(s)` : 'no viewer tab')
/** The browser's download list entries for a URL (a caught download is cancelled, or if already finished, erased). */
const downloadsOf = (url) => sw.evaluate((u) => chrome.downloads.search({}).then((all) => all.filter((d) => d.url === u || d.finalUrl === u).map((d) => d.state)), url)
{
  await new Promise((r) => setTimeout(r, 1500))
  const rules = await sw.evaluate(() => chrome.declarativeNetRequest.getDynamicRules())
  check('the PDF redirect rule is installed when website access exists', rules.length === 1)
  const page = await ctx.newPage()
  await page.goto('http://127.0.0.1:' + port + '/files/test.pdf?x=1&y=2').catch(() => undefined)
  await page.waitForSelector('aside button[aria-label^=Slide]', { timeout: 15000 }).catch(() => undefined)
  check('opening a .pdf URL redirects to the viewer', page.url().startsWith('chrome-extension://') && page.url().includes('mode=url'), page.url())
  check('the query string of the link is kept', page.url().includes('?x=1&y=2'), page.url())
  check('the viewer draws the PDF pages', (await page.locator('aside button[aria-label^=Slide]').count()) === 2)

  // A PDF sent as a download (attachment, no .pdf in the address): the download listener catches it.
  const dlPage = await ctx.newPage()
  await dlPage.goto('about:blank')
  const beforeDl = new Set(ctx.pages())
  const dlUrl = 'http://127.0.0.1:' + port + '/dl?id=7'
  await dlPage.evaluate((u) => { const a = document.createElement('a'); a.href = u; a.download = ''; document.body.append(a); a.click() }, dlUrl)
  const dlViewer = await newViewerTab(beforeDl)
  check('a PDF sent as a download opens in the viewer', fromHandoff(dlViewer) && dlViewer.count === 1 && (await dlViewer.tab.locator(SLIDE).count()) === 2, describe(dlViewer))
  const dlLeft = await downloadsOf(dlUrl)
  check('the caught download is removed from the download list', dlLeft.length === 0, 'download list has: ' + dlLeft.join(', '))

  // A PDF opened from the computer (a file:// address): redirected too.
  const local = await ctx.newPage()
  await local.goto(pathToFileURL(pdf).href).catch(() => undefined)
  await local.waitForSelector('aside button[aria-label^=Slide]', { timeout: 15000 }).catch(() => undefined)
  check('a local .pdf (file://) opens in the viewer', local.url().startsWith('chrome-extension://') && (await local.locator('aside button[aria-label^=Slide]').count()) === 2, local.url())

  // A PowerPoint file opened from the computer is a download in the browser: the extension catches it.
  if (fs.existsSync(sample)) {
    const nav = await ctx.newPage()
    const beforeNav = new Set(ctx.pages())
    await nav.goto(pathToFileURL(sample).href).catch(() => undefined)
    const viewer = await newViewerTab(beforeNav)
    check('a local .pptx (file://) opens in the viewer', fromHandoff(viewer) && viewer.count === 1 && (await viewer.tab.locator(SLIDE).count()) > 0, describe(viewer))
    check('a .pptx opens in the normal view, not the slideshow', !!viewer && (await viewer.tab.locator(SHOW).count()) === 0)

    // A PowerPoint Show from a website opens straight into the slideshow.
    const showUrl = 'http://127.0.0.1:' + port + '/files/show.ppsx'
    const web = await ctx.newPage()
    const beforeShow = new Set(ctx.pages())
    await web.goto(showUrl).catch(() => undefined)
    const show = await newViewerTab(beforeShow, SHOW)
    check('a .ppsx download opens in the viewer', fromHandoff(show) && show.count === 1, describe(show))
    const painted = show && await show.tab.locator(SHOW).evaluate((c) => {
      const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
      for (let i = 0; i < d.length; i += 4) if (d[i] < 240 || d[i + 1] < 240 || d[i + 2] < 240) return true
      return false
    }).catch(() => false)
    check('a .ppsx opens as a slideshow showing its first slide', !!painted && (await show.tab.locator(SHOW).getAttribute('aria-label')) === 'Slide 1', describe(show))
    const showLeft = await downloadsOf(showUrl)
    check('the caught .ppsx download is removed from the download list', showLeft.length === 0, 'download list has: ' + showLeft.join(', '))
  }
}
await ctx.close()
server.close()
fs.rmSync(tmp, { recursive: true, force: true })
if (failures) process.exit(1)
console.log('All extension checks passed')
