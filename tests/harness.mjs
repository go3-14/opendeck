// tests/harness.mjs
// Shared set-up and helpers for the end-to-end checks in tests/checks/.
// Importing this module builds the fixtures, serves dist/ on a local port and
// launches Chrome once; every check file shares them. tests/smoke.mjs runs the files.
//
// Besides dist/, the server serves src/renderer/ at /__renderer/ (plain ES modules,
// so a check can import the parser directly) and an empty page at /__blank.html.

import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from 'playwright-core'

export const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
export const dist = path.join(root, 'dist')
if (!fs.existsSync(path.join(dist, 'viewer.html'))) {
  console.error('dist/ is missing: run "npm run build" first.')
  process.exit(2)
}

// ─── Fixtures ─────────────────────────────────────────────────────────────────

/** Scratch folder for this run; removed when the process ends. */
export const work = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-viewer-smoke-'))
/** The generated 8-slide deck (tests/make-fixtures.mjs; contents in tests/README.md). */
export const fixture = path.join(work, 'rich.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), fixture], { stdio: 'pipe' })
/** A generated two-page PDF (tests/make-pdf.mjs). */
export const pdfFixture = path.join(work, 'test.pdf')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdfFixture], { stdio: 'pipe' })

// ─── Server ───────────────────────────────────────────────────────────────────

const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.woff2': 'font/woff2', '.png': 'image/png', '.json': 'application/json', '.mjs': 'text/javascript', '.wasm': 'application/wasm' }
const renderer = path.join(root, 'src', 'renderer')
const server = http.createServer((req, res) => {
  const pathname = decodeURIComponent(new URL(req.url, 'http://x').pathname)
  if (pathname === '/__blank.html') {
    res.writeHead(200, { 'content-type': 'text/html' }).end('<!doctype html><title>test</title><link rel="icon" href="data:,">')
    return
  }
  const [dir, rel] = pathname.startsWith('/__renderer/') ? [renderer, pathname.slice('/__renderer'.length)] : [dist, pathname]
  const file = path.join(dir, rel)
  if (!file.startsWith(dir) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
    res.writeHead(404).end()
    return
  }
  res.writeHead(200, { 'content-type': MIME[path.extname(file)] || 'application/octet-stream' })
  fs.createReadStream(file).pipe(res)
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
/** http://127.0.0.1:<port> */
export const origin = `http://127.0.0.1:${server.address().port}`
/** The viewer page. */
export const base = `${origin}/viewer.html`

// Also when a run is stopped early or crashes: each folder is about 26 MB, often in memory.
process.on('exit', () => fs.rmSync(work, { recursive: true, force: true }))
for (const signal of ['SIGINT', 'SIGTERM', 'SIGHUP']) process.on(signal, () => process.exit(1))

// ─── Browser ──────────────────────────────────────────────────────────────────

const chromePaths = [
  process.env.CHROME_PATH,
  'C:/Program Files/Google/Chrome/Application/chrome.exe',
  'C:/Program Files (x86)/Google/Chrome/Application/chrome.exe',
  '/usr/bin/google-chrome',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
].filter(Boolean)
const executablePath = chromePaths.find((p) => fs.existsSync(p))
if (!executablePath) {
  console.error('Chrome not found. Install Google Chrome or set CHROME_PATH.')
  process.exit(2)
}
export const browser = await chromium.launch({ executablePath, headless: true })

// ─── Tiny test harness ────────────────────────────────────────────────────────

let failures = 0
/** Records one check: prints PASS or FAIL with its name (and the detail on failure). */
export const check = (name, ok, detail = '') => {
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${ok || !detail ? '' : `  (${detail})`}`)
  if (!ok) {
    failures++
    // Shows up as an annotation on the GitHub Actions run (readable without a login)
    if (process.env.GITHUB_ACTIONS) console.log(`::error title=Smoke check failed::${name} ${detail}`.replace(/\n/g, ' '))
  }
}

/** Closes the browser and server, removes the scratch folder and exits (1 if any check failed). */
export async function finish() {
  await browser.close()
  server.close()
  console.log(failures ? `\n${failures} check(s) failed` : '\nAll checks passed')
  process.exit(failures ? 1 : 0)
}

// Console noise that is expected in headless runs.
const IGNORED = [/getImageData/, /requestFullscreen/, /willReadFrequently/]

/** Collects page errors and console errors/warnings; returns the (live) list. */
export function watch(page) {
  const problems = []
  page.on('pageerror', (err) => problems.push(`pageerror: ${err.message}`))
  page.on('console', (msg) => {
    if (msg.type() !== 'error' && msg.type() !== 'warning') return
    if (IGNORED.some((re) => re.test(msg.text()))) return
    problems.push(`${msg.type()}: ${msg.text()}`)
  })
  return problems
}

/** Waits until the main canvas stops changing. Throws if it never does (about 5 s). */
export async function settle(page, selector = 'main canvas') {
  let last = ''
  for (let i = 0; i < 40; i++) {
    const sig = await page.evaluate((sel) => {
      const c = document.querySelector(sel)
      if (!c || c.width === 300) return 'none'
      const g = c.getContext('2d')
      let s = `${c.width}x${c.height}:`
      for (let a = 1; a < 8; a++) for (let b = 1; b < 8; b++) s += Array.from(g.getImageData((c.width * a) / 8 | 0, (c.height * b) / 8 | 0, 1, 1).data).join(',') + ';'
      return s
    }, selector)
    if (sig !== 'none' && sig === last) return
    last = sig
    await page.waitForTimeout(120)
  }
  throw new Error(`settle: ${selector} ${last === 'none' ? 'was never drawn' : 'kept changing'}`)
}

// The menu fades and zooms in and out. Clicking an item while it animates fails with
// "element is not stable", or hits the copy of a menu that is closing and gets detached.
// So wait for any closing menu to go, then for the new one to finish opening.
export const openMenu = async (page) => {
  await page.waitForSelector('[role=menu]', { state: 'detached', timeout: 10000 })
  await page.click('button[aria-label="More actions"]')
  await page.waitForSelector('[role=menu][data-open]')
  await page.waitForFunction(() => {
    const m = document.querySelector('[role=menu][data-open]')
    return !!m && m.getAnimations({ subtree: true }).every((a) => a.playState !== 'running')
  })
}
export const closeMenu = async (page) => {
  await page.keyboard.press('Escape')
  await page.waitForSelector('[role=menu]', { state: 'detached', timeout: 10000 })
}
export const menuItem = (page, label) => page.locator('[role=menu][data-open] [role^=menuitem]', { hasText: label })

/** RGB of one point of a canvas, in slide points (fixture slides are 960 pt wide). */
export const pixel = (page, x, y, selector = 'main canvas') =>
  page.evaluate(([px, py, sel]) => {
    const c = document.querySelector(sel)
    const k = c.width / 960 // fixture slides are 960 pt wide
    return Array.from(c.getContext('2d').getImageData(Math.round(px * k), Math.round(py * k), 1, 1).data.slice(0, 3))
  }, [x, y, selector])

export const near = (got, want, tol = 14) => got.every((v, i) => Math.abs(v - want[i]) <= tol)

/** Number of pixels of a colour inside a box (in slide points) of a canvas. */
export async function countColour(page, box, rgb, tol = 14, selector = 'main canvas') {
  return page.evaluate(([b, want, t, sel]) => {
    const c = document.querySelector(sel)
    const k = c.width / 960
    const [x0, y0, x1, y1] = b.map((v) => Math.round(v * k))
    const d = c.getContext('2d').getImageData(x0, y0, x1 - x0, y1 - y0).data
    let n = 0
    for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - want[0]) < t && Math.abs(d[i + 1] - want[1]) < t && Math.abs(d[i + 2] - want[2]) < t) n++
    return n
  }, [box, rgb, tol, selector])
}

/** Opens the viewer and feeds it a file; resolves when slide 1 (or an error) shows. */
export async function openDeck(page, file) {
  await page.goto(base)
  await page.setInputFiles('input[type=file]', file)
  await page.waitForSelector('[aria-label="Slide 1"], [role=alert]', { timeout: 60000 })
}

/** Opens the fixture deck in a new page and waits for all 8 slides. Returns the page and its console problems. */
export async function openFixture(options = {}) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, ...options })
  const problems = watch(page)
  await openDeck(page, fixture)
  await page.waitForSelector('[aria-label="Slide 8"]')
  return { page, problems }
}

/** Shows slide n in the viewer (by its thumbnail) and waits for it to be drawn. */
export async function showSlide(page, n) {
  await page.click(`[aria-label="Slide ${n}"]`)
  await settle(page)
}

/** The selector of the slideshow's slide canvas. */
export const SHOW = '.fixed.inset-0.z-50 canvas[aria-label^="Slide"]'
