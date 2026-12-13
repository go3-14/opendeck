// tests/smoke.mjs
// End-to-end smoke test: opens the built viewer (dist/) in a real Chrome, loads
// the generated fixture deck, and checks what actually ends up on the canvas.
//
//   npm run build
//   npm test                      # fixture deck only
//   npm test -- path/to/decks     # also open every .pptx/.ppsx in a folder (or single files)
//
// Needs Google Chrome installed (or set CHROME_PATH). Exits non-zero on failure.

import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from 'playwright-core'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const dist = path.join(root, 'dist')
if (!fs.existsSync(path.join(dist, 'viewer.html'))) {
  console.error('dist/ is missing: run "npm run build" first.')
  process.exit(2)
}

// ─── Setup ────────────────────────────────────────────────────────────────────

const work = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-viewer-smoke-'))
const fixture = path.join(work, 'rich.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), fixture], { stdio: 'pipe' })

const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.woff2': 'font/woff2', '.png': 'image/png', '.json': 'application/json', '.mjs': 'text/javascript', '.wasm': 'application/wasm' }
const server = http.createServer((req, res) => {
  const file = path.join(dist, decodeURIComponent(new URL(req.url, 'http://x').pathname))
  if (!file.startsWith(dist) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
    res.writeHead(404).end()
    return
  }
  res.writeHead(200, { 'content-type': MIME[path.extname(file)] || 'application/octet-stream' })
  fs.createReadStream(file).pipe(res)
})
await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
const base = `http://127.0.0.1:${server.address().port}/viewer.html`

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
const browser = await chromium.launch({ executablePath, headless: true })

// ─── Tiny test harness ────────────────────────────────────────────────────────

let failures = 0
const check = (name, ok, detail = '') => {
  console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${ok || !detail ? '' : `  (${detail})`}`)
  if (!ok) {
    failures++
    // Shows up as an annotation on the GitHub Actions run (readable without a login)
    if (process.env.GITHUB_ACTIONS) console.log(`::error title=Smoke check failed::${name} ${detail}`.replace(/\n/g, ' '))
  }
}

// Console noise that is expected in headless runs.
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

/** Waits until the main canvas stops changing. Throws if it never does (about 5 s). */
async function settle(page, selector = 'main canvas') {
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
const openMenu = async (page) => {
  await page.waitForSelector('[role=menu]', { state: 'detached', timeout: 10000 })
  await page.click('button[aria-label="More actions"]')
  await page.waitForSelector('[role=menu][data-open]')
  await page.waitForFunction(() => {
    const m = document.querySelector('[role=menu][data-open]')
    return !!m && m.getAnimations({ subtree: true }).every((a) => a.playState !== 'running')
  })
}
const closeMenu = async (page) => {
  await page.keyboard.press('Escape')
  await page.waitForSelector('[role=menu]', { state: 'detached', timeout: 10000 })
}
const menuItem = (page, label) => page.locator('[role=menu][data-open] [role^=menuitem]', { hasText: label })

const pixel = (page, x, y, selector = 'main canvas') =>
  page.evaluate(([px, py, sel]) => {
    const c = document.querySelector(sel)
    const k = c.width / 960 // fixture slides are 960 pt wide
    return Array.from(c.getContext('2d').getImageData(Math.round(px * k), Math.round(py * k), 1, 1).data.slice(0, 3))
  }, [x, y, selector])

const near = (got, want, tol = 14) => got.every((v, i) => Math.abs(v - want[i]) <= tol)

async function countColour(page, box, rgb, tol = 14, selector = 'main canvas') {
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

async function openDeck(page, file) {
  await page.goto(base)
  await page.setInputFiles('input[type=file]', file)
  await page.waitForSelector('[aria-label="Slide 1"], [role=alert]', { timeout: 60000 })
}

// ─── 1. The generated fixture deck ────────────────────────────────────────────

try {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await openDeck(page, fixture)
  await page.waitForSelector('[aria-label="Slide 8"]')
  check('fixture opens with 8 slides', (await page.locator('aside button[aria-label^="Slide"]').count()) === 8)

  const slide = async (n) => {
    await page.click(`[aria-label="Slide ${n}"]`)
    await settle(page)
  }
  const expectPixel = async (n, x, y, want, label, tol) => {
    const got = await pixel(page, x, y)
    check(`slide ${n}: ${label}`, near(got, want, tol), `got ${got}, want ${want}`)
  }

  await slide(1)
  await expectPixel(1, 480, 525, [237, 125, 49], 'master strip drawn behind the slide')
  await expectPixel(1, 5, 200, [68, 114, 196], 'layout bar drawn behind the slide')
  await slide(2)
  await expectPixel(2, 180, 252, [68, 114, 196], 'group child scaled 3x (blue square)')
  await expectPixel(2, 396, 252, [112, 173, 71], 'group child scaled 3x (green circle)')
  await slide(3)
  await expectPixel(3, 180, 237, [255, 0, 0], 'picture cropped to its red quadrant', 30)
  await slide(4)
  await expectPixel(4, 10, 200, [17, 17, 17], 'colour-map override gives a dark background')
  await slide(5)
  await expectPixel(5, 205, 187, [220, 60, 60], 'large picture drawn', 45)
  await slide(6)
  await expectPixel(6, 162, 234, [255, 0, 0], 'static view shows every animated shape (red)')
  await expectPixel(6, 666, 234, [0, 112, 192], 'static view shows every animated shape (blue)')
  await slide(7)
  await expectPixel(7, 648, 240, [0, 176, 240], 'freeform shape filled')
  await expectPixel(7, 580, 255, [255, 255, 255], 'freeform corner is cut away')
  await expectPixel(7, 300, 320, [68, 114, 196], 'table style header fill')
  await expectPixel(7, 275, 130, [197, 90, 17], 'SmartArt fallback drawing') // a corner of "Step B", clear of its text
  const shadow = await pixel(page, 130, 427)
  check('slide 7: drop shadow below the rectangle', shadow.every((v) => v < 235), `got ${shadow}`)
  await slide(8)
  check('slide 8: column chart bars drawn', (await countColour(page, [29, 115, 317, 375], [255, 0, 0])) > 1500)
  check('slide 8: pie slices drawn', (await countColour(page, [648, 115, 936, 375], [255, 192, 0])) > 3000)
  check('slide 8: no "not supported" badge', (await countColour(page, [0, 100, 960, 400], [249, 115, 22], 4)) === 0)

  // Search
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'note')
  await page.waitForSelector('[role=search] li')
  check('search finds speaker notes', (await page.locator('[role=search] li').first().innerText()).includes('Slide 6'))
  await page.keyboard.press('Escape')

  // Slideshow: builds, then speaker notes
  await slide(6)
  await page.click('button:has-text("Present")')
  const show = '.fixed.inset-0.z-50 canvas[aria-label^="Slide"]'
  await page.waitForSelector(show)
  await settle(page, show)
  const redPlace = [162, 234]
  const isBlank = async () => near(await pixel(page, ...redPlace, show), [255, 255, 255], 6)
  check('slideshow starts with animated shapes hidden', await isBlank())
  await page.keyboard.press('ArrowRight')
  await settle(page, show)
  check('first click reveals the red square', near(await pixel(page, ...redPlace, show), [255, 0, 0], 20))
  await page.keyboard.press('ArrowRight')
  await settle(page, show)
  check('second click hides it again (exit effect)', await isBlank())
  await page.keyboard.press('s')
  await page.waitForSelector('aside[aria-label="Speaker view"]')
  check('speaker view shows notes', (await page.locator('aside[aria-label="Speaker view"]').innerText()).includes('First note line'))
  await page.keyboard.press('Escape')

  // Mouse wheel: changes slides in the viewer (Ctrl+wheel still zooms) and in the slideshow
  await slide(6)
  await page.mouse.move(700, 500)
  const counter = async () => (await page.locator('header').innerText()).match(/(\d+) \/ 8/)?.[0]
  await page.mouse.wheel(0, 120)
  await page.waitForTimeout(150)
  check('wheel down moves to the next slide', (await counter()) === '7 / 8', String(await counter()))
  await page.waitForTimeout(450)
  await page.mouse.wheel(0, -120)
  await page.waitForTimeout(150)
  check('wheel up moves to the previous slide', (await counter()) === '6 / 8', String(await counter()))
  await page.waitForTimeout(450)
  const zoomText = async () => (await page.locator('header').innerText()).match(/(\d+)%/)?.[1]
  const zoomBefore = await zoomText()
  await page.keyboard.down('Control')
  await page.mouse.wheel(0, -120)
  await page.keyboard.up('Control')
  await page.waitForTimeout(200)
  check('Ctrl+wheel zooms instead of changing slides', (await zoomText()) !== zoomBefore && (await counter()) === '6 / 8')
  await page.keyboard.press('0') // back to fit

  await page.click('button:has-text("Present")')
  await page.waitForSelector(show)
  await settle(page, show)
  await page.mouse.move(700, 400)
  await page.mouse.wheel(0, 120)
  await settle(page, show)
  check('slideshow: wheel down plays the next build', near(await pixel(page, ...redPlace, show), [255, 0, 0], 20))
  await page.waitForTimeout(450)
  await page.mouse.wheel(0, -120)
  await settle(page, show)
  check('slideshow: wheel up goes back a build', await isBlank())
  await page.keyboard.press('Escape')

  // Recent files are listed after reload
  await page.goto(base)
  await page.waitForSelector('section[aria-label="Recent files"] li')
  check('recent files listed on the start screen', (await page.locator('section[aria-label="Recent files"] li').count()) >= 1)

  check('no console errors or warnings on the fixture deck', problems.length === 0, problems.slice(0, 3).join(' | '))
  await page.close()
} catch (err) {
  check('fixture deck run', false, err.message)
}

// ─── 1b. Dark mode: slides are colour-inverted, pictures are not ──────────────

try {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, colorScheme: 'dark' })
  const problems = watch(page)
  await openDeck(page, fixture)
  await page.waitForSelector('[aria-label="Slide 8"]')
  const slide = async (n) => {
    await page.click(`[aria-label="Slide ${n}"]`)
    await settle(page)
  }
  check('dark: app theme follows the system', await page.evaluate(() => document.documentElement.classList.contains('dark')))
  await slide(1)
  const bg = await pixel(page, 900, 300)
  check('dark: a white slide background is drawn dark', bg.every((v) => v < 45), `got ${bg}`)
  const text = await countColour(page, [60, 120, 700, 200], [235, 235, 235], 40)
  check('dark: slide text is drawn light', text > 50, `light pixels: ${text}`)
  await slide(3)
  check('dark: pictures keep their colours', near(await pixel(page, 180, 237), [255, 0, 0], 30))
  await slide(4)
  const dk = await pixel(page, 10, 200)
  check('dark: a dark slide background becomes light', dk.every((v) => v > 190), `got ${dk}`)

  await slide(1)
  await openMenu(page)
  await menuItem(page, 'Invert slides in dark mode').click()
  await closeMenu(page)
  await settle(page)
  await page.waitForTimeout(300)
  check('dark: turning inversion off restores the authored colours', near(await pixel(page, 900, 300), [255, 255, 255], 6))

  await page.click('button[aria-label^="Theme"]')
  check('theme button switches away from auto', !(await page.getAttribute('button[aria-label^="Theme"]', 'aria-label')).includes('auto'))
  check('dark mode: no console errors', problems.length === 0, problems.join(' | '))
  await page.close()
} catch (err) {
  check('dark mode checks ran', false, String(err))
}

// ─── 1c. PDF files open in the same viewer ────────────────────────────────────

try {
  const pdf = path.join(work, 'test.pdf')
  execFileSync(process.execPath, [path.join(root, 'tests', 'make-pdf.mjs'), pdf], { stdio: 'pipe' })
  const pdfPixel = (page, x, y) =>
    page.evaluate(([cx, cy]) => {
      const c = document.querySelector('main canvas')
      const k = c.width / 612
      return Array.from(c.getContext('2d').getImageData(Math.round(cx * k), Math.round(cy * k), 1, 1).data.slice(0, 3))
    }, [x, y])

  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await openDeck(page, pdf)
  await page.waitForSelector('[aria-label="Slide 2"]', { timeout: 30000 })
  await settle(page)
  check('pdf: opens with two pages', (await page.locator('aside button[aria-label^=Slide]').count()) === 2)
  const red = await pdfPixel(page, 170, 340)
  check('pdf: a red rectangle is drawn', near(red, [255, 0, 0], 30), 'got ' + red)
  check('pdf: the page background is white', near(await pdfPixel(page, 500, 600), [255, 255, 255], 6))
  const ink = await page.evaluate(() => {
    const c = document.querySelector('main canvas')
    const k = c.width / 612
    const d = c.getContext('2d').getImageData(Math.round(72 * k), Math.round(56 * k), Math.round(400 * k), Math.round(50 * k)).data
    let n = 0
    for (let i = 0; i < d.length; i += 4) if (d[i] < 80 && d[i + 1] < 80 && d[i + 2] < 80) n++
    return n
  })
  check('pdf: heading text is drawn', ink > 100, 'dark pixels: ' + ink)
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'zebra')
  await page.waitForSelector('[role=search] li')
  check('pdf: search finds text on page 2', (await page.locator('[role=search] li').first().innerText()).includes('2'))
  await page.keyboard.press('Escape')
  await page.click('[aria-label="Slide 2"]')
  await settle(page)
  check('pdf: page 2 shows', (await page.locator('header').innerText()).includes('2 / 2'))
  check('pdf: no console errors', problems.length === 0, problems.join(' | '))
  await page.close()

  const dark = await browser.newPage({ viewport: { width: 1400, height: 900 }, colorScheme: 'dark' })
  await openDeck(dark, pdf)
  await settle(dark)
  const bg = await pdfPixel(dark, 500, 600)
  check('pdf: dark mode draws the page dark', bg.every((v) => v < 45), 'got ' + bg)
  await dark.close()
} catch (err) {
  check('pdf checks ran', false, String(err))
}

// ─── 1d. Text on the slide can be selected and copied ─────────────────────────

try {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await openDeck(page, fixture)
  await page.waitForSelector('[aria-label="Slide 8"]')
  await page.click('[aria-label="Slide 1"]')
  await settle(page)
  await page.waitForSelector('[data-text-layer=slide] span')
  const sameSize = await page.evaluate(() => {
    const layer = document.querySelector('[data-text-layer=slide]').getBoundingClientRect()
    const canvas = document.querySelector('main canvas').getBoundingClientRect()
    return Math.abs(layer.width - canvas.width) < 2 && Math.abs(layer.height - canvas.height) < 2
  })
  check('text layer covers exactly the slide canvas', sameSize)

  // Drag from the start of the title to its end with the real mouse.
  const title = await page.evaluate(() => {
    const spans = [...document.querySelectorAll('[data-text-layer=slide] span')]
    const words = spans.filter((s) => /Placeholder|inheritance/.test(s.textContent))
    const first = words[0].getBoundingClientRect()
    const last = words[words.length - 1].getBoundingClientRect()
    return { x1: first.left + 2, y1: first.top + first.height / 2, x2: last.right - 2, y2: last.top + last.height / 2 }
  })
  await page.mouse.move(title.x1, title.y1)
  await page.mouse.down()
  await page.mouse.move(title.x2, title.y2, { steps: 8 })
  await page.mouse.up()
  const picked = await page.evaluate(() => String(window.getSelection()))
  check('dragging over the title selects its words', /Placeholder\s+inheritance/.test(picked), JSON.stringify(picked))

  const all = await page.evaluate(() => document.querySelector('[data-text-layer=slide]').textContent)
  check('slide text includes the body bullets', all.includes('Placeholder inheritance') && all.length > 40, all.slice(0, 80))

  await page.click('[aria-label="Slide 3"]')
  await settle(page)
  await page.waitForFunction(() => document.querySelector('[data-text-layer=slide]')?.textContent.includes('Merged header'))
  check('table cell text can be selected', true)

  check('thumbnails have no text layer', (await page.locator('aside [data-text-layer]').count()) === 0)
  check('selectable text: no console errors', problems.length === 0, problems.join(' | '))
  await page.close()

  const pdf = path.join(work, 'test.pdf')
  const pdfPage = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  await openDeck(pdfPage, pdf)
  await settle(pdfPage)
  await pdfPage.waitForSelector('[data-text-layer=pdf] span', { timeout: 15000 })
  const pdfText = await pdfPage.evaluate(() => {
    const layer = document.querySelector('[data-text-layer=pdf]')
    const range = document.createRange()
    range.selectNodeContents(layer)
    const sel = window.getSelection()
    sel.removeAllRanges()
    sel.addRange(range)
    return String(sel)
  })
  check('pdf: the page text can be selected', pdfText.includes('Opendeck PDF test page one'), JSON.stringify(pdfText))
  await pdfPage.close()
} catch (err) {
  check('selectable text checks ran', false, String(err))
}

// ─── 1e. Download original, Export as PDF, Print orientation ────────────────────

try {
  const pdfIn = path.join(work, 'test.pdf')
  const same = (a, b) => Buffer.compare(fs.readFileSync(a), fs.readFileSync(b)) === 0
  const menu = async (page, label) => {
    await openMenu(page)
    return Promise.all([page.waitForEvent('download', { timeout: 120000 }), menuItem(page, label).click()]).then(([d]) => d)
  }

  const deck = await browser.newPage({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  const problems = watch(deck)
  await openDeck(deck, fixture)
  await deck.waitForSelector('[aria-label="Slide 8"]')

  const original = await menu(deck, 'Download original file')
  check('download original: keeps the file name', original.suggestedFilename() === 'rich.pptx', original.suggestedFilename())
  check('download original: the bytes are identical to the opened file', same(await original.path(), fixture))

  const exported = await menu(deck, 'Export as PDF')
  check('export as PDF: named after the file', exported.suggestedFilename() === 'rich.pdf', exported.suggestedFilename())
  const pdfPath = await exported.path()
  const raw = fs.readFileSync(pdfPath).toString('latin1')
  check('export as PDF: a PDF file', raw.startsWith('%PDF-') && raw.includes('%%EOF'))
  check('export as PDF: one page per slide', (raw.match(/\/Type \/Page /g) || []).length === 8)
  const boxes = [...raw.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)].map((m) => [Number(m[1]), Number(m[2])])
  check('export as PDF: every page has the slide size (960 x 540, landscape)', boxes.length === 8 && boxes.every(([w, h]) => w === 960 && h === 540), JSON.stringify(boxes[0]))

  // The exported file opens in the viewer, upright and not mirrored.
  const back = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const savedPdf = path.join(work, 'rich-exported.pdf') // the download path has no extension
  fs.copyFileSync(pdfPath, savedPdf)
  await openDeck(back, savedPdf)
  await back.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 })
  await back.click('[aria-label="Slide 2"]')
  await settle(back)
  const blueSquare = await back.evaluate(() => {
    const c = document.querySelector('main canvas')
    const k = c.width / 960
    const px = (x, y) => Array.from(c.getContext('2d').getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data.slice(0, 3))
    return { square: px(180, 252), circle: px(396, 252), mirrored: px(960 - 180, 252) }
  })
  check('exported PDF: the blue square is where the slide has it', near(blueSquare.square, [68, 114, 196], 30), String(blueSquare.square))
  check('exported PDF: the green circle is to its right (not mirrored)', near(blueSquare.circle, [112, 173, 71], 30), String(blueSquare.circle))
  await back.close()
  check('export and download: no console errors', problems.length === 0, problems.join(' | '))
  await deck.close()

  // A PDF that is already open: download gives it back unchanged, and there is no re-export.
  const doc = await browser.newPage({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  await openDeck(doc, pdfIn)
  await settle(doc)
  await openMenu(doc)
  check('PDF document: the menu has a "Download original PDF" item', (await menuItem(doc, 'Download original PDF').count()) === 1)
  check('PDF document: no "Export as PDF" item', (await menuItem(doc, 'Export as PDF').count()) === 0)
  await closeMenu(doc)
  const pdfBack = await menu(doc, 'Download original PDF')
  check('PDF document: the downloaded PDF is identical to the opened one', same(await pdfBack.path(), pdfIn))

  // Printing: a portrait page is printed on a portrait sheet.
  // The app's own window.print() would still be running when page.pdf() prints the page
  // ("Page is already being printed"), so it is stubbed out: this checks the print layout only.
  await doc.evaluate(() => { window.print = () => {} })
  await openMenu(doc)
  await menuItem(doc, 'Print…').click()
  await doc.waitForSelector('.print-pages img', { state: 'attached' })
  await doc.emulateMedia({ media: 'print' })
  const printInfo = await doc.evaluate(() => {
    const img = document.querySelector('.print-pages img')
    return { cls: img.className, page: getComputedStyle(img).page }
  })
  check('print: a portrait PDF page is marked portrait', printInfo.cls === 'portrait' && printInfo.page === 'portrait', JSON.stringify(printInfo))
  const printed = (await doc.pdf({ preferCSSPageSize: true })).toString('latin1')
  const sheet = /\/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]/.exec(printed)
  check('print: the printed sheet of a portrait PDF is portrait', !!sheet && Number(sheet[2]) > Number(sheet[1]), sheet ? sheet[0] : 'no MediaBox')
  await doc.close()
} catch (err) {
  check('download and export checks ran', false, String(err))
}

// ─── 2. Optional: your own decks (every deck must open and draw every slide) ──

const inputs = process.argv.slice(2)
const decks = inputs.flatMap((p) => {
  if (!fs.existsSync(p)) return []
  if (fs.statSync(p).isFile()) return [p]
  return fs.readdirSync(p).filter((f) => /\.(pptx|ppsx|pptm|potx)$/i.test(f)).map((f) => path.join(p, f))
})
for (const deck of decks) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  try {
    await openDeck(page, deck)
    const alert = await page.locator('[role=alert]').count()
    const slides = await page.locator('aside button[aria-label^="Slide"]').count()
    const plain = [] // slides drawn in one flat colour
    for (let n = 1; n <= Math.min(slides, 40); n++) {
      await page.click(`[aria-label="Slide ${n}"]`)
      await settle(page)
      const inked = await page.evaluate(() => {
        const c = document.querySelector('main canvas')
        const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
        let first = null
        for (let i = 0; i < d.length; i += 4 * 97) {
          const p = `${d[i]},${d[i + 1]},${d[i + 2]}`
          if (first === null) first = p
          else if (p !== first) return true
        }
        return false
      })
      if (!inked) plain.push(n)
    }
    const ok = !alert && slides > 0 && plain.length === 0 && !problems.some((p) => p.startsWith('pageerror'))
    const detail = [plain.length ? `plain slides: ${plain.join(', ')}` : '', ...problems.slice(0, 2)].filter(Boolean).join(' | ')
    check(`${path.basename(deck)}: ${slides} slides, ${plain.length} plain, ${problems.length} console messages`, ok, detail)
  } catch (err) {
    check(`${path.basename(deck)}`, false, err.message)
  }
  await page.close()
}

// ─── Done ─────────────────────────────────────────────────────────────────────

await browser.close()
server.close()
fs.rmSync(work, { recursive: true, force: true })
console.log(failures ? `\n${failures} check(s) failed` : '\nAll checks passed')
process.exit(failures ? 1 : 0)
