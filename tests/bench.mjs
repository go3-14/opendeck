// tests/bench.mjs
// Load-time benchmark: how long until the slide list appears and until the first
// slide is on screen, for each deck, in real Chrome.
//
//   npm run build
//   npm run bench                        fixture deck, sample deck, generated 300-slide deck
//                                        and generated 500-page PDF
//   npm run bench -- path/to/decks       also every .pptx/.ppsx/.pdf in a folder (or single files)
//   npm run bench -- --runs 7            repetitions per deck (default 5, median is reported)
//   npm run bench -- --dist other/dist   time another build (e.g. an older commit's dist/)
//
// Also times the 200-page Word report (tests/word sample 25-long-report.docx): until its first
// page is drawn, and until every page is laid out (the page count is then final).

import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { launchChrome } from '../scripts/chrome.mjs'
import { makeStressDeck } from './make-stress-deck.mjs'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const args = process.argv.slice(2)
const option = (name) => {
  const i = args.indexOf(name)
  return i >= 0 ? args[i + 1] : undefined
}
const runs = Math.max(1, parseInt(option('--runs'), 10) || 5)
const dist = path.resolve(option('--dist') ?? path.join(root, 'dist'))
const extra = args.filter((a, i) => !a.startsWith('--') && !['--runs', '--dist'].includes(args[i - 1]))
if (!fs.existsSync(path.join(dist, 'viewer.html'))) {
  console.error(`${dist} has no viewer.html: run "npm run build" first.`)
  process.exit(2)
}

// pdf.js loads its worker as a module (.mjs) and its decoders as .wasm; a browser refuses
// a module worker sent with the wrong type, so PDFs would never open.
const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.woff2': 'font/woff2', '.png': 'image/png', '.json': 'application/json', '.wasm': 'application/wasm' }
async function serve(dir) {
  const server = http.createServer((req, res) => {
    const file = path.join(dir, decodeURIComponent(new URL(req.url, 'http://x').pathname))
    if (!file.startsWith(dir) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
      res.writeHead(404).end()
      return
    }
    res.writeHead(200, { 'content-type': MIME[path.extname(file)] || 'application/octet-stream' })
    fs.createReadStream(file).pipe(res)
  })
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
  return { url: `http://127.0.0.1:${server.address().port}`, close: () => server.close() }
}

/** Last-page marker of the generated PDF, to check that search still reaches it. */
const MARKER = 'quokka'

/**
 * Writes a PDF of `count` Letter pages, each with 40 lines of text (a text-heavy report);
 * the last page also has the word MARKER.
 */
function writeLongPdf(file, count) {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
  const kids = []
  for (let n = 1; n <= count; n++) {
    const lines = []
    for (let l = 0; l < 40; l++) lines.push(`(Page ${n}, line ${l + 1}: the quarterly figures are summarised in the table below.) Tj 0 -16 Td`)
    if (n === count) lines.push(`(Last page ${MARKER}) Tj`)
    const body = `BT /F1 11 Tf 72 740 Td ${lines.join(' ')} ET`
    objects.push(`<< /Length ${body.length} >>\nstream\n${body}\nendstream`)
    const content = objects.length
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${content} 0 R /Resources << /Font << /F1 3 0 R >> >> >>`)
    kids.push(`${objects.length} 0 R`)
  }
  objects[1] = `<< /Type /Pages /Kids [${kids.join(' ')}] /Count ${count} >>`
  let out = '%PDF-1.4\n'
  const offsets = []
  objects.forEach((body, i) => {
    offsets.push(out.length)
    out += `${i + 1} 0 obj\n${body}\nendobj\n`
  })
  const xref = out.length
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  for (const o of offsets) out += `${String(o).padStart(10, '0')} 00000 n \n`
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`
  fs.writeFileSync(file, out, 'latin1')
}

const work = fs.mkdtempSync(path.join(os.tmpdir(), 'opendeck-bench-'))
const fixture = path.join(work, 'rich.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), fixture], { stdio: 'pipe' })

const decks = [
  ['fixture (8 slides, 25 MB)', fixture],
  ['sample deck', path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx')],
]
const stress = path.join(work, 'stress.pptx')
fs.writeFileSync(stress, await makeStressDeck(300))
decks.push(['stress (300 slides)', stress])
const longPdf = path.join(work, 'long.pdf')
writeLongPdf(longPdf, 500)
decks.push(['PDF (500 text pages)', longPdf])
for (const p of extra) {
  const full = path.resolve(p)
  const files = fs.statSync(full).isDirectory()
    ? fs.readdirSync(full).filter((f) => /\.(pptx|ppsx|pdf)$/i.test(f)).map((f) => path.join(full, f))
    : [full]
  for (const f of files) decks.push([path.basename(f), f])
}

const median = (xs) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)]

const server = await serve(dist)
const browser = await launchChrome()
const rows = []
let searchFound = null

for (const [label, file] of decks) {
  const size = fs.statSync(file).size
  const list = []
  const first = []
  let slides = 0
  for (let i = 0; i < runs; i++) {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await page.goto(`${server.url}/viewer.html?mode=manual`)
    const input = page.locator('input[type=file]')
    const t0 = Date.now()
    await input.setInputFiles(file)
    await page.waitForSelector('[aria-label="Slide 1"], [role=alert]', { timeout: 120000 })
    list.push(Date.now() - t0)
    await page.waitForFunction(() => {
      const c = document.querySelector('main canvas')
      return !!c && c.width !== 300
    }, null, { timeout: 120000, polling: 10 })
    first.push(Date.now() - t0)
    slides = await page.locator('aside button[aria-label^="Slide"]').count()
    // Once per deck: search must still find the last page's text (read lazily since #28).
    if (file === longPdf && i === 0) {
      await page.keyboard.press('Control+f')
      await page.fill('[role=search] input', MARKER)
      const found = await page.waitForSelector('[role=search] li', { timeout: 120000 }).then(() => page.locator('[role=search] li').first().innerText(), () => '')
      searchFound = found.includes(`Slide ${slides}`)
    }
    await page.close()
  }
  rows.push({ deck: label.length > 34 ? `${label.slice(0, 31)}...` : label, slides, MB: +(size / 1048576).toFixed(1), 'list ms': median(list), 'first slide ms': median(first) })
}

// ─── Word report ──────────────────────────────────────────────────────────────

const wordDir = path.join(work, 'word')
execFileSync(process.execPath, [path.join(root, 'tests', 'word', 'make-samples.mjs'), wordDir], { stdio: 'pipe' })
const longReport = path.join(wordDir, '25-long-report.docx')
const wordFirst = []
const wordAll = []
let wordPages = 0
for (let i = 0; i < runs; i++) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  await page.goto(`${server.url}/viewer.html`)
  const t0 = Date.now()
  await page.locator('input[type=file]').setInputFiles(longReport)
  await page.waitForSelector('.opendeck-word-pages .docx-page', { timeout: 120000 })
  wordFirst.push(Date.now() - t0)
  // The page count in the header reads "of N" only once every page is laid out.
  await page.waitForFunction(() => /of \d+$/.test(document.querySelector('button[aria-label^="Go to page"]')?.getAttribute('aria-label') || ''), null, { timeout: 120000, polling: 20 })
  wordAll.push(Date.now() - t0)
  wordPages = await page.getAttribute('button[aria-label^="Go to page"]', 'aria-label').then((label) => Number(label.match(/ of (\d+)$/)[1]))
  await page.close()
}
const wordRow = { document: '25-long-report.docx', pages: wordPages, 'first page ms': median(wordFirst), 'all pages ms': median(wordAll) }

await browser.close()
server.close()
fs.rmSync(work, { recursive: true, force: true })

console.log(`\nMedian of ${runs} runs (list = slide list shown, first slide = first slide drawn)\n`)
console.table(rows)
console.log(`\nWord report, median of ${runs} runs (first page = first page drawn, all pages = page count final)\n`)
console.table([wordRow])
console.log(`dist: ${dist}`)
if (searchFound !== null) console.log(`Search for "${MARKER}" in the 500-page PDF ${searchFound ? 'found it on the last page' : 'did NOT find it on the last page'}`)
