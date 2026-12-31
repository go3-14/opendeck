// Checks real presentations through the built viewer. Not part of `npm test` or CI.
//
//   npm run build
//   node tests/real/slides.mjs <folder> <output folder> [--jobs=4]
//
// For every file: show every slide, record errors and blank slides, and write the first ten
// beside LibreOffice's picture of them (pictures/<file>/NN.png: Opendeck left, LibreOffice
// right) with a difference score. The score only sorts files for a person to look at; it is
// not pass or fail. Writes results.json and summary.md.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import pixelmatch from 'pixelmatch'
import { PNG } from 'pngjs'
import { base, browser, origin, watch, work } from '../harness.mjs'
import { args, firstLine, limit, pdfPages, pool, report, toPdf } from './lib.mjs'

const { files, output, jobs } = args('node tests/real/slides.mjs <folder> <output folder>', 'pptx|pptm|ppsx|ppsm|potx|potm')
const PICTURES = 10
const SLIDE = 'main canvas[aria-label="Current slide"]'
const thumb = (i) => `[aria-label="Slide ${i}"], [aria-label="Slide ${i} (hidden)"]`

/** What the canvas shows: its picture, and whether it is one flat colour. */
const look = (page, picture) => page.evaluate(([selector, wanted]) => {
  const c = document.querySelector(selector)
  const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
  let other = 0
  for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - d[0]) + Math.abs(d[i + 1] - d[1]) + Math.abs(d[i + 2] - d[2]) > 12) other++
  return {
    width: c.width, height: c.height, error: !!c.dataset.renderError,
    blank: other < (d.length / 4) * 0.0005,
    png: wanted ? c.toDataURL('image/png').split(',')[1] : null,
  }
}, [SLIDE, picture])

/** Shows every slide, filling `result` as it goes so that a time limit keeps what was seen. */
async function inViewer(file, result, page) {
  await page.goto(base)
  const start = Date.now()
  await page.setInputFiles('input[type=file]', file)
  await page.waitForSelector(`${thumb(1)}, [role=alert]`, { timeout: 45000 })
  result.loadMs = Date.now() - start
  result.openAlert = (await page.locator('[role=alert]').allInnerTexts()).join(' ').trim()
  if (!await page.locator(thumb(1)).count()) return
  result.opened = true
  // A .ppsx opens in the slideshow.
  if (/\.pps[xm]$/i.test(file)) await page.keyboard.press('Escape')
  result.slides = await page.locator('aside button[aria-label^="Slide "]').count()
  for (let i = 1; i <= result.slides; i++) {
    const before = await page.evaluate((selector) => {
      const c = document.querySelector(selector)
      delete c.dataset.renderError
      return c.__drawn ?? 0
    }, SLIDE)
    // The first slide is already shown.
    if (i > 1) await page.locator(thumb(i)).click({ timeout: 10000 })
    const drawn = await page.waitForFunction(([selector, n]) => {
      const c = document.querySelector(selector)
      return c.dataset.renderError || (c.__drawn ?? 0) > n
    }, [SLIDE, i > 1 ? before : 0], { timeout: 10000 }).then(() => true, () => false)
    if (!drawn) { result.notDrawn.push(i); continue }
    const seen = await look(page, i <= PICTURES)
    result.seen = i
    if (seen.error) result.renderErrors.push(i)
    if (seen.blank) result.blank.push(i)
    if (seen.png) result.ours.push({ slide: i, ...seen, hidden: await page.locator(thumb(i)).getAttribute('data-hidden-slide') !== null })
  }
}

/** Mean difference of two pictures of one size, 0 to 100, over 8×8 blocks so that font edges count little. */
function difference(a, b) {
  let total = 0
  let blocks = 0
  for (let y = 0; y < a.height; y += 8) {
    for (let x = 0; x < a.width; x += 8) {
      const sum = [0, 0, 0, 0, 0, 0]
      let n = 0
      for (let dy = y; dy < Math.min(y + 8, a.height); dy++) {
        for (let dx = x; dx < Math.min(x + 8, a.width); dx++) {
          const i = (dy * a.width + dx) * 4
          for (let k = 0; k < 3; k++) { sum[k] += a.data[i + k]; sum[k + 3] += b.data[i + k] }
          n++
        }
      }
      total += (Math.abs(sum[0] - sum[3]) + Math.abs(sum[1] - sum[4]) + Math.abs(sum[2] - sum[5])) / n / 3
      blocks++
    }
  }
  return (total / blocks / 255) * 100
}

function sideBySide(a, b) {
  const gap = 8
  const out = new PNG({ width: a.width * 2 + gap, height: a.height })
  for (let i = 0; i < out.data.length; i += 4) out.data.set([255, 0, 255, 255], i)
  PNG.bitblt(a, out, 0, 0, a.width, a.height, 0, 0)
  PNG.bitblt(b, out, 0, 0, b.width, b.height, a.width + gap, 0)
  return PNG.sync.write(out)
}

async function compare(file, result, scratch) {
  // Hidden slides are exported too, so that page n is slide n.
  const filter = 'impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
  // LibreOffice does not recognise every valid deck by itself (our demo deck), so say what it is.
  const pdf = await toPdf(file, scratch, filter).catch(() => toPdf(file, scratch, filter, 'Impress Office Open XML'))
  result.officePages = pdfPages(pdf)
  const dir = path.join(output, 'pictures', path.basename(file))
  fs.mkdirSync(dir, { recursive: true })
  for (const ours of result.ours) {
    if (ours.slide > result.officePages) break
    const prefix = path.join(scratch, `page-${ours.slide}`)
    execFileSync('pdftoppm', ['-png', '-singlefile', '-f', String(ours.slide), '-l', String(ours.slide),
      '-scale-to-x', String(ours.width), '-scale-to-y', String(ours.height), pdf, prefix], { timeout: 30000 })
    const theirs = PNG.sync.read(fs.readFileSync(`${prefix}.png`))
    const mine = PNG.sync.read(Buffer.from(ours.png, 'base64'))
    const flat = theirs.data.every((v, i) => Math.abs(v - theirs.data[i % 4]) <= 3)
    result.compared.push({
      slide: ours.slide,
      score: Number(difference(mine, theirs).toFixed(2)),
      pixels: Number((pixelmatch(mine.data, theirs.data, null, mine.width, mine.height, { threshold: 0.2 }) / (mine.width * mine.height) * 100).toFixed(1)),
      blankHereOnly: ours.blank && !flat,
    })
    fs.writeFileSync(path.join(dir, `${String(ours.slide).padStart(2, '0')}.png`), sideBySide(mine, theirs))
  }
}

function judge(result) {
  const all = []
  const list = (slides) => `slide ${slides.slice(0, 8).join(', ')}${slides.length > 8 ? '…' : ''}`
  if (result.failure) all.push([0, 'check failed', result.failure])
  if (result.errors.length) all.push([0, 'error', result.errors[0]])
  if (!result.opened && !result.failure) all.push([result.timeout ? 0 : 1, result.timeout ? 'timed out' : 'did not open', result.timeout ?? (result.openAlert || 'no slides')])
  if (result.opened && result.timeout) all.push([1, 'timed out', `${result.timeout}: ${result.seen} of ${result.slides} slides seen`])
  if (result.renderErrors.length) all.push([1, 'render error', list(result.renderErrors)])
  if (result.notDrawn.length) all.push([1, 'not drawn', list(result.notDrawn)])
  const blank = result.compared.filter((c) => c.blankHereOnly).map((c) => c.slide)
  if (blank.length) all.push([1, 'blank here only', list(blank)])
  if (result.opened && result.officePages && result.officePages !== result.slides) all.push([2, 'slide count', `${result.slides} here, ${result.officePages} in LibreOffice`])
  if (result.outside.length) all.push([1, 'outside request', result.outside[0]])
  if (result.consoleProblems.length) all.push([2, 'console', result.consoleProblems[0]])
  if (result.officeError) all.push([3, 'no LibreOffice picture', result.officeError])
  const worst = [...result.compared].sort((a, b) => b.score - a.score)[0]
  result.score = worst?.score ?? 0
  all.sort((a, b) => a[0] - b[0])
  result.rank = all[0]?.[0] ?? 4
  result.status = all[0]?.[1] ?? 'ok'
  result.reasons = all.map((r) => `${r[1]}: ${r[2]}`)
  if (worst) result.reasons.push(`most different: slide ${worst.slide}, score ${worst.score}`)
}

const results = []
await pool(files, jobs, async (file) => {
  const result = { file: path.basename(file), opened: false, slides: 0, seen: 0, errors: [], outside: [], blank: [], renderErrors: [], notDrawn: [], ours: [], compared: [] }
  const scratch = fs.mkdtempSync(path.join(work, 'real-'))
  let context
  let problems = []
  try {
    context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
    await context.route((url) => url.origin !== origin && /^https?:$/.test(url.protocol), (route) => {
      result.outside.push(route.request().url().slice(0, 120))
      return route.abort()
    })
    // Counts the finished slides put on a canvas, as a redraw can look like the one before.
    await context.addInitScript(() => {
      const draw = CanvasRenderingContext2D.prototype.drawImage
      CanvasRenderingContext2D.prototype.drawImage = function (...a) {
        this.canvas.__drawn = (this.canvas.__drawn ?? 0) + 1
        return draw.apply(this, a)
      }
    })
    const page = await context.newPage()
    problems = watch(page)
    page.on('crash', () => result.errors.push('the page crashed'))
    try {
      await limit(inViewer(file, result, page))
    } catch (err) {
      if (/^time limit/.test(err.message)) result.timeout = err.message
      else result.failure = firstLine(err)
    }
  } catch (err) {
    result.errors.push(`check script: ${firstLine(err)}`)
  }
  await context?.close().catch(() => {})
  result.consoleProblems = [...new Set(problems.map((p) => p.slice(0, 300)))]
  if (result.opened) await compare(file, result, scratch).catch((err) => { result.officeError = firstLine(err) })
  result.ours = undefined
  judge(result)
  fs.rmSync(scratch, { recursive: true, force: true })
  results.push(result)
  report(output, 'Presentations', results)
  console.log(`${results.length}/${files.length}  ${result.file}: ${result.status}`)
})
await browser.close()
process.exit(0)
