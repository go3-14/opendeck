// PDF files open in the same viewer: drawing, search, paging and dark mode. Page text
// is read only when it is needed, and a PDF is freed when another file replaces it.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, closeMenu, fixture, menuItem, near, openDeck, openMenu, pdfFixture as pdf, settle, watch, work } from '../harness.mjs'

const LONG_PAGES = 40

/** Writes a PDF of `count` pages; page n reads "Long file page n", the last also "quokka". */
function writeLongPdf(file, count) {
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', '', '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>']
  const kids = []
  for (let n = 1; n <= count; n++) {
    const words = n === count ? `Long file page ${n} quokka` : `Long file page ${n}`
    const body = `BT /F1 28 Tf 72 700 Td (${words}) Tj ET`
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

// Runs before the viewer's scripts: records which pages pdf.js was asked for text
// (the GetTextContent message to its worker) and how many workers were created and
// terminated (pdf.js ends a document's worker when the document is destroyed).
const SPY = () => {
  const spy = { textPages: new Set(), created: 0, terminated: 0 }
  window.__pdfSpy = spy
  const Native = window.Worker
  window.Worker = class extends Native {
    constructor(...args) {
      super(...args)
      spy.created++
    }
    postMessage(msg, ...rest) {
      if (msg && msg.action === 'GetTextContent') spy.textPages.add(msg.data?.pageIndex)
      return super.postMessage(msg, ...rest)
    }
    terminate() {
      spy.terminated++
      return super.terminate()
    }
  }
}
const spy = (page) => page.evaluate(() => ({ ...window.__pdfSpy, textPages: [...window.__pdfSpy.textPages] }))
const counter = (page) => page.locator('header').innerText()

/** Opening reads no page text up front; search, copy and Markdown still cover every page. */
async function lazyTextChecks(long) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await context.addInitScript(SPY)
  const page = await context.newPage()
  const problems = watch(page)
  await openDeck(page, long)
  await page.waitForSelector(`[aria-label="Slide ${LONG_PAGES}"]`, { timeout: 30000 })
  await settle(page)
  await page.waitForTimeout(500)
  const atOpen = (await spy(page)).textPages
  check('pdf (lazy text): opening reads the text of the shown page only', atOpen.length <= 1, `text read for pages ${atOpen.join(',')}`)

  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'quokka')
  await page.waitForSelector('[role=search] li', { timeout: 30000 })
  const hits = await page.locator('[role=search] li').allInnerTexts()
  check('pdf (lazy text): search finds text on the last page', hits.length === 1 && hits[0].includes(`Slide ${LONG_PAGES}`), JSON.stringify(hits))
  check('pdf (lazy text): search moves to the last page', (await counter(page)).includes(`${LONG_PAGES} / ${LONG_PAGES}`), await counter(page))
  await page.fill('[role=search] input', 'long file page')
  await page.waitForFunction((n) => document.querySelectorAll('[role=search] li').length === n, LONG_PAGES, { timeout: 30000 }).catch(() => undefined)
  check('pdf (lazy text): search matches every page', (await page.locator('[role=search] li').count()) === LONG_PAGES)
  await page.keyboard.press('Escape')

  await openMenu(page)
  await menuItem(page, 'Copy text outline').click()
  await page.waitForFunction(() => navigator.clipboard.readText().then((t) => t.includes('quokka')), null, { timeout: 30000 }).catch(() => undefined)
  const copied = await page.evaluate(() => navigator.clipboard.readText())
  check('pdf (lazy text): the copied outline has every page\'s text',
    copied.includes('Long file page 1\n') && copied.includes(`Slide ${LONG_PAGES}\nLong file page ${LONG_PAGES} quokka`), JSON.stringify(copied.slice(-120)))

  await openMenu(page)
  const [download] = await Promise.all([page.waitForEvent('download', { timeout: 60000 }), menuItem(page, 'Export as Markdown').click()])
  const md = fs.readFileSync(await download.path(), 'utf8')
  const sections = md.split(/^(?=## )/m).filter((s) => s.startsWith('## Page'))
  check('pdf (lazy text): Markdown has a section with text for every page',
    sections.length === LONG_PAGES && sections.every((s, i) => s.includes(`Long file page ${i + 1}`)) && sections.at(-1).includes('quokka'),
    `${sections.length} sections; last: ${JSON.stringify(sections.at(-1))}`)
  check('pdf (lazy text): no console errors', problems.length === 0, problems.join(' | '))
  await context.close()
}

/** While a PDF's text is still being read, the search bar says so instead of "No matches". */
async function searchingChecks(long) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  // Holds back pdf.js text requests for pages other than the first, so reading is slow.
  await context.addInitScript(() => {
    const post = Worker.prototype.postMessage
    Worker.prototype.postMessage = function (msg, ...rest) {
      if (msg && msg.action === 'GetTextContent' && msg.data?.pageIndex > 0) {
        setTimeout(() => post.call(this, msg, ...rest), 2500)
        return
      }
      return post.call(this, msg, ...rest)
    }
  })
  const page = await context.newPage()
  await openDeck(page, long)
  await settle(page)
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'quokka')
  await page.waitForTimeout(300)
  const status = () => page.locator('[role=search] [aria-live]').innerText()
  const during = await status()
  check('pdf (lazy text): the search bar shows "Searching…" while the text is read', during.includes('Searching'), JSON.stringify(during))
  await page.waitForSelector('[role=search] li', { timeout: 30000 })
  check('pdf (lazy text): the results follow once the text is read', (await status()).includes('1 of 1'), await status())
  await context.close()
}

/** A PDF is destroyed (its worker ended) once another file replaces it, and nothing still uses it. */
async function disposeChecks(long) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  await context.addInitScript(SPY)
  const page = await context.newPage()
  const problems = watch(page)
  const replaceWith = async (file, slides) => {
    await page.setInputFiles('input[type=file]', file)
    await page.waitForSelector(`aside [aria-label="Slide ${slides}"]`, { timeout: 30000 })
    await page.waitForFunction((n) => document.querySelectorAll('aside button[aria-label^=Slide]').length === n, slides)
    await settle(page)
  }

  // Thumbnails of the long PDF are still being drawn when the next file replaces it.
  await openDeck(page, long)
  await replaceWith(pdf, 2)
  await page.waitForTimeout(300)
  let s = await spy(page)
  check('pdf (dispose): opening a second PDF destroys the first', s.created === 2 && s.terminated === 1, JSON.stringify(s))

  // The slideshow is running when a PowerPoint file replaces the PDF.
  await page.keyboard.press('F5')
  await page.waitForSelector('.fixed.inset-0.z-50 canvas[aria-label^="Slide"]')
  await replaceWith(fixture, 8)
  await page.waitForTimeout(300)
  s = await spy(page)
  check('pdf (dispose): opening a presentation destroys the PDF', s.created === 2 && s.terminated === 2, JSON.stringify(s))

  // Print is preparing pages when another PDF replaces the open one.
  await replaceWith(long, LONG_PAGES)
  await page.evaluate(() => { window.print = () => undefined })
  await openMenu(page)
  await menuItem(page, 'Print').first().click()
  await page.waitForFunction(() => document.querySelector('header')?.textContent?.includes('Preparing pages'), null, { timeout: 10000 })
  await replaceWith(pdf, 2)
  await page.waitForTimeout(1000)
  s = await spy(page)
  check('pdf (dispose): replacing a PDF while printing destroys it', s.created === 4 && s.terminated === 3, JSON.stringify(s))
  check('pdf (dispose): the interrupted print shows no error', (await page.locator('[role=alert]').count()) === 0, await page.locator('[role=alert]').allInnerTexts().then((t) => t.join(' | ')))
  check('pdf (dispose): the new PDF draws and searches', (await counter(page)).includes('1 / 2'))
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'zebra')
  await page.waitForSelector('[role=search] li', { timeout: 30000 })
  check('pdf (dispose): search works in the new PDF', (await page.locator('[role=search] li').count()) === 1)

  // A failed open keeps the PDF that is shown, and does not destroy it.
  const broken = path.join(work, 'broken.pdf')
  fs.writeFileSync(broken, '%PDF-1.4\nnot really a pdf\n')
  await page.setInputFiles('input[type=file]', broken)
  await page.waitForSelector('[role=alert]', { timeout: 30000 })
  await page.click('[aria-label="Slide 2"]')
  await settle(page)
  check('pdf (dispose): a failed open keeps the shown PDF working', (await counter(page)).includes('2 / 2'), await counter(page))
  check('pdf (dispose): no use after destroy (no console errors)', problems.filter((p) => !/Failed to open|Indexing all PDF objects/.test(p)).length === 0, problems.join(' | '))
  await context.close()
}

export default async function pdfChecks() {
  try {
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

    const long = path.join(work, 'long.pdf')
    writeLongPdf(long, LONG_PAGES)
    await lazyTextChecks(long)
    await searchingChecks(long)
    await disposeChecks(long)
  } catch (err) {
    check('pdf checks ran', false, String(err))
  }
}
