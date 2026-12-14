// Exports: Download original, Export as PDF, Export as Markdown, and Print (orientation,
// one print call, Blob URLs revoked, hidden slides left out, notes under each slide).
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { browser, check, closeMenu, fixture, menuItem, near, openDeck, openMenu, pdfFixture as pdfIn, settle, watch, work } from '../harness.mjs'
import { makeStressDeck } from '../make-stress-deck.mjs'

/**
 * The fixture deck with slide 2 hidden (show="0", as PowerPoint saves it). Slide 2 also
 * gets slide 6's speaker notes, so notes of a hidden slide showing up anywhere is caught.
 */
async function hiddenSlideDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const slide = 'ppt/slides/slide2.xml'
  const xml = await zip.file(slide).async('string')
  if (!xml.includes('<p:sld ')) throw new Error('slide 2 has no <p:sld> root')
  zip.file(slide, xml.replace('<p:sld ', '<p:sld show="0" '))
  const relsPath = 'ppt/slides/_rels/slide2.xml.rels'
  const rels = await zip.file(relsPath).async('string')
  zip.file(relsPath, rels.replace('</Relationships>',
    '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>'))
  const file = path.join(work, 'hidden.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** Replaces window.print with a counter and ends any print still pending. */
const stubPrint = (page) => page.evaluate(() => {
  window.__printCalls = 0
  window.print = () => { window.__printCalls++ }
  window.dispatchEvent(new Event('afterprint'))
})

/** Runs one print action on a page whose print is stubbed; returns once window.print was called. */
async function printOnce(page, trigger) {
  await page.emulateMedia({ media: 'screen' })
  await stubPrint(page)
  await page.waitForSelector('.print-pages', { state: 'detached' })
  await trigger()
  const started = await page.waitForSelector('.print-pages img', { state: 'attached', timeout: 15000 }).then(() => true, () => false)
  if (started) await page.waitForFunction(() => window.__printCalls > 0, null, { timeout: 15000 }).catch(() => undefined)
  return started
}

/** Hidden slides, print with notes, Blob URLs, Markdown export. */
async function notesAndHiddenChecks() {
  const md = (text) => [...text.matchAll(/^## (?:Slide|Page) (\d+)/gm)].map((m) => Number(m[1]))
  const download = async (page, label) => {
    await openMenu(page)
    return Promise.all([page.waitForEvent('download', { timeout: 120000 }), menuItem(page, label).click()]).then(([d]) => d)
  }

  const file = await hiddenSlideDeck()
  const deck = await browser.newPage({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  const problems = watch(deck)
  await openDeck(deck, file)
  await deck.waitForSelector('[aria-label="Slide 8"]')

  /** Runs one group of checks; a failure (such as a missing menu item) fails only that group. */
  const step = async (name, fn) => {
    try { await fn() } catch (err) {
      check(`${name} checks ran`, false, String(err).split('\n')[0])
      await deck.keyboard.press('Escape').catch(() => undefined)
    }
  }

  // PDF export leaves the hidden slide out.
  await step('hidden slides: PDF export', async () => {
    const pdf = fs.readFileSync(await (await download(deck, 'Export as PDF')).path()).toString('latin1')
    const pdfPages = (pdf.match(/\/Type \/Page /g) || []).length
    check('hidden slides: PDF export has one page fewer (7 of 8)', pdfPages === 7, `${pdfPages} pages`)
  })

  // Markdown export: one heading per visible slide, in order, notes under their slide.
  await step('markdown', async () => {
    const mdFile = await download(deck, 'Export as Markdown')
    check('markdown: named after the file (.md)', mdFile.suggestedFilename() === 'hidden.md', mdFile.suggestedFilename())
    const text = fs.readFileSync(await mdFile.path(), 'utf8')
    check('markdown: one "## Slide N" heading per visible slide, in order, hidden slide 2 left out',
      JSON.stringify(md(text)) === JSON.stringify([1, 3, 4, 5, 6, 7, 8]), JSON.stringify(md(text)))
    const section = (n) => text.split(/^(?=## )/m).find((s) => s.startsWith(`## Slide ${n}`)) ?? ''
    check('markdown: slide 6 has its notes under a "Notes" heading',
      /^### Notes\n\nFirst note line\n\nSecond note line/m.test(section(6)), JSON.stringify(section(6)))
    check('markdown: notes appear only under their own slide (not under hidden slide 2)',
      text.split('First note line').length === 2, `${text.split('First note line').length - 1} times`)
    check('markdown: a slide heading carries the slide title', /^## Slide 8: Charts$/m.test(text), JSON.stringify(section(8).slice(0, 60)))
  })

  // Print (slides only): hidden slide left out; images are Blob URLs, revoked after printing.
  await step('print (hidden slide, Blob URLs)', async () => {
    const started = await printOnce(deck, async () => {
      await openMenu(deck)
      await menuItem(deck, 'Print…').click()
    })
    check('print: the pages are prepared (deck with a hidden slide)', started)
    if (started) {
      const info = await deck.evaluate(() => ({
        slides: Array.from(document.querySelectorAll('.print-page')).map((p) => Number(p.dataset.slide)),
        srcs: Array.from(document.querySelectorAll('.print-pages img')).map((i) => i.src),
        notes: document.querySelectorAll('.print-notes').length,
      }))
      check('hidden slides: print has one page fewer (slides 1, 3-8)', JSON.stringify(info.slides) === JSON.stringify([1, 3, 4, 5, 6, 7, 8]), JSON.stringify(info.slides))
      check('print: no notes when printing slides only', info.notes === 0, `${info.notes} notes blocks`)
      check('print: page images are Blob URLs, not data URLs', info.srcs.length > 0 && info.srcs.every((s) => s.startsWith('blob:')), info.srcs[0]?.slice(0, 30))
      const live = (srcs) => deck.evaluate((list) => Promise.all(list.map((s) => fetch(s).then(() => true, () => false))), srcs)
      check('print: the Blob URLs load while printing', (await live(info.srcs)).every(Boolean))
      await deck.evaluate(() => window.dispatchEvent(new Event('afterprint')))
      await deck.waitForSelector('.print-pages', { state: 'detached' })
      const before = problems.length
      check('print: the Blob URLs are revoked after printing (afterprint)', (await live(info.srcs)).every((ok) => !ok))
      // Fetching a revoked URL logs a load error by design; only those are dropped.
      await deck.waitForTimeout(200)
      problems.splice(before, problems.length - before, ...problems.slice(before).filter((p) => !/ERR_FILE_NOT_FOUND/.test(p)))
    }
  })

  // Print with notes: notes text under the slide image, no empty notes blocks, one print call.
  await step('print with notes', async () => {
    const withNotes = await printOnce(deck, async () => {
      await openMenu(deck)
      await menuItem(deck, 'Print with notes…').click()
    })
    check('print with notes: the pages are prepared', withNotes)
    if (withNotes) {
      await deck.emulateMedia({ media: 'print' })
      const info = await deck.evaluate(() => Array.from(document.querySelectorAll('.print-page')).map((p) => {
        const img = p.querySelector('img').getBoundingClientRect()
        const notes = p.querySelector('.print-notes')
        return {
          slide: Number(p.dataset.slide), page: getComputedStyle(p).page,
          notes: notes?.textContent ?? null, below: notes ? notes.getBoundingClientRect().top >= img.bottom - 1 : null,
          imgHeight: img.height,
        }
      }))
      const six = info.find((p) => p.slide === 6)
      check('print with notes: hidden slide 2 is left out', JSON.stringify(info.map((p) => p.slide)) === JSON.stringify([1, 3, 4, 5, 6, 7, 8]), JSON.stringify(info.map((p) => p.slide)))
      check('print with notes: slide 6 shows its notes text', !!six && six.notes === 'First note line\nSecond note line', JSON.stringify(six?.notes))
      check('print with notes: the notes are below the slide image', !!six && six.below === true && six.imgHeight > 0, JSON.stringify(six))
      check('print with notes: slides without notes have no notes block', info.filter((p) => p.slide !== 6).every((p) => p.notes === null), JSON.stringify(info.map((p) => p.notes)))
      check('print with notes: pages keep their orientation (landscape)', info.every((p) => p.page === 'landscape'), JSON.stringify(info.map((p) => p.page)))
      const printed = (await deck.pdf({ preferCSSPageSize: true })).toString('latin1')
      const sheets = (printed.match(/\/Type\s*\/Page\b(?!s)/g) || []).length
      check('print with notes: one sheet per visible slide', sheets === 7, `${sheets} sheets`)
      await deck.waitForTimeout(500)
      const calls = await deck.evaluate(() => window.__printCalls)
      check('print with notes: window.print is called exactly once', calls === 1, `called ${calls} times`)
      await deck.evaluate(() => window.dispatchEvent(new Event('afterprint')))
    }
  })
  check('hidden slides and notes exports: no console errors', problems.length === 0, problems.join(' | '))
  await deck.close()

  // A PDF document: each page becomes a section with its text. No "Print with notes".
  const doc = await browser.newPage({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  await openDeck(doc, pdfIn)
  await settle(doc)
  await openMenu(doc)
  check('PDF document: no "Print with notes" item', (await menuItem(doc, 'Print with notes').count()) === 0)
  await closeMenu(doc)
  const pdfMd = await download(doc, 'Export as Markdown')
  const pdfText = fs.readFileSync(await pdfMd.path(), 'utf8')
  check('markdown (PDF): one "## Page N" section per page', JSON.stringify(md(pdfText)) === '[1,2]' && /^## Page 1$/m.test(pdfText), JSON.stringify(md(pdfText)))
  const pageTwo = pdfText.split(/^(?=## )/m).find((s) => s.startsWith('## Page 2')) ?? ''
  check('markdown (PDF): each page section has its text', pdfText.includes('Opendeck PDF test page one') && pageTwo.includes('Second page with the word zebra'), JSON.stringify(pdfText.slice(0, 200)))
  await doc.close()
}

/** A long deck prints to the end: every page is prepared, and every Blob URL is revoked afterwards. */
async function longDeckPrintChecks() {
  const file = path.join(work, 'long.pptx')
  fs.writeFileSync(file, await makeStressDeck(200))
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await openDeck(page, file)
  await page.waitForSelector('[aria-label="Slide 200"]', { state: 'attached', timeout: 60000 })
  await stubPrint(page)
  await openMenu(page)
  await menuItem(page, 'Print…').click()
  await page.waitForFunction(() => window.__printCalls > 0, null, { timeout: 180000 })
  const srcs = await page.locator('.print-pages img').evaluateAll((imgs) => imgs.map((i) => i.src))
  const loaded = await page.locator('.print-pages img').evaluateAll((imgs) => imgs.filter((i) => i.naturalWidth > 0).length)
  check('print a 200-slide deck: every page is prepared as a Blob URL image',
    srcs.length === 200 && loaded === 200 && srcs.every((s) => s.startsWith('blob:')), `${srcs.length} pages, ${loaded} loaded`)
  await page.emulateMedia({ media: 'print' })
  const sheets = ((await page.pdf({ preferCSSPageSize: true })).toString('latin1').match(/\/Type\s*\/Page\b(?!s)/g) || []).length
  check('print a 200-slide deck: one sheet per slide', sheets === 200, `${sheets} sheets`)
  await page.emulateMedia({ media: 'screen' })
  check('print a 200-slide deck: no console errors', problems.length === 0, problems.join(' | '))
  await page.evaluate(() => window.dispatchEvent(new Event('afterprint')))
  await page.waitForSelector('.print-pages', { state: 'detached' })
  const live = await page.evaluate((list) => Promise.all(list.map((s) => fetch(s).then(() => 1, () => 0))), srcs)
  check('print a 200-slide deck: every Blob URL is revoked after printing', live.every((ok) => !ok), `${live.filter(Boolean).length} still live`)
  await page.close()
}

export default async function exportChecks() {
  try {
    await longDeckPrintChecks()
  } catch (err) {
    check('200-slide print checks ran', false, String(err).split('\n')[0])
  }
  try {
    await notesAndHiddenChecks()
  } catch (err) {
    check('hidden slides, notes and Markdown checks ran', false, String(err))
  }
  try {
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

    // Printing: a portrait page is printed on a portrait sheet, from the menu and from Ctrl+P.
    // The app's own window.print() would still be running when page.pdf() prints the page
    // ("Page is already being printed"), so it is replaced by a counter: this checks the
    // print layout, and that one Print action opens the print dialog exactly once.
    // The browser's own Ctrl+P would print the screen view, which is a blank page.
    const printChecks = async (how, trigger) => {
      const suffix = how ? ` (${how})` : ''
      await doc.emulateMedia({ media: 'screen' })
      await doc.evaluate(() => {
        window.__printCalls = 0
        window.print = () => { window.__printCalls++ }
        window.dispatchEvent(new Event('afterprint')) // the stub never ends a print, so end the last one
      })
      await doc.waitForSelector('.print-pages', { state: 'detached' })
      await trigger()
      const started = await doc.waitForSelector('.print-pages img', { state: 'attached', timeout: 15000 }).then(() => true, () => false)
      check(`print${suffix}: the pages are prepared`, started)
      if (!started) return
      await doc.waitForFunction(() => window.__printCalls > 0, null, { timeout: 15000 }).catch(() => undefined)
      await doc.emulateMedia({ media: 'print' })
      const printInfo = await doc.evaluate(() => {
        const page = document.querySelector('.print-page')
        return { cls: page.className, page: getComputedStyle(page).page }
      })
      check(`print${suffix}: a portrait PDF page is marked portrait`, printInfo.cls.split(' ').includes('portrait') && printInfo.page === 'portrait', JSON.stringify(printInfo))
      const printed = (await doc.pdf({ preferCSSPageSize: true })).toString('latin1')
      const sheet = /\/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]/.exec(printed)
      check(`print${suffix}: the printed sheet of a portrait PDF is portrait`, !!sheet && Number(sheet[2]) > Number(sheet[1]), sheet ? sheet[0] : 'no MediaBox')
      // Read the count only now, so a late second call is caught too.
      await doc.waitForTimeout(500)
      const printCalls = await doc.evaluate(() => window.__printCalls)
      check(`print${suffix}: window.print is called exactly once`, printCalls === 1, `called ${printCalls} times`)
    }
    await printChecks('', async () => {
      await openMenu(doc)
      await menuItem(doc, 'Print…').click()
    })
    await printChecks('Ctrl+P', () => doc.keyboard.press('Control+p'))
    await doc.close()
  } catch (err) {
    check('download and export checks ran', false, String(err))
  }
}
