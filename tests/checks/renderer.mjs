// Renderer: what the fixture deck's slides look like on the main canvas (pixels),
// and how the loader and renderer cope with broken or hostile decks. Those decks
// are variants of the fixture, built here (like checks/model.mjs does).
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import {
  browser, check, countColour, fixture, near, openDeck, openFixture, origin, pixel, showSlide, watch, work,
} from '../harness.mjs'

/** The fixture deck with some of its parts rewritten: { 'ppt/...': (xml) => xml }. */
async function variant(name, edits) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  for (const [part, edit] of Object.entries(edits)) {
    const xml = await zip.file(part).async('string')
    const next = edit(xml)
    if (next === xml) throw new Error(`${name}: the edit of ${part} changed nothing`)
    zip.file(part, next)
  }
  const file = path.join(work, `${name}.pptx`)
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** The fixture deck followed by `extra` copies of slide 1, each with distinct XML (so none is parsed from cache). */
async function largeDeck(extra) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const slideXml = await zip.file('ppt/slides/slide1.xml').async('string')
  const slideRels = await zip.file('ppt/slides/_rels/slide1.xml.rels').async('string')
  let ids = ''
  let rels = ''
  for (let i = 0; i < extra; i++) {
    const n = 9 + i
    zip.file(`ppt/slides/slide${n}.xml`, `${slideXml}<!-- copy ${n} -->`)
    zip.file(`ppt/slides/_rels/slide${n}.xml.rels`, slideRels)
    ids += `<p:sldId id="${300 + i}" r:id="rIdX${n}"/>`
    rels += `<Relationship Id="rIdX${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`
  }
  const pres = await zip.file('ppt/presentation.xml').async('string')
  zip.file('ppt/presentation.xml', pres.replace('</p:sldIdLst>', `${ids}</p:sldIdLst>`))
  const presRels = await zip.file('ppt/_rels/presentation.xml.rels').async('string')
  zip.file('ppt/_rels/presentation.xml.rels', presRels.replace('</Relationships>', `${rels}</Relationships>`))
  const file = path.join(work, 'large.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/**
 * Makes a slide's XML unreadable for the parser: groups nested so deep that walking
 * them overflows the call stack. Shared with checks/model.mjs.
 */
export function breakSlide(xml) {
  const depth = 20000
  const open = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="999" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
  return xml.replace('</p:spTree>', `${open.repeat(depth)}${'</p:grpSp>'.repeat(depth)}</p:spTree>`)
}

/** Rejects after `ms` (a hung page never answers page.evaluate). */
const within = (ms, promise, what) => Promise.race([
  promise,
  new Promise((_, reject) => setTimeout(() => reject(new Error(`${what}: no answer after ${ms / 1000} s`)), ms)),
])

/** Opens a deck in a new page; resolves to the page once slide 1 is listed, or throws (error shown, hang, crash). */
async function openVariant(file, what, withProblems = false) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  try {
    await within(60000, openDeck(page, file), what)
    const alert = await page.locator('[role=alert]').count()
    if (alert) throw new Error(`${what}: ${await page.locator('[role=alert]').first().innerText()}`)
    return withProblems ? { page, problems } : page
  } catch (err) {
    page.close({ runBeforeUnload: false }).catch(() => {})
    throw err
  }
}

/** One isolated scenario: a failure (or a hang) is recorded and the next scenario still runs. */
async function scenario(name, run) {
  try {
    await run()
  } catch (err) {
    check(name, false, String(err?.message ?? err))
  }
}

async function hostileDecks() {
  // A slide the parser cannot read: groups nested so deep that parsing them overflows the stack.
  // (A malformed freeform no longer fails a slide; tests/checks/parser.mjs covers that.)
  await scenario('bad slide: deck with an unreadable slide opens', async () => {
    const file = await variant('bad-slide', { 'ppt/slides/slide7.xml': breakSlide })
    const page = await openVariant(file, 'bad slide')
    await page.waitForSelector('[aria-label="Slide 8"]')
    check('bad slide: deck with an unreadable slide opens', true)
    check('bad slide: every slide is listed', (await page.locator('aside button[aria-label^="Slide"]').count()) === 8)
    await within(20000, showSlide(page, 8), 'slide 8')
    check('bad slide: the other slides draw (slide 8 charts)', (await countColour(page, [648, 115, 936, 375], [255, 192, 0])) > 3000)
    await within(20000, showSlide(page, 7), 'slide 7')
    const bg = await pixel(page, 20, 20)
    check('bad slide: the broken slide shows the error placeholder', near(bg, [244, 244, 245], 3), `got ${bg}`)
    check('bad slide: the placeholder has its message', (await countColour(page, [180, 200, 780, 340], [82, 82, 91], 40)) > 200)
    await page.close()
  })

  // Parsing yields to the UI, so the loading message changes while a large deck is read.
  await scenario('progress: the message updates while a large deck is parsed', async () => {
    const file = await largeDeck(1500)
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await page.addInitScript(() => {
      window.__progress = new Set()
      new MutationObserver(() => {
        const m = /Parsing slide (\d+) of/.exec(document.body?.textContent ?? '')
        if (m) window.__progress.add(m[1])
      }).observe(document, { subtree: true, childList: true, characterData: true })
    })
    await within(90000, openDeck(page, file), 'large deck')
    const seen = await page.evaluate(() => window.__progress.size)
    check('progress: the message updates while a large deck is parsed', seen >= 3, `${seen} distinct "Parsing slide" messages shown`)
    check('progress: the large deck opens', (await page.locator('[aria-label="Slide 1"]').count()) === 1)
    await page.close()
  })

  // A chart claiming a billion points, with one point at index 999,999,999.
  await scenario('chart limits: a chart with ptCount="1000000000" opens', async () => {
    const file = await variant('chart-points', {
      'ppt/charts/chart1.xml': (xml) => xml
        .replace('<c:ptCount val="3"/>', '<c:ptCount val="1000000000"/>')
        .replace('<c:pt idx="2">', '<c:pt idx="999999999">'),
    })
    const page = await openVariant(file, 'chart points')
    await page.waitForSelector('[aria-label="Slide 8"]')
    check('chart limits: a chart with ptCount="1000000000" opens', true)
    await within(20000, showSlide(page, 8), 'slide 8')
    check('chart limits: the other charts still draw', (await countColour(page, [648, 115, 936, 375], [255, 192, 0])) > 3000)
    await page.close()
  })

  // Axis limits closer together than a float step can express, and an empty range at 1e20.
  await scenario('chart axis: tiny and empty value ranges draw without hanging', async () => {
    const axis = (min, max) => (xml) => xml.replace(
      '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/>',
      `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:max val="${max}"/><c:min val="${min}"/>`,
    )
    const file = await variant('chart-axis', {
      'ppt/charts/chart1.xml': axis('1e20', '1e20'),
      'ppt/charts/chart2.xml': axis('1', '1.0000000000000002'),
    })
    const { page, problems } = await openVariant(file, 'chart axis', true)
    await page.waitForSelector('[aria-label="Slide 8"]')
    await within(20000, showSlide(page, 8), 'slide 8')
    // A runaway tick loop either hangs (caught by within) or ends in an error that leaves slide 8 undrawn.
    const pie = await countColour(page, [648, 115, 936, 375], [255, 192, 0])
    check('chart axis: tiny and empty value ranges draw without hanging', pie > 3000 && problems.length === 0, `pie pixels ${pie}; ${problems.slice(0, 2).join(' | ')}`)
    await page.close()
  })

  // Canvas limits: a slide or PDF page whose canvas would be 30000 x 30000 px (900 MP).
  await scenario('canvas limits: oversized canvases are scaled down', async () => {
    const page = await browser.newPage()
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)
    const result = await within(30000, page.evaluate(async () => {
      const { renderSlide } = await import('/__renderer/render-canvas.js')
      const { drawPdfOffscreen } = await import('/__renderer/render-pdf.js')
      const slide = { width: 15000, height: 15000, background: { type: 'solid', color: '#ff0000' }, shapes: [] }
      const canvas = document.createElement('canvas')
      const drawn = await renderSlide(slide, canvas, 2, 1)
      const g = canvas.getContext('2d')
      const centre = Array.from(g.getImageData(canvas.width >> 1, canvas.height >> 1, 1, 1).data.slice(0, 3))

      let pdfScale = 0
      const fakePage = {
        getViewport: ({ scale }) => { pdfScale = scale; return { scale } },
        render: () => ({ promise: Promise.resolve(), cancel() {} }),
      }
      const pdf = await drawPdfOffscreen({ page: fakePage, width: 15000, height: 15000 }, 2, 1, false)
      return {
        drawn, slide: [canvas.width, canvas.height], centre,
        pdf: [pdf.width, pdf.height], pdfScale, pdfWanted: pdf.width / 15000,
      }
    }), 'canvas limits')
    const area = ([w, h]) => w * h
    check('canvas limits: a 30000x30000 px slide is drawn at most 64 MP', result.drawn && area(result.slide) <= 8192 * 8192 && result.slide[0] > 1000, JSON.stringify(result.slide))
    check('canvas limits: the scaled-down slide is drawn', near(result.centre, [255, 0, 0]), `got ${result.centre}`)
    check('canvas limits: a 30000x30000 px PDF page is drawn at most 64 MP', area(result.pdf) <= 8192 * 8192 && result.pdf[0] > 1000, JSON.stringify(result.pdf))
    check('canvas limits: the PDF viewport matches the smaller canvas', Math.abs(result.pdfScale - result.pdfWanted) < 0.01, `${result.pdfScale} vs ${result.pdfWanted}`)
    check('canvas limits: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  })
}

export default async function renderer() {
  await fixtureSlides()
  await hostileDecks()
}

async function fixtureSlides() {
  try {
    const { page, problems } = await openFixture()
    check('fixture opens with 8 slides', (await page.locator('aside button[aria-label^="Slide"]').count()) === 8)

    const slide = (n) => showSlide(page, n)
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

    check('no console errors or warnings on the fixture deck', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('fixture deck run', false, err.message)
  }
}
