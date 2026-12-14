// Slide model: what the parser (src/renderer/parse-slide.js) reports for each slide.
// The parser is imported straight from the source (served by the harness at /__renderer/),
// with the slide, layout, master and theme XML taken from a fixture deck.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { browser, check, fixture, openDeck, origin, watch, work } from '../harness.mjs'

/** The fixture deck with slide 2 marked hidden, as PowerPoint saves it (show="0" on <p:sld>). */
async function deckWithHiddenSlide2() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const name = 'ppt/slides/slide2.xml'
  const xml = await zip.file(name).async('string')
  if (!xml.includes('<p:sld ')) throw new Error('slide 2 has no <p:sld> root')
  zip.file(name, xml.replace('<p:sld ', '<p:sld show="0" '))
  return zip
}

/** Each slide's XML with its layout, master and theme, in slide order. */
async function slideParts(zip) {
  const text = (p) => zip.file(p)?.async('string') ?? Promise.resolve(null)
  const target = (rels, type) => new RegExp(`Type="[^"]*/${type}" Target="\\.\\./([^"]+)"`).exec(rels)?.[1]
  const count = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)).length
  const parts = []
  for (let n = 1; n <= count; n++) {
    const layoutPath = `ppt/${target(await text(`ppt/slides/_rels/slide${n}.xml.rels`), 'slideLayout')}`
    const layoutRels = await text(layoutPath.replace(/([^/]+)$/, '_rels/$1.rels'))
    const masterPath = `ppt/${target(layoutRels, 'slideMaster')}`
    const masterRels = await text(masterPath.replace(/([^/]+)$/, '_rels/$1.rels'))
    const themePath = `ppt/${target(masterRels, 'theme')}`
    parts.push({
      slide: await text(`ppt/slides/slide${n}.xml`),
      layout: await text(layoutPath),
      master: await text(masterPath),
      theme: await text(themePath),
    })
  }
  return parts
}

export default async function model() {
  try {
    const zip = await deckWithHiddenSlide2()
    const parts = await slideParts(zip)
    const page = await browser.newPage()
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)
    const hidden = await page.evaluate(async (slides) => {
      const { parseSlide } = await import('/__renderer/parse-slide.js')
      const { parseThemeChain } = await import('/__renderer/parse-theme.js')
      return slides.map(({ slide, layout, master, theme }, i) => {
        const themeCtx = parseThemeChain(slide, layout, master, theme)
        const model = parseSlide(slide, themeCtx, new Map(), { width: 960, height: 540 }, new Map(), {
          layoutXml: layout, masterXml: master, slideNumber: i + 1,
        })
        return model.hidden
      })
    }, parts)
    const want = parts.map((_, i) => i === 1)
    check('model: show="0" marks slide 2 hidden, and only slide 2', JSON.stringify(hidden) === JSON.stringify(want), JSON.stringify(hidden))
    check('model: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()

    // The viewer still lists every slide, and the hidden one says so.
    const file = path.join(work, 'hidden-slide.pptx')
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
    const viewer = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await openDeck(viewer, file)
    await viewer.waitForSelector('[aria-label="Slide 8"]')
    check('model: a deck with a hidden slide still lists all 8 slides', (await viewer.locator('aside button[aria-label^="Slide"]').count()) === 8)
    check('model: the viewer reports slide 2 as hidden', (await viewer.locator('aside button[aria-label="Slide 2 (hidden)"]').count()) === 1)
    await viewer.close()

    // A hidden slide that cannot be parsed becomes a placeholder, and stays hidden.
    // Slide 7 gets a hidden flag and a cubicBezTo with one point instead of three.
    const slide7 = 'ppt/slides/slide7.xml'
    const xml7 = await zip.file(slide7).async('string')
    if (!xml7.includes('<a:close/>')) throw new Error('slide 7 has no <a:close/> to break')
    zip.file(slide7, xml7
      .replace('<p:sld ', '<p:sld show="0" ')
      .replace('<a:close/>', '<a:cubicBezTo><a:pt x="10" y="10"/></a:cubicBezTo><a:close/>'))
    const broken = path.join(work, 'hidden-broken-slide.pptx')
    fs.writeFileSync(broken, await zip.generateAsync({ type: 'nodebuffer' }))
    const viewer2 = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    const unreadable = []
    viewer2.on('console', (m) => { if (/Slide 7 could not be read/.test(m.text())) unreadable.push(m.text()) })
    await openDeck(viewer2, broken)
    await viewer2.waitForSelector('[aria-label="Slide 8"]')
    check('model: the broken slide 7 could not be parsed (test premise)', unreadable.length > 0)
    check('model: a hidden slide that fails to parse stays hidden', (await viewer2.locator('aside button[aria-label="Slide 7 (hidden)"]').count()) === 1)
    await viewer2.close()
  } catch (err) {
    check('slide model checks ran', false, String(err))
  }
}
