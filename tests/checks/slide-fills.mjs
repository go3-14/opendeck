// Slide fills and previews: picture fills named by the theme, tiled pictures and OLE previews.
// Each deck is the fixture deck with some parts added or rewritten.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { PNG } from 'pngjs'
import { browser, check, fixture, near, openDeck, pixel, showSlide, watch, work } from '../harness.mjs'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const relationships = (list) =>
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  `${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`

/** A PNG of w×h pixels coloured by colour(x, y). */
function png(w, h, colour) {
  const img = new PNG({ width: w, height: h })
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) img.data.set([...colour(x, y), 255], (y * w + x) * 4)
  }
  return PNG.sync.write(img)
}

/** The fixture deck with parts set or rewritten: a string or Buffer replaces, a function edits. */
async function variant(name, parts) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  for (const [part, value] of Object.entries(parts)) {
    if (typeof value !== 'function') { zip.file(part, value); continue }
    const xml = await zip.file(part).async('string')
    const next = value(xml)
    if (next === xml) throw new Error(`${name}: the edit of ${part} changed nothing`)
    zip.file(part, next)
  }
  const file = path.join(work, `${name}.pptx`)
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** Opens a deck, shows slide 7 and runs `look`; a failure is recorded and the next scenario runs. */
async function scenario(name, file, look, options = {}) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, ...options })
  const problems = watch(page)
  try {
    await openDeck(page, file)
    await showSlide(page, 7)
    await look(page)
    check(`${name}: no console errors`, problems.length === 0, problems.slice(0, 3).join(' | '))
  } catch (err) {
    check(name, false, String(err?.message ?? err))
  } finally {
    await page.close()
  }
}

/** Slide 7 with its own background. */
const background = (bg) => (xml) => xml.replace(/<p:cSld([^>]*)>/, `<p:cSld$1><p:bg>${bg}</p:bg>`)

// ─── Backgrounds from the theme ──────────────────────────────────────────────

async function themeBackground() {
  const blip = (id, extra = '') =>
    `<a:blipFill><a:blip xmlns:r="${REL}" r:embed="${id}">${extra}</a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>`
  const duotone = '<a:duotone><a:srgbClr val="004000"/><a:schemeClr val="phClr"/></a:duotone>'
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
  const theme = {
    'ppt/theme/theme1.xml': (xml) => xml.replace(/<a:bgFillStyleLst>.*<\/a:bgFillStyleLst>/,
      `<a:bgFillStyleLst>${solid}${blip('rIdT1')}${blip('rIdT2', duotone)}</a:bgFillStyleLst>`),
    'ppt/theme/_rels/theme1.xml.rels': relationships([
      ['rIdT1', 'image', '../media/theme-blue.png'], ['rIdT2', 'image', '../media/theme-grey.png']]),
    'ppt/media/theme-blue.png': png(8, 8, () => [0, 0, 255]),
    // Left half black, right half white: duotone turns them into its two colours.
    'ppt/media/theme-grey.png': png(8, 8, (x) => (x < 4 ? [0, 0, 0] : [255, 255, 255])),
  }
  const ref = (idx) => background(`<p:bgRef idx="${idx}"><a:srgbClr val="FFC000"/></p:bgRef>`)

  await scenario('theme background', await variant('theme-bg', { ...theme, 'ppt/slides/slide7.xml': ref(1002) }), async (page) => {
    const got = await pixel(page, 940, 300)
    check('theme background: the theme\'s picture is drawn', near(got, [0, 0, 255]), `got ${got}`)
  })
  await scenario('theme duotone', await variant('theme-duotone', { ...theme, 'ppt/slides/slide7.xml': ref(1003) }), async (page) => {
    const left = await pixel(page, 20, 500)
    const right = await pixel(page, 940, 500)
    check('theme duotone: dark parts take the first colour', near(left, [0, 64, 0]), `got ${left}`)
    check('theme duotone: light parts take the second colour', near(right, [255, 192, 0]), `got ${right}`)
  })
}

export default async function slideFills() {
  await themeBackground()
}
