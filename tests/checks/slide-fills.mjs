// Slide fills and previews: picture fills named by the theme, tiled pictures and OLE previews.
// Each deck is the fixture deck with some parts added or rewritten.
import fs from 'node:fs'
import path from 'node:path'
import { crc32 } from 'node:zlib'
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

// ─── Tiled picture fills ─────────────────────────────────────────────────────

/** `data` (a PNG) with a pHYs chunk that gives it 72 dots per inch: one pixel per point. */
function at72dpi(data) {
  const chunk = Buffer.alloc(21)
  chunk.writeUInt32BE(9, 0)
  chunk.write('pHYs', 4)
  chunk.writeUInt32BE(2835, 8)
  chunk.writeUInt32BE(2835, 12)
  chunk[16] = 1
  chunk.writeUInt32BE(crc32(chunk.subarray(4, 17)), 17)
  return Buffer.concat([data.subarray(0, 33), chunk, data.subarray(33)])
}

// A rectangle over the whole slide, filled with a 40 × 40 point tile: left half red, right half blue.
const tiled = (attributes, blip = '') => (xml) => xml.replace('</p:spTree>',
  '<p:sp><p:nvSpPr><p:cNvPr id="90" name="Tiled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `<a:blipFill><a:blip xmlns:r="${REL}" r:embed="rIdTile">${blip}</a:blip><a:tile ${attributes}/></a:blipFill></p:spPr></p:sp></p:spTree>`)

const RED = [255, 0, 0]
const BLUE = [0, 0, 255]

async function tiles() {
  const parts = (slide) => ({
    'ppt/media/tile.png': at72dpi(png(40, 40, (x) => (x < 20 ? RED : BLUE))),
    'ppt/slides/_rels/slide7.xml.rels': (xml) => xml.replace('</Relationships>',
      `<Relationship Id="rIdTile" Type="${REL}/image" Target="../media/tile.png"/></Relationships>`),
    'ppt/slides/slide7.xml': slide,
  })
  /** The colours at points along a row near the bottom of the slide must be as listed. */
  const row = async (page, name, expected) => {
    const got = []
    for (const [x] of expected) got.push(await pixel(page, x, 505))
    check(name, expected.every(([, colour], i) => near(got[i], colour, 30)), `got ${got.join(' / ')}`)
  }
  const cases = [
    // Tiles from x = 0: red 0-20, blue 20-40, repeating.
    ['repeats at its own size', 'algn="tl"', [[10, RED], [30, BLUE], [410, RED], [430, BLUE]]],
    ['is scaled by sx', 'sx="200000" algn="tl"', [[30, RED], [50, BLUE], [70, BLUE], [90, RED]]],
    ['moves by tx', 'tx="254000" algn="tl"', [[10, BLUE], [30, RED], [50, BLUE]]],
    ['is anchored by algn', 'algn="tr"', [[950, BLUE], [930, RED], [10, RED]]],
    ['mirrors with flip', 'flip="x" algn="tl"', [[10, RED], [30, BLUE], [50, BLUE], [70, RED]]],
  ]
  for (const [what, attributes, expected] of cases) {
    const name = `a tiled fill ${what}`
    await scenario(name, await variant(`tile-${cases.findIndex((c) => c[0] === what)}`, parts(tiled(attributes))),
      (page) => row(page, name, expected))
  }
  const plain = await variant('tile-dark', parts(tiled('algn="tl"')))
  await scenario('a tiled fill in dark mode', plain, async (page) => {
    await row(page, 'a tiled fill keeps its colours in dark mode', [[10, RED], [30, BLUE]])
    const thumb = await page.locator('[aria-label="Slide 7"] canvas').evaluate((c) => {
      const d = c.getContext('2d').getImageData(0, Math.floor(c.height * 0.93), c.width, 1).data
      let red = 0
      let blue = 0
      for (let i = 0; i < d.length; i += 4) {
        if (d[i] > 180 && d[i + 2] < 80) red++
        if (d[i + 2] > 180 && d[i] < 80) blue++
      }
      return [red, blue, c.width]
    })
    check('a tiled fill repeats in the thumbnail', thumb[0] > thumb[2] / 5 && thumb[1] > thumb[2] / 5, `red, blue, width: ${thumb}`)
  }, { colorScheme: 'dark' })
  // Absurd values must neither throw nor hang.
  const hostile = await variant('tile-hostile', parts(tiled('sx="1" sy="0" tx="999999999999" algn="constructor"', '<a:alphaModFix amt="x"/>')))
  await scenario('a tiled fill with absurd values', hostile, async (page) => {
    check('a tiled fill with absurd values is drawn without failing', (await page.locator('[role=alert]').count()) === 0)
  })
}

// ─── Previews of embedded objects ────────────────────────────────────────────

// Three embedded objects on slide 7: a preview in a VML drawing, a preview in <p:pic>
// (with a different one in VML), and one whose VML preview is a WMF.
const oleObject = (id, x, inner = '') =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Object ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${x}" y="5080000"/><a:ext cx="1270000" cy="1270000"/></p:xfrm><a:graphic>` +
  '<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">' +
  `<p:oleObj spid="_x0000_s${id}" name="Object" imgW="100" imgH="100" progId="Package"><p:embed/>${inner}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`

async function olePreviews() {
  const pic = '<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip xmlns:r="${REL}" r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>`
  const shape = (id, rId) => ` <v:shape id="_x0000_s${id}" type="#_x0000_t75" style='width:1pt'>\n  <v:imagedata o:relid="${rId}" o:title=""/>\n </v:shape>`
  const file = await variant('ole', {
    'ppt/media/ole-blue.png': png(8, 8, () => BLUE),
    'ppt/media/ole-red.png': png(8, 8, () => RED),
    'ppt/media/ole.wmf': Buffer.from('not a picture'),
    // As PowerPoint writes it: not well-formed XML (an unquoted namespace prefix, <br>).
    'ppt/drawings/vmlDrawing1.vml': `<xml xmlns:v="urn:schemas-microsoft-com:vml"><br>${shape(1025, 'rId1')}${shape(1026, 'rId1')}${shape(1027, 'rId2')}</xml>`,
    'ppt/drawings/_rels/vmlDrawing1.vml.rels': relationships([['rId1', 'image', '../media/ole-red.png'], ['rId2', 'image', '../media/ole.wmf']]),
    'ppt/slides/_rels/slide7.xml.rels': (xml) => xml.replace('</Relationships>',
      `<Relationship Id="rIdVml" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>` +
      `<Relationship Id="rIdPic" Type="${REL}/image" Target="../media/ole-blue.png"/></Relationships>`),
    'ppt/slides/slide7.xml': (xml) => xml.replace('</p:spTree>',
      `${oleObject(1025, 635000)}${oleObject(1026, 3175000, pic)}${oleObject(1027, 5715000)}</p:spTree>`),
  })
  await scenario('embedded objects', file, async (page) => {
    const vml = await pixel(page, 100, 450)
    const inline = await pixel(page, 300, 450)
    const wmf = await pixel(page, 500, 450)
    check('an embedded object shows its VML preview', near(vml, RED, 30), `got ${vml}`)
    check('an embedded object\'s p:pic preview wins over VML', near(inline, BLUE, 30), `got ${inline}`)
    check('an embedded object with a WMF preview stays a placeholder', !near(wmf, RED, 30) && !near(wmf, BLUE, 30), `got ${wmf}`)
  })
}

export default async function slideFills() {
  await themeBackground()
  await tiles()
  await olePreviews()
}
