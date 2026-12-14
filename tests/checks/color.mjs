// Colour modifiers: theme tint and shade (src/renderer/color.js).
// DrawingML's <a:tint> and <a:shade> mix a colour with white or black in linear RGB
// (scRGB, gamma 1.0), not in the stored sRGB values, and modifiers apply in document
// order. The renderer is imported straight from the source (served at /__renderer/).
import fs from 'node:fs'
import JSZip from 'jszip'
import { browser, check, fixture, origin, watch } from '../harness.mjs'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

// [label, colour element XML, expected colour]. The table-style values are what PowerPoint
// shows for "Medium Style 2 - Accent 1" with the Office theme's accent1 (4472C4): tint 20%
// for the body rows, tint 40% for the banded rows. Linear RGB uses the sRGB transfer curve, as
// Apache POI does; LibreOffice approximates it with gamma 2.3, which is up to 3 steps darker
// for shades of dark colours.
const CASES = [
  ['tint 20% of 4472C4 (table body)', '<a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr>', '#e9ebf5'],
  ['tint 40% of 4472C4 (table banding)', '<a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr>', '#cfd5ea'],
  ['tint 50% of grey 808080', '<a:srgbClr val="808080"><a:tint val="50000"/></a:srgbClr>', '#cdcdcd'],
  ['shade 50% of grey 808080', '<a:srgbClr val="808080"><a:shade val="50000"/></a:srgbClr>', '#5c5c5c'],
  // PowerPoint's default shape outline: accent1 shade 50% (lnRef idx="2" in the Office theme).
  ['shade 50% of 4472C4 (default shape outline)', '<a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>', '#2f528f'],
  ['tint 100% keeps the colour', '<a:srgbClr val="4472C4"><a:tint val="100000"/></a:srgbClr>', '#4472c4'],
  ['tint 0% is white', '<a:srgbClr val="4472C4"><a:tint val="0"/></a:srgbClr>', '#ffffff'],
  ['shade 0% is black', '<a:srgbClr val="4472C4"><a:shade val="0"/></a:srgbClr>', '#000000'],
  // Document order: the same two modifiers in the other order give a different colour.
  ['tint then lumMod', '<a:srgbClr val="4472C4"><a:tint val="50000"/><a:lumMod val="75000"/></a:srgbClr>', '#778ac4'],
  ['lumMod then tint', '<a:srgbClr val="4472C4"><a:lumMod val="75000"/><a:tint val="50000"/></a:srgbClr>', '#bec3d3'],
  ['tint keeps alpha', '<a:srgbClr val="4472C4"><a:tint val="40000"/><a:alpha val="50000"/></a:srgbClr>', 'rgba(207, 213, 234, 0.500)'],
]

export default async function color() {
  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
    const text = (p) => zip.file(p).async('string')
    const theme = await text('ppt/theme/theme1.xml')
    const tableStylesXml = await text('ppt/tableStyles.xml')
    const slide7 = await text('ppt/slides/slide7.xml')
    const layoutPath = /Target="\.\.\/(slideLayouts\/[^"]+)"/.exec(await text('ppt/slides/_rels/slide7.xml.rels'))[1]
    const layout = await text(`ppt/${layoutPath}`)
    const masterPath = /Target="\.\.\/(slideMasters\/[^"]+)"/.exec(await text(`ppt/${layoutPath.replace(/([^/]+)$/, '_rels/$1.rels')}`))[1]
    const master = await text(`ppt/${masterPath}`)

    const page = await browser.newPage()
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)
    const result = await page.evaluate(async ({ cases, ns, slide7, layout, master, theme, tableStylesXml }) => {
      const { resolveColorEl } = await import('/__renderer/color.js')
      const { parseSlide } = await import('/__renderer/parse-slide.js')
      const { parseThemeChain } = await import('/__renderer/parse-theme.js')
      const themeCtx = parseThemeChain(slide7, layout, master, theme)
      const colours = cases.map(([, xml]) => {
        const doc = new DOMParser().parseFromString(`<a:r xmlns:a="${ns}">${xml}</a:r>`, 'application/xml')
        return resolveColorEl(doc.documentElement.firstElementChild, themeCtx)
      })
      // The fixture's styled table on slide 7: header, banded row, plain row.
      const model = parseSlide(slide7, themeCtx, new Map(), { width: 960, height: 540 }, new Map(), {
        layoutXml: layout, masterXml: master, tableStylesXml, slideNumber: 7,
      })
      const tables = []
      const walk = (shapes) => shapes.forEach((s) => (s.type === 'table' ? tables.push(s) : s.type === 'group' && walk(s.shapes)))
      walk(model.shapes)
      const styled = tables.find((t) => t.rows.length === 3 && t.rows[0].cells[0].fill?.type === 'solid')
      return { colours, rows: styled ? styled.rows.map((r) => r.cells[0].fill?.color ?? null) : null }
    }, { cases: CASES, ns: A, slide7, layout, master, theme, tableStylesXml })

    CASES.forEach(([label, , want], i) => {
      const got = result.colours[i]
      check(`color: ${label} is ${want}`, String(got).toLowerCase() === want, String(got))
    })
    const rows = result.rows
    check('color: fixture styled table found on slide 7', Array.isArray(rows), JSON.stringify(rows))
    if (rows) {
      const want = ['#4472c4', '#cfd5ea', '#e9ebf5']
      check('color: table header, banded and plain rows match PowerPoint (4472C4, CFD5EA, E9EBF5)',
        JSON.stringify(rows.map((c) => String(c).toLowerCase())) === JSON.stringify(want), JSON.stringify(rows))
    }
    check('color: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('colour checks ran', false, String(err))
  }
}
