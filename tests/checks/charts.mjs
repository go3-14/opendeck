// Charts: stacked line and area series, and number formats on axes and labels.
// The chart parser and renderer are imported straight from the source (served by
// the harness at /__renderer/), fed chart XML built here, and drawn onto a context
// that records what it is asked to draw: lines and fills by colour, and text.
import { browser, check, origin, watch } from '../harness.mjs'

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'

const strCache = (items) =>
  `<c:strCache><c:ptCount val="${items.length}"/>${items.map((c, i) => `<c:pt idx="${i}"><c:v>${c}</c:v></c:pt>`).join('')}</c:strCache>`
const numCache = (items, code = 'General') =>
  `<c:numCache><c:formatCode>${code}</c:formatCode><c:ptCount val="${items.length}"/>${items.map((v, i) => (v === '' ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache>`
const ln = (hex) => `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></a:ln></c:spPr>`
const fill = (hex) => `<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr>`
const showVal = (numFmt = '') =>
  `<c:dLbls>${numFmt}<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>`

/** One <c:ser>: { name, spPr, values, code, extra } */
const ser = ({ name, spPr, values, code = 'General', extra = '' }, i) =>
  `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef>${strCache([name])}</c:strRef></c:tx>${spPr}` +
  '<c:marker><c:symbol val="none"/></c:marker>' + extra +
  `<c:cat><c:strRef>${strCache(values.map((_, k) => `C${k + 1}`))}</c:strRef></c:cat>` +
  `<c:val><c:numRef>${numCache(values, code)}</c:numRef></c:val></c:ser>`

/** A chart part with one plot of `kind` (lineChart, areaChart, barChart, pieChart). */
function chartXml(kind, grouping, series, { valAxFmt = '', groupExtra = '' } = {}) {
  const pie = kind === 'pieChart' || kind === 'ofPieChart'
  const axes = pie ? '' :
    '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
    `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${valAxFmt}<c:crossAx val="1"/></c:valAx>`
  const head = kind === 'ofPieChart' ? '<c:ofPieType val="pie"/>' : kind === 'barChart' ? '<c:barDir val="col"/>' : ''
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>` +
    `<c:${kind}>${head}${grouping ? `<c:grouping val="${grouping}"/>` : ''}<c:varyColors val="${pie ? 1 : 0}"/>` +
    series.map(ser).join('') + groupExtra +
    (pie ? '' : '<c:axId val="1"/><c:axId val="2"/>') + `</c:${kind}>${axes}</c:plotArea></c:chart></c:chartSpace>`
}

/**
 * In the page: parses and draws each chart onto a recording context. Returns, per
 * chart, { colors: series colours, strokes / fills: [{ style, pts }], texts: string[] }.
 */
function drawAll(charts) {
  return import('/__renderer/parse-chart.js').then(async ({ parseChart }) => {
    const { drawChart } = await import('/__renderer/render-chart.js')
    const theme = { resolveColor: () => '4472C4' }
    return charts.map((xml) => {
      const chart = parseChart(xml, theme)
      if (!chart) return null
      const rec = { strokes: [], fills: [], texts: [] }
      let path = []
      const ctx = {
        fillStyle: '', strokeStyle: '', lineWidth: 1, font: '', textAlign: '', textBaseline: '', globalAlpha: 1, lineJoin: '',
        save() {}, restore() {}, clip() {}, rect() {}, translate() {}, rotate() {}, closePath() {}, arc() {}, fillRect() {},
        beginPath() { path = [] },
        moveTo(x, y) { path.push([x, y]) },
        lineTo(x, y) { path.push([x, y]) },
        stroke() { rec.strokes.push({ style: this.strokeStyle, pts: path.slice() }) },
        fill() { rec.fills.push({ style: this.fillStyle, pts: path.slice() }) },
        fillText(text) { rec.texts.push(String(text)) },
        measureText(text) { return { width: String(text).length * 6 } },
      }
      drawChart(ctx, { x: 0, y: 0, w: 600, h: 400, chart }, 1)
      return { colors: chart.groups.flatMap((g) => g.series.map((s) => s.color)), ...rec }
    })
  })
}

const close = (a, b) => Math.abs(a - b) < 0.5
/** y of each point of the last stroke (or fill) drawn in `color`. */
const ys = (marks, color) => marks.filter((m) => m.style === color).at(-1)?.pts.map((p) => p[1]) ?? []

export default async function charts() {
  const page = await browser.newPage()
  const problems = watch(page)
  try {
    await page.goto(`${origin}/__blank.html`)
    const twoSeries = (spPr) => [
      { name: 'A', spPr: spPr('FF0000'), values: [1, 2, 3] },
      { name: 'B', spPr: spPr('0000FF'), values: [1, 1, 1] },
    ]
    const xml = {
      stackedLine: chartXml('lineChart', 'stacked', twoSeries(ln)),
      stackedArea: chartXml('areaChart', 'stacked', twoSeries(fill)),
      percentLine: chartXml('lineChart', 'percentStacked', [
        { name: 'A', spPr: ln('FF0000'), values: [1, 3] },
        { name: 'B', spPr: ln('0000FF'), values: [3, 1] },
      ]),
      percentArea: chartXml('areaChart', 'percentStacked', [
        { name: 'A', spPr: fill('FF0000'), values: [1, 3] },
        { name: 'B', spPr: fill('0000FF'), values: [3, 1] },
      ]),
      standardLine: chartXml('lineChart', 'standard', twoSeries(ln)),
      percentAxis: chartXml('barChart', 'clustered', [
        { name: 'A', spPr: fill('FF0000'), values: [0.25, 0.5], code: '0%', extra: showVal() },
      ], { valAxFmt: '<c:numFmt formatCode="0%" sourceLinked="0"/>' }),
      linkedAxis: chartXml('barChart', 'clustered', [
        { name: 'A', spPr: fill('FF0000'), values: [1500, 2500], code: '"$"#,##0' },
      ], { valAxFmt: '<c:numFmt formatCode="General" sourceLinked="1"/>' }),
      labelFormat: chartXml('barChart', 'clustered', [
        { name: 'A', spPr: fill('FF0000'), values: [0.25, 0.75], extra: showVal('<c:numFmt formatCode="0.0%" sourceLinked="0"/>') },
      ]),
      pieOfPie: chartXml('ofPieChart', null, [
        { name: 'Split', spPr: fill('FF0000'), values: [60, 25, 10, 5] },
      ]),
      pieLabels: chartXml('pieChart', null, [
        { name: 'A', spPr: fill('FF0000'), values: [0.25, 0.75], code: '0%' },
      ], { groupExtra: showVal() }),
      hostileFormat: chartXml('barChart', 'clustered', [
        { name: 'A', spPr: fill('FF0000'), values: [0.25, 1000], code: `${'0'.repeat(5000)}%%%%%%%%%%%%`, extra: showVal() },
      ], { valAxFmt: `<c:numFmt formatCode="${'#,'.repeat(5000)}0${'%'.repeat(400)}" sourceLinked="0"/>` }),
      negativeStack: chartXml('lineChart', 'stacked', [
        { name: 'A', spPr: ln('FF0000'), values: [2, 2] },
        { name: 'B', spPr: ln('0000FF'), values: [-1, -1] },
        { name: 'C', spPr: ln('00FF00'), values: [1, 1] },
      ]),
      missingArea: chartXml('areaChart', 'stacked', [
        { name: 'A', spPr: fill('FF0000'), values: [1, '', 3], extra: showVal() },
        { name: 'B', spPr: fill('0000FF'), values: [1, 1, 1] },
      ]),
      missingLine: chartXml('lineChart', 'stacked', [
        { name: 'A', spPr: ln('FF0000'), values: [1, '', 3] },
        { name: 'B', spPr: ln('0000FF'), values: [1, 1, 1] },
      ]),
      percentGeneral: chartXml('lineChart', 'percentStacked', [
        { name: 'A', spPr: ln('FF0000'), values: [1, 3] },
        { name: 'B', spPr: ln('0000FF'), values: [3, 1] },
      ], { valAxFmt: '<c:numFmt formatCode="General" sourceLinked="0"/>' }),
    }
    const names = Object.keys(xml)
    const started = Date.now()
    const drawn = Object.fromEntries((await page.evaluate(drawAll, Object.values(xml))).map((r, i) => [names[i], r]))
    const ms = Date.now() - started

    check('charts: pie-of-pie falls back without drawing a plain pie', drawn.pieOfPie === null)

    // Stacked line: B (1, 1, 1) sits on A (1, 2, 3), so B's first two points are
    // level with A's second and third (both 2 and 3), and the axis reaches 4.
    {
      const d = drawn.stackedLine
      const [a, b] = [ys(d.strokes, d.colors[0]), ys(d.strokes, d.colors[1])]
      check('charts: stacked line series add up (B starts where A is at 2)',
        a.length === 3 && b.length === 3 && close(b[0], a[1]) && close(b[1], a[2]) && b[2] < a[2], `A ${a} B ${b}`)
      check('charts: stacked line axis covers the total (4)', d.texts.includes('4'), d.texts.join(' '))
    }
    // Stacked area: B's area has A's line as its lower edge.
    {
      const d = drawn.stackedArea
      const [a, b] = [ys(d.fills, d.colors[0]), ys(d.fills, d.colors[1])]
      const aTop = a.slice(0, 3)
      const bFloor = b.slice(3).reverse()
      check('charts: stacked area series add up (B is drawn on top of A)',
        b.length === 6 && close(b[0], aTop[1]) && close(b[1], aTop[2]), `A ${a} B ${b}`)
      check('charts: stacked area fills down to the series below', bFloor.length === 3 && bFloor.every((y, i) => close(y, aTop[i])), `A ${a} B ${b}`)
      check('charts: stacked area axis covers the total (4)', d.texts.includes('4'), d.texts.join(' '))
    }
    // 100% stacked: the top series is always at 100%, the axis shows percentages.
    for (const [name, marks] of [['percentLine', 'strokes'], ['percentArea', 'fills']]) {
      const d = drawn[name]
      const [a, b] = [ys(d[marks], d.colors[0]), ys(d[marks], d.colors[1])]
      const top = b.slice(0, 2)
      const what = name === 'percentLine' ? 'line' : 'area'
      check(`charts: 100% stacked ${what} tops out at 100%`, top.length === 2 && close(top[0], top[1]) && d.texts.includes('100%') && !d.texts.includes('4'),
        `A ${a} B ${b}; ${d.texts.join(' ')}`)
      check(`charts: 100% stacked ${what} shares (25% then 75%)`, a.length >= 2 && a[0] > a[1], `A ${a}`)
    }
    // An unstacked line is unchanged: B stays flat at 1.
    {
      const d = drawn.standardLine
      const b = ys(d.strokes, d.colors[1])
      check('charts: a standard line is not stacked', b.length === 3 && close(b[0], b[2]) && d.texts.includes('3') && !d.texts.includes('4'), `B ${b}; ${d.texts.join(' ')}`)
    }
    // Negative values in a stack: B (-1) brings the total down, C (+1) back up to A.
    {
      const d = drawn.negativeStack
      const [a, b, c] = d.colors.map((col) => ys(d.strokes, col))
      check('charts: a negative series in a stack lowers the total', b.length === 2 && b[0] > a[0] && close(c[0], a[0]) && close(c[1], a[1]),
        `A ${a} B ${b} C ${c}`)
    }
    // Missing values in a stack count as 0 but are not labelled.
    {
      const d = drawn.missingArea
      const [a, b] = [ys(d.fills, d.colors[0]), ys(d.fills, d.colors[1])]
      const [aFloor, bFloor] = [a.slice(3).reverse(), b.slice(3).reverse()]
      check('charts: a missing value in a stacked area counts as 0', b.length === 6 && close(bFloor[1], aFloor[1]) && b[1] > b[0], `A ${a} B ${b}`)
      check('charts: a missing value in a stacked area is not labelled', d.texts.filter((t) => t === '0').length === 1 && d.texts.includes('3'),
        d.texts.join(' '))
    }
    {
      const d = drawn.missingLine
      const [a, b] = [ys(d.strokes, d.colors[0]), ys(d.strokes, d.colors[1])]
      check('charts: a missing value in a stacked line is skipped, and the next series counts it as 0',
        a.length === 2 && b.length === 3 && b[1] > b[0] && b[2] < b[0], `A ${a} B ${b}`)
    }
    {
      const t = drawn.percentGeneral.texts
      check('charts: a 100% stacked axis with a General format still shows percentages', t.includes('100%') && !t.includes('1'), t.join(' '))
    }
    // Number formats.
    {
      const t = drawn.percentAxis.texts
      check('charts: a 25% value is labelled "25%", not "0.25"', t.includes('25%') && !t.includes('0.25'), t.join(' '))
      check('charts: a "0%" value axis shows percentages', t.includes('0%') && t.includes('50%') && !t.includes('0.5'), t.join(' '))
    }
    {
      const t = drawn.linkedAxis.texts
      check('charts: a source-linked axis follows the series format ("$#,##0")', t.includes('$2,500') && t.includes('$0'), t.join(' '))
    }
    {
      const t = drawn.labelFormat.texts
      check('charts: a data label uses its own format ("0.0%")', t.includes('25.0%') && t.includes('75.0%'), t.join(' '))
    }
    {
      const t = drawn.pieLabels.texts
      check('charts: pie value labels use the series format', t.includes('25%') && t.includes('75%'), t.join(' '))
    }
    {
      const d = drawn.hostileFormat
      check('charts: an oversized format code falls back to General and still draws', d != null && d.texts.includes('0.25'), JSON.stringify(d?.texts))
    }
    check('charts: drawing all test charts takes under 5 s', ms < 5000, `${ms} ms`)

    // A 255-character code of commas (ending in a digit, the case a backtracking
    // comma search takes quadratic time on) on 32,000 data labels: each code is
    // parsed once, in one pass, so this stays fast.
    {
      const values = Array.from({ length: 32000 }, (_, i) => i * 1.5)
      const flood = chartXml('barChart', 'clustered', [
        { name: 'A', spPr: fill('FF0000'), values, extra: showVal(`<c:numFmt formatCode="${','.repeat(254)}0" sourceLinked="0"/>`) },
      ], { valAxFmt: `<c:numFmt formatCode="0${','.repeat(254)}" sourceLinked="0"/>` })
      const t0 = Date.now()
      const [d] = await page.evaluate(drawAll, [flood])
      const took = Date.now() - t0
      check('charts: 32,000 labels with a 255-character comma format draw in under 2 s', d != null && took < 2000, `${took} ms`)
    }

    // The formatter itself, for the common codes.
    const cases = [
      [0.25, '0%', '25%'], [0.255, '0.0%', '25.5%'], [1234.5, '#,##0.00', '1,234.50'], [1234.5, '"$"#,##0', '$1,235'],
      [-5, '0;(0)', '(5)'], [0, '0;-0;"zero"', 'zero'], [1234567, '#,##0,"K"', '1,235K'], [12345, '0.00E+00', '1.23E+04'],
      [1500, '[$€-407]#,##0', '€1,500'], [1500, '[Red]#,##0', '1,500'], [7, '0" units"', '7 units'], [-0.001, '0.0', '0.0'],
      [2.5, 'General', '2.5'], [2.5, null, '2.5'], [1e30, '0.00', '1e+30'], [3, '0.'.padEnd(300, '0'), '3'],
      [1234567, '#,##0.0,,"M"', '1.2M'], [1234567, '0.0,"K"', '1234.6K'], [1234567, '0,,', '1'],
      [0, '0;-0;;@', ''], [-5, '0;;0', ''], [5, '0;;0', '5'], [0, '0;-0;"zero"', 'zero'],
      [-12, '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', ' (12)'], [7, '0" units', '7 units'],
    ]
    const got = await page.evaluate(async (list) => {
      const { formatValue } = await import('/__renderer/render-chart.js')
      return list.map(([v, code]) => formatValue(v, code))
    }, cases)
    const wrong = cases.filter((c, i) => got[i] !== c[2]).map((c) => `${c[1]}: ${got[cases.indexOf(c)]} (want ${c[2]})`)
    check('charts: number formats ("0%", "#,##0.00", sections and empty sections, currency, scaling before and after the point, exponent)', wrong.length === 0, wrong.join('; '))
    check('charts: no page errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  } finally {
    await page.close()
  }
}
