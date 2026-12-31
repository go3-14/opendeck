// Date categories in charts, from chart XML built here.
import { browser, check, origin, watch } from '../harness.mjs'

// ─── Charts ───────────────────────────────────────────────────────────────────

const cache = (kind, values, code) =>
  `<c:${kind}>${code ? `<c:formatCode>${code}</c:formatCode>` : ''}<c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:${kind}>`

/** A line chart whose categories are the numbers `serials`. */
function chartXml(serials, { code, axis = 'dateAx', axisFmt = '', date1904 = false, deleted = 0 } = {}) {
  return '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    `${date1904 ? '<c:date1904/>' : '<c:date1904 val="0"/>'}<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:lineChart><c:grouping val="standard"/>` +
    `<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:numRef>${cache('numCache', serials, code)}</c:numRef></c:cat>` +
    `<c:val><c:numRef>${cache('numCache', serials.map((_, i) => i + 1))}</c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
    `<c:${axis}><c:axId val="1"/><c:delete val="${deleted}"/>${axisFmt}<c:crossAx val="2"/></c:${axis}>` +
    '<c:valAx><c:axId val="2"/><c:delete val="1"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
}

/** In the page: each chart's categories, and what drawing it writes and rotates. */
function readCharts(charts) {
  return import('/__renderer/parse-chart.js').then(async ({ parseChart }) => {
    const { drawChart } = await import('/__renderer/render-chart.js')
    return charts.map((xml) => {
      const chart = parseChart(xml, { resolveColor: () => '#4472C4' })
      const texts = []
      let rotated = 0
      const ctx = new Proxy({}, {
        get: (_, p) => (p === 'fillText' ? (t) => texts.push(t) : p === 'rotate' ? () => rotated++
          : p === 'measureText' ? (t) => ({ width: String(t).length * 6 }) : () => {}),
        set: () => true,
      })
      drawChart(ctx, { x: 0, y: 0, w: 600, h: 400, chart }, 1)
      return { categories: chart.groups[0].series[0].categories, texts, rotated }
    })
  })
}

async function chartDates(page) {
  const days = [37261, 37262, 37263]
  const many = Array.from({ length: 60 }, (_, i) => String(45000 + i))
  const [own, system1904, none, onCategory, override, plain, edges, odd, crowded, hidden] = await page.evaluate(readCharts, [
    chartXml(days.map((d) => `${d}.0`), { code: 'm/d/yy' }),
    chartXml(days, { code: 'yyyy-mm-dd', date1904: true }),
    chartXml(days, { code: 'General' }),
    chartXml(days, { code: '[$-409]d\\-mmm\\-yy;@', axis: 'catAx' }),
    chartXml(days, { code: 'm/d/yy', axisFmt: '<c:numFmt formatCode="dddd, mmmm d, yyyy h:mm AM/PM" sourceLinked="0"/>' }),
    chartXml(['2019', '2020.0', '12'], { code: '#,##0', axis: 'catAx' }),
    chartXml([1, 59, 60, 61], { code: 'd mmm yyyy' }),
    chartXml(['-5', '1e99', 'soon'], { code: 'm/d/yy' }),
    chartXml(many, { code: 'm/d/yyyy' }),
    chartXml(days, { code: 'm/d/yy', deleted: 1 }),
  ])
  const is = (name, got, want) => check(name, JSON.stringify(got) === JSON.stringify(want), JSON.stringify(got))
  is('a date axis shows dates in the chart\'s own format', own.categories, ['1/5/02', '1/6/02', '1/7/02'])
  is('the drawn labels are those dates', own.texts, ['1/5/02', '1/6/02', '1/7/02'])
  is('the 1904 date system is followed', system1904.categories, ['2006-01-06', '2006-01-07', '2006-01-08'])
  is('a date axis without a format shows short dates', none.categories, ['1/5/2002', '1/6/2002', '1/7/2002'])
  is('a category axis with a date format shows dates', onCategory.categories, ['5-Jan-02', '6-Jan-02', '7-Jan-02'])
  is('the axis format wins over the cached one', override.categories[0], 'Saturday, January 5, 2002 12:00 AM')
  is('numbers that are not dates are left alone', plain.categories, ['2019', '2020.0', '12'])
  is('serials around the 29 February 1900 that never was', edges.categories, ['1 Jan 1900', '28 Feb 1900', '29 Feb 1900', '1 Mar 1900'])
  is('values that are no date are left alone', odd.categories, ['-5', '1e99', 'soon'])
  check('crowded dates are thinned out, not rotated and cut off',
    crowded.rotated === 0 && crowded.texts.length > 2 && crowded.texts.length < 12 && crowded.texts[0] === '3/15/2023',
    JSON.stringify([crowded.rotated, crowded.texts]))
  is('a deleted date axis draws no labels', hidden.texts, [])
}

export default async function chartsTiff() {
  const page = await browser.newPage()
  const problems = watch(page)
  try {
    await page.goto(`${origin}/__blank.html`)
    await chartDates(page)
    check('no errors in the chart date checks', problems.length === 0, problems.join('; '))
  } finally {
    await page.close()
  }
}
