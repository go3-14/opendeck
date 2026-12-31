// 26-charts.docx: sample 13 with a line, a pie and a stacked bar chart added to its column chart.
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { MTIME } from './lib/ooxml.mjs'

const CATEGORIES = ['Q1', 'Q2', 'Q3', 'Q4']
const AXES = '<c:axId val="50010001"/><c:axId val="50010002"/>'
const LEGEND = '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/>'
const CHART_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'

const points = (values) => values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')

function series(i, name, values, extra = '') {
  return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>`
    + `<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/>${points([name])}</c:strCache></c:strRef></c:tx>${extra}`
    + `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/>${points(CATEGORIES)}</c:strCache></c:strRef></c:cat>`
    + `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/>${points(values)}</c:numCache></c:numRef></c:val></c:ser>`
}

const NO_INVERT = '<c:invertIfNegative val="0"/>'
const PLOTS = [
  { xml: `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series(0, 'North', [4, 7, 5, 9])}${series(1, 'South', [3, 4, 8, 6])}<c:marker val="1"/>${AXES}</c:lineChart>` },
  { xml: `<c:pieChart><c:varyColors val="1"/>${series(0, 'Share', [40, 30, 20, 10])}<c:firstSliceAng val="0"/></c:pieChart>`, noAxes: true },
  { xml: `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/><c:varyColors val="0"/>${series(0, 'North', [4, 7, 5, 9], NO_INVERT)}${series(1, 'South', [3, 4, 8, 6], NO_INVERT)}<c:gapWidth val="80"/><c:overlap val="100"/>${AXES}</c:barChart>` },
]

/** The column chart's part with its plot, axes and legend replaced. */
function chartPart(base, { xml, noAxes }) {
  let s = base
    .replace(/<c:barChart>.*?<\/c:barChart>/s, () => xml)
    .replace(/<c:legend>.*?<\/c:legend>/s, '')
    .replace(/<c:plotVisOnly[^>]*>/, '')
  if (noAxes) s = s.replace(/<c:catAx>.*?<\/c:catAx>/s, '').replace(/<c:valAx>.*?<\/c:valAx>/s, '')
  return s.replace('</c:plotArea>', `</c:plotArea>${LEGEND}`)
}

/** @param {Uint8Array} columnSample the bytes of 13-chart.docx */
export function s26(columnSample) {
  const parts = unzipSync(columnSample)
  const text = (name) => strFromU8(parts[name])
  const base = text('word/charts/chart1.xml')
  const chartRels = parts['word/charts/_rels/chart1.xml.rels']
  let types = text('[Content_Types].xml')
  let rels = text('word/_rels/document.xml.rels')
  const document = text('word/document.xml').replaceAll('cy="3200400"', 'cy="2000000"')
  const paragraph = document.match(/<w:p[ >](?:(?!<\/w:p>).)*<w:drawing>.*?<\/w:p>/s)[0]
  let added = ''

  PLOTS.forEach((plot, i) => {
    const n = i + 2
    parts[`word/charts/chart${n}.xml`] = strToU8(chartPart(base, plot))
    if (chartRels) parts[`word/charts/_rels/chart${n}.xml.rels`] = chartRels
    types = types.replace('</Types>', `<Override PartName="/word/charts/chart${n}.xml" ContentType="${CHART_TYPE}"/></Types>`)
    rels = rels.replace('</Relationships>', `<Relationship Id="rIdChart${n}" Type="${CHART_REL}" Target="charts/chart${n}.xml"/></Relationships>`)
    added += paragraph.replace('rIdChart1', `rIdChart${n}`).replace(/(<wp:docPr id=")\d+/, `$1${300 + n}`)
  })

  parts['[Content_Types].xml'] = strToU8(types)
  parts['word/_rels/document.xml.rels'] = strToU8(rels)
  parts['word/document.xml'] = strToU8(document.replace('<w:sectPr', () => `${added}<w:sectPr`))
  return { file: '26-charts.docx', bytes: zipSync(parts, { mtime: MTIME }), markers: ['MK_CHART_1', 'MK_CHART_CAPTION_1'] }
}
