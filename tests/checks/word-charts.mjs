// Charts in Word documents are drawn by Opendeck's own renderer, sharp at any density, and
// a chart Opendeck cannot draw, or one that is broken, keeps the editor's box.
import fs from 'node:fs'
import path from 'node:path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { browser, check, watch, work } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

const BLUE = [0x2e, 0x74, 0xb5] // Word's default column colour in the samples
const CANVASES = 'canvas[role=img]'

/** Waits for the charts to be drawn; the boxes of unsupported charts never are. */
async function charts(page, count) {
  await page.waitForFunction((n) => document.querySelectorAll('canvas[role=img]').length >= n, count, { timeout: 30000 }).catch(() => {})
  await page.waitForTimeout(300)
  return page.locator(CANVASES).evaluateAll((list) => list.map((c) => ({ label: c.getAttribute('aria-label'), width: c.width, height: c.height })))
}

/** For each chart canvas: how many pixels match the colour, and how many are not white. */
const pixels = (page) => page.evaluate((rgb) => [...document.querySelectorAll('canvas[role=img]')].map((c) => {
  const data = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
  let match = 0
  let ink = 0
  for (let i = 0; i < data.length; i += 4) {
    if (Math.abs(data[i] - rgb[0]) < 14 && Math.abs(data[i + 1] - rgb[1]) < 14 && Math.abs(data[i + 2] - rgb[2]) < 14) match++
    if (data[i] < 250 || data[i + 1] < 250 || data[i + 2] < 250) ink++
  }
  return { match, ink }
}), BLUE)

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const markers = JSON.parse(fs.readFileSync(path.join(dir, 'markers.json'), 'utf8'))
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)

  // Four charts in one document: each drawn, labelled, and the first one in Word's blue.
  await openWord(page, sample('26-charts.docx'))
  const four = await charts(page, 4)
  check('charts: 26-charts draws four charts', four.length === 4, `${four.length}`)
  check('charts: each chart has a label', four.length === 4 && four.every((c) => c.label && c.label.trim()), JSON.stringify(four.map((c) => c.label)))
  const counted = await pixels(page)
  check('charts: the column chart is drawn in Word blue', counted[0]?.match > 200, JSON.stringify(counted))
  check('charts: every chart has ink on its canvas', counted.length === 4 && counted.every((c) => c.ink > 100), JSON.stringify(counted))

  // One chart, then the same kind of document opened in its place: no chart is left behind.
  await openWord(page, sample('13-chart.docx'))
  const one = await charts(page, 1)
  const oneCounted = await pixels(page)
  check('charts: 13-chart draws its chart', one.length === 1 && oneCounted[0]?.match > 200, JSON.stringify(oneCounted))
  check('charts: 13-chart is labelled', one.length === 1 && Boolean(one[0].label), JSON.stringify(one))

  // Sharp at a higher screen density: the backing store grows with it.
  const hiContext = await browser.newContext({ deviceScaleFactor: 2, viewport: { width: 1400, height: 900 } })
  const hi = await hiContext.newPage()
  const hiProblems = watch(hi)
  await openWord(hi, sample('13-chart.docx'))
  const hiCharts = await charts(hi, 1)
  check('charts: at 2x density the canvas has twice the pixels',
    one.length === 1 && hiCharts.length === 1 && hiCharts[0].width >= one[0].width * 1.9,
    `${one[0]?.width} then ${hiCharts[0]?.width}`)
  check('charts: the 2x canvas stays within the 4096 px limit', hiCharts.every((c) => c.width <= 4096 && c.height <= 4096), JSON.stringify(hiCharts))
  await hi.close()
  await hiContext.close()
  if (hiProblems.length) problems.push(...hiProblems)

  // A chart kind Opendeck does not draw (radar) keeps the editor's "Chart not shown" box.
  const parts = unzipSync(fs.readFileSync(sample('13-chart.docx')))
  const xml = strFromU8(parts['word/charts/chart1.xml'])
  const radarXml = xml.replace(/<(\/?)c:barChart>/g, '<$1c:radarChart>')
  check('charts: the radar test swaps the bar chart tag', radarXml !== xml)
  const radarParts = { ...parts, 'word/charts/chart1.xml': strToU8(radarXml) }
  const radar = path.join(work, 'radar-chart.docx')
  fs.writeFileSync(radar, zipSync(radarParts))
  await openWord(page, radar)
  await page.waitForTimeout(1500)
  const radarCanvases = await page.locator(CANVASES).count()
  const radarText = await page.locator('main').innerText()
  check('charts: an unsupported kind draws no canvas', radarCanvases === 0, `${radarCanvases} canvases`)
  check('charts: an unsupported kind keeps the editor box', /Chart not shown/i.test(radarText), radarText.slice(0, 120))

  // "Pie of pie" is not drawn either, and the notice above the page says so.
  const split = path.join(work, 'split-pie.docx')
  fs.writeFileSync(split, zipSync({ ...parts, 'word/charts/chart1.xml': strToU8(xml.replace(/<(\/?)c:barChart>/g, '<$1c:ofPieChart>')) }))
  await openWord(page, split)
  const named = await page.locator('[role=status]', { hasText: 'some charts' }).waitFor({ timeout: 8000 }).then(() => true, () => false)
  check('charts: a pie of pie is named in the notice', named)
  check('charts: a pie of pie draws no canvas', (await page.locator(CANVASES).count()) === 0)

  // A broken chart: the document still opens with its text, and the chart keeps its box.
  // (Chart XML that is not well formed makes the editor reject the whole file as damaged,
  // so that case is not tested here.)
  const emptyParts = { ...parts, 'word/charts/chart1.xml': strToU8('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>') }
  const empty = path.join(work, 'empty-chart.docx')
  fs.writeFileSync(empty, zipSync(emptyParts))
  await openWord(page, empty)
  await page.waitForTimeout(1500)
  const emptyText = await page.locator('.opendeck-word-pages').innerText().catch(() => '')
  const emptyAlert = await page.locator('[role=alert]').count()
  check('charts: a chart with no plot does not stop the document', !emptyAlert && emptyText.includes('EDITME'), emptyAlert ? 'error shown' : 'marker missing')
  check('charts: a chart with no plot keeps its box, no canvas', (await page.locator(CANVASES).count()) === 0)

  const { 'word/charts/chart1.xml': _chart, 'word/charts/_rels/chart1.xml.rels': _rels, ...missing } = parts
  const gone = path.join(work, 'missing-chart.docx')
  fs.writeFileSync(gone, zipSync(missing))
  await openWord(page, gone)
  await page.waitForTimeout(1500)
  const goneAlert = await page.locator('[role=alert]').count()
  const goneText = await page.locator('.opendeck-word-pages').innerText().catch(() => '')
  check('charts: a missing chart part does not stop the document', !goneAlert && goneText.includes('EDITME'), goneAlert ? 'error shown' : 'marker missing')
  check('charts: a missing chart part keeps its box, no canvas', (await page.locator(CANVASES).count()) === 0)

  const unexpected = problems.filter((p) => !EXPECTED.test(p) && !/Failed to open the file/.test(p))
  check('charts: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
