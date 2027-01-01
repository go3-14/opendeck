// Date categories in charts, and TIFF pictures (which browsers cannot decode).
// Everything is built here: chart XML, TIFF files (both byte orders, strips and
// tiles, each compression) and a deck with a TIFF in it.
import fs from 'node:fs'
import path from 'node:path'
import zlib from 'node:zlib'
import JSZip from 'jszip'
import { base, browser, check, fixture, origin, settle, watch, work } from '../harness.mjs'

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

// ─── TIFF files ───────────────────────────────────────────────────────────────

function packBits(data) {
  const out = []
  for (let i = 0; i < data.length;) {
    let run = 1
    while (run < 128 && data[i + run] === data[i]) run++
    if (run > 1) { out.push(257 - run, data[i]); i += run } else { out.push(0, data[i]); i++ }
  }
  return Buffer.from(out)
}

function lzw(data) {
  const out = []
  let buffer = 0
  let held = 0
  let width = 9
  let next = 258
  let table = new Map()
  const put = (code) => {
    buffer = ((buffer << width) | code) & 0xffffff
    held += width
    while (held >= 8) { held -= 8; out.push((buffer >> held) & 255) }
  }
  put(256)
  let w = -1
  for (const byte of data) {
    if (w < 0) { w = byte; continue }
    const key = w * 256 + byte
    if (table.has(key)) { w = table.get(key); continue }
    put(w)
    table.set(key, next++)
    if (next === 1 << width && width < 12) width++
    if (next > 4093) { put(256); table = new Map(); next = 258; width = 9 }
    w = byte
  }
  put(w)
  put(257)
  if (held) out.push((buffer << (8 - held)) & 255)
  return Buffer.from(out)
}

const PACK = { 1: (d) => d, 5: lzw, 8: (d) => zlib.deflateSync(d), 32773: packBits }

/**
 * A TIFF of `rows` (one Buffer per row), as strips of `rowsPerStrip` rows or as
 * square tiles of side `tile` (8 bits only). `tags` adds or replaces SHORT / LONG tags.
 */
function tiff(rows, { width, samples = 3, bits = 8, photometric = 2, order = 'II', compression = 1, predictor = 1, rowsPerStrip = 7, tile = 0, tags = {} }) {
  const height = rows.length
  const chunks = []
  if (tile) {
    for (let y = 0; y < height; y += tile) {
      for (let x = 0; x < width; x += tile) {
        chunks.push(Array.from({ length: tile }, (_, r) => {
          const row = Buffer.alloc(tile * samples)
          rows[y + r]?.copy(row, 0, x * samples, Math.min(width, x + tile) * samples)
          return row
        }))
      }
    }
  } else {
    for (let y = 0; y < height; y += rowsPerStrip) chunks.push(rows.slice(y, y + rowsPerStrip))
  }
  const packed = chunks.map((chunk) => {
    const parts = chunk.map((row) => {
      const copy = Buffer.from(row)
      if (predictor === 2) for (let i = copy.length - 1; i >= samples; i--) copy[i] -= copy[i - samples]
      return copy
    })
    return PACK[compression]?.(Buffer.concat(parts)) ?? Buffer.concat(parts)
  })

  const little = order === 'II'
  const u16 = (v) => { const b = Buffer.alloc(2); if (little) b.writeUInt16LE(v & 0xffff); else b.writeUInt16BE(v & 0xffff); return b }
  const u32 = (v) => { const b = Buffer.alloc(4); if (little) b.writeUInt32LE(v >>> 0); else b.writeUInt32BE(v >>> 0); return b }
  const all = {
    256: [width], 257: [height], 258: Array(samples).fill(bits), 259: [compression], 262: [photometric],
    277: [samples], 317: [predictor],
    ...(tile ? { 322: [tile], 323: [tile], 324: null, 325: packed.map((p) => p.length) }
      : { 273: null, 278: [rowsPerStrip], 279: packed.map((p) => p.length) }),
    ...tags,
  }
  const parts = [Buffer.from(order), u16(42), u32(0)]
  let at = 8
  const add = (buffer) => { const start = at; parts.push(buffer); at += buffer.length; return start }
  const offsets = packed.map(add)
  const entries = Object.entries(all).map(([tag, values]) => {
    const list = values ?? offsets
    const long = list.some((v) => v > 0xffff) || [273, 279, 324, 325].includes(Number(tag))
    const data = Buffer.concat(list.map(long ? u32 : u16))
    const value = data.length > 4 ? u32(add(data)) : Buffer.concat([data, Buffer.alloc(4 - data.length)])
    return Buffer.concat([u16(Number(tag)), u16(long ? 4 : 3), u32(list.length), value])
  })
  parts[2] = u32(at)
  parts.push(u16(entries.length), ...entries, u32(0))
  return Buffer.concat(parts)
}

const W = 37
const H = 29
/** A picture with runs and noise, so that every compression has something to do. */
const pixel = (x, y, k) => (x < W / 2 ? (y * 5 + k * 70) & 255 : (x * 131 + y * 71 + k * 43 + x * y * 17) & 255)
const rowsOf = (samples, value = pixel) => Array.from({ length: H }, (_, y) => Buffer.from(Array.from({ length: W * samples }, (_, i) => value((i / samples) | 0, y, i % samples))))
const expected = (rgba) => Array.from({ length: W * H }, (_, i) => rgba(i % W, (i / W) | 0)).flat()
const rgb = (x, y) => [pixel(x, y, 0), pixel(x, y, 1), pixel(x, y, 2), 255]

/** In the page: decodes each file; { width, height, data } or { error, ms }. */
function decode(files) {
  return import('/__renderer/tiff.js').then(async ({ decodeTiff }) => {
    const out = []
    for (const file of files) {
      const start = performance.now()
      try {
        const image = await decodeTiff(Uint8Array.from(atob(file), (c) => c.charCodeAt(0)), 100e6)
        out.push({ width: image.width, height: image.height, data: Array.from(image.data), ms: performance.now() - start })
      } catch (err) {
        out.push({ error: String(err.message), ms: performance.now() - start })
      }
    }
    return out
  })
}

/** The same numbers every run. */
function random(seed) {
  return (n) => { seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return (seed >>> 8) % n }
}

async function tiffDecoder(page) {
  const cases = []
  for (const order of ['II', 'MM']) {
    for (const compression of [1, 32773, 5, 8]) {
      for (const layout of [{ rowsPerStrip: 7 }, { tile: 16 }]) {
        for (const predictor of compression === 5 || compression === 8 ? [1, 2] : [1]) {
          const name = `${order}, compression ${compression}, ${layout.tile ? 'tiles' : 'strips'}, predictor ${predictor}`
          cases.push([name, tiff(rowsOf(3), { width: W, order, compression, predictor, ...layout }), expected(rgb)])
        }
      }
    }
  }
  const plain = cases.length
  cases.push(['grey', tiff(rowsOf(1), { width: W, samples: 1, photometric: 1 }), expected((x, y) => [pixel(x, y, 0), pixel(x, y, 0), pixel(x, y, 0), 255])])
  cases.push(['grey, white is zero', tiff(rowsOf(1), { width: W, samples: 1, photometric: 0 }), expected((x, y) => { const v = 255 - pixel(x, y, 0); return [v, v, v, 255] })])
  cases.push(['RGBA', tiff(rowsOf(4), { width: W, samples: 4, tags: { 338: [2] } }), expected((x, y) => [pixel(x, y, 0), pixel(x, y, 1), pixel(x, y, 2), pixel(x, y, 3)])])
  cases.push(['RGBA with multiplied colours', tiff(rowsOf(4, (x, y, k) => [100, 50, 0, 200][k]), { width: W, samples: 4, tags: { 338: [1] } }), expected(() => [128, 64, 0, 200])])
  cases.push(['a fourth sample that is not transparency', tiff(rowsOf(4), { width: W, samples: 4 }), expected(rgb)])
  const map = [0, 1, 2].flatMap((k) => Array.from({ length: 256 }, (_, i) => ((i + k * 90) & 255) * 257))
  cases.push(['palette', tiff(rowsOf(1), { width: W, samples: 1, photometric: 3, compression: 5, tags: { 320: map } }), expected((x, y) => [...[0, 1, 2].map((k) => (pixel(x, y, 0) + k * 90) & 255), 255])])
  const bit = (x, y) => ((x + y * 3) % 5 < 2 ? 1 : 0)
  const bitRows = Array.from({ length: H }, (_, y) => {
    const row = Buffer.alloc(Math.ceil(W / 8))
    for (let x = 0; x < W; x++) row[x >> 3] |= bit(x, y) << (7 - (x & 7))
    return row
  })
  for (const photometric of [0, 1]) {
    cases.push([`1-bit, photometric ${photometric}`, tiff(bitRows, { width: W, samples: 1, bits: 1, photometric, compression: 32773 }),
      expected((x, y) => { const v = (photometric ? bit(x, y) : 1 - bit(x, y)) * 255; return [v, v, v, 255] })])
  }
  // Orientation: where each corner of the stored picture ends up.
  const turn = { 2: (x, y) => [W - 1 - x, y], 3: (x, y) => [W - 1 - x, H - 1 - y], 4: (x, y) => [x, H - 1 - y], 5: (x, y) => [y, x], 6: (x, y) => [y, H - 1 - x], 7: (x, y) => [W - 1 - y, H - 1 - x], 8: (x, y) => [W - 1 - y, x] }
  for (const [value, from] of Object.entries(turn)) {
    const [w, h] = value >= 5 ? [H, W] : [W, H]
    const want = Array.from({ length: W * H }, (_, i) => rgb(...from(i % w, (i / w) | 0))).flat()
    cases.push([`orientation ${value}`, tiff(rowsOf(3), { width: W, tags: { 274: [Number(value)] } }), want, w, h])
  }
  // Long enough for LZW to widen its codes to 12 bits and start its table again.
  const long = Array.from({ length: 200 }, (_, y) => Buffer.from(Array.from({ length: 300 }, (_, x) => (x * 7 + y * 13 + ((x * y) % 11)) & 255)))
  cases.push(['LZW with a full table', tiff(long, { width: 100, compression: 5, rowsPerStrip: 200 }),
    long.flatMap((row) => Array.from({ length: 100 }, (_, x) => [row[x * 3], row[x * 3 + 1], row[x * 3 + 2], 255]).flat()), 100, 200])

  const results = await page.evaluate(decode, cases.map(([, file]) => file.toString('base64')))
  const wrong = cases.flatMap(([name, , want, w = W, h = H], i) => {
    const got = results[i]
    return got.width === w && got.height === h && JSON.stringify(got.data) === JSON.stringify(want) ? [] : [`${name}: ${got.error ?? 'wrong pixels'}`]
  })
  check(`TIFF: ${plain} byte order, compression, strip and tile variants decode exactly`, !wrong.some((w) => /compression/.test(w)), wrong.join('; '))
  check(`TIFF: ${cases.length - plain} colour, orientation and LZW table cases decode exactly`, !wrong.some((w) => !/^(II|MM),/.test(w)), wrong.join('; '))

  // Damaged files must be refused (or decoded) quickly, never hang or take memory.
  const good = tiff(rowsOf(3), { width: W })
  const refused = {
    'not a TIFF': Buffer.from('not a picture at all'),
    'empty': Buffer.alloc(0),
    'BigTIFF': Buffer.from([73, 73, 43, 0, 8, 0, 0, 0]),
    'directory outside the file': Buffer.from([73, 73, 42, 0, 255, 255, 255, 127]),
    'too many pixels': tiff(rowsOf(3), { width: W, tags: { 256: [20000], 257: [20000] } }),
    'a huge picture in a tiny file': tiff(rowsOf(3), { width: W, compression: 5, tags: { 256: [10000], 257: [10000], 278: [10000] } }),
    'data outside the file': tiff(rowsOf(3), { width: W, tags: { 273: [1e9, 1e9, 1e9, 1e9, 1e9] } }),
    'strips missing': tiff(rowsOf(3), { width: W, tags: { 273: [8] } }),
    'a tile larger than any picture': tiff(rowsOf(3), { width: W, tile: 16, tags: { 322: [65535], 323: [65535] } }),
    'a million strips': tiff(rowsOf(3), { width: W, tags: { 257: [2000000], 278: [1] } }),
    'JPEG compression': tiff(rowsOf(3), { width: W, compression: 7 }),
    'CMYK': tiff(rowsOf(4), { width: W, samples: 4, photometric: 5 }),
    '16 bits': tiff(rowsOf(6), { width: W, bits: 16 }),
    'a palette that is missing': tiff(rowsOf(1), { width: W, samples: 1, photometric: 3 }),
    // 2000 strips that all read the same large block of nothing.
    'strips sharing data': tiff([Buffer.alloc(3)], { width: 1, tags: { 257: [2000], 278: [1], 259: [32773], 273: Array(2000).fill(8), 279: Array(2000).fill(9000) } }),
  }
  const names = Object.keys(refused)
  const answers = await page.evaluate(decode, names.map((n) => refused[n].toString('base64')))
  const accepted = names.filter((_, i) => !answers[i].error)
  check(`TIFF: ${names.length} unsupported or impossible files are refused`, accepted.length === 0, accepted.join(', '))

  // Every compression cut off at many places, then with random bytes changed.
  const sources = [1, 32773, 5, 8].map((compression) => tiff(rowsOf(3), { width: W, compression }))
  sources.push(tiff(rowsOf(3), { width: W, tile: 16, compression: 5, order: 'MM' }), good)
  const damaged = []
  for (const source of sources) {
    for (let i = 0; i < 40; i++) damaged.push(source.subarray(0, Math.floor((source.length * i) / 40)))
    // Cut inside the image data, the directory left whole.
    const cut = Buffer.from(source)
    cut.fill(0, 8, 60)
    damaged.push(cut)
  }
  const next = random(7)
  for (let i = 0; i < 600; i++) {
    const copy = Buffer.from(sources[next(sources.length)])
    for (let k = 1 + next(6); k > 0; k--) copy[next(copy.length)] = next(256)
    damaged.push(copy)
  }
  const outcomes = await page.evaluate(decode, damaged.map((d) => d.toString('base64')))
  const slow = outcomes.filter((o) => o.ms > 2000).length
  const badShape = outcomes.filter((o) => !o.error && o.data.length !== o.width * o.height * 4).length
  const cutShort = outcomes.slice(0, 40).filter((o) => !o.error).length
  check(`TIFF: ${damaged.length} damaged and cut-off files end quickly with a picture or an error`,
    slow === 0 && badShape === 0 && cutShort === 0, JSON.stringify({ slow, badShape, cutShort }))
}

/** A deck whose picture is a TIFF, through the built viewer. */
async function tiffInDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const rels = 'ppt/slides/_rels/slide3.xml.rels'
  zip.file(rels, (await zip.file(rels).async('string')).replace('image1.png', 'image1.tiff'))
  const colour = [18, 171, 52]
  const rows = Array.from({ length: 64 }, () => Buffer.from(Array.from({ length: 64 * 3 }, (_, i) => colour[i % 3])))
  zip.file('ppt/media/image1.tiff', tiff(rows, { width: 64, order: 'MM', compression: 5, predictor: 2 }))
  const deck = path.join(work, 'tiff.pptx')
  fs.writeFileSync(deck, await zip.generateAsync({ type: 'nodebuffer' }))

  const page = await browser.newPage({ viewport: { width: 1200, height: 800 } })
  const problems = watch(page)
  const scripts = []
  page.on('request', (r) => scripts.push(r.url()))
  try {
    await page.goto(base)
    await page.setInputFiles('input[type=file]', deck)
    await settle(page)
    await page.click('[aria-label="Slide 3"]')
    const share = () => page.evaluate((want) => {
      const c = document.querySelector('main canvas')
      const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
      let n = 0
      for (let i = 0; i < d.length; i += 4) if (want.every((v, k) => Math.abs(d[i + k] - v) < 4)) n++
      return n / (d.length / 4)
    }, colour)
    await page.waitForTimeout(300)
    await settle(page)
    const drawn = await share()
    check('a TIFF picture in a deck is drawn', drawn > 0.02, String(drawn))
    check('the TIFF reader is a separate script', scripts.some((u) => /\/tiff-[\w-]{8}\.js$/.test(u)))
    check('no errors while drawing a TIFF picture', problems.length === 0, problems.join('; '))
  } finally {
    await page.close()
  }
}

export default async function chartsTiff() {
  const page = await browser.newPage()
  const problems = watch(page)
  try {
    await page.goto(`${origin}/__blank.html`)
    await chartDates(page)
    await tiffDecoder(page)
    check('no errors in the chart date and TIFF checks', problems.length === 0, problems.join('; '))
  } finally {
    await page.close()
  }
  await tiffInDeck()
}
