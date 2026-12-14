// Canvas fidelity and memory (issue #2, wave 5): table rows that grow to fit their text,
// words split across formatting runs, text in flipped groups, images that must not be
// evicted before they are drawn, and size-limited image and render caches.
// Like cjk.mjs, the renderer is imported from the source (served at /__renderer/) and
// draws hand-built slide models, so no fixture deck is needed.
import { browser, check, origin, watch } from '../harness.mjs'

/** Opens a blank page with the renderer loaded and a few helpers on `window.t`. */
async function freshPage() {
  const page = await browser.newPage({ viewport: { width: 800, height: 600 } })
  const problems = watch(page)
  await page.goto(`${origin}/__blank.html`)
  await page.evaluate(async () => {
    const mod = await import('/__renderer/render-canvas.js')
    const run = (text, extra = {}) => ({ text, size: 20, bold: false, italic: false, color: '#000000', baseline: 0, underline: false, strike: false, ...extra })
    const para = (runs, extra = {}) => ({
      runs, marL: 0, indent: 0, level: 0, bullet: null, endSize: 20, align: 'l', spcBef: null, spcAft: null, lnSpc: null, ...extra,
    })
    const text = (paragraphs, extra = {}) => ({ paragraphs, bodyPr: { l: 0, t: 0, r: 0, b: 0, anchor: 't', autofit: null, wrap: true, ...extra } })
    const box = (x, y, w, h, t, extra = {}) => ({ type: 'shape', x, y, w, h, rot: 0, geometry: 'rect', fill: { type: 'none' }, line: null, text: t, ...extra })
    const slide = (shapes, extra = {}) => ({ width: 400, height: 300, background: { type: 'solid', color: '#ffffff' }, shapes, ...extra })
    /** Renders a slide; returns the canvas and the painted words (in slide space). */
    const render = async (s, options = {}) => {
      const canvas = document.createElement('canvas')
      let boxes = []
      const ok = await mod.renderSlide(s, canvas, 1, 1, { ...options, onText: (b) => { boxes = b ?? [] } })
      const words = boxes.map((b) => {
        const [a, bb, c, d, e, f] = b.m
        return { str: b.str, line: b.line, size: b.size, x: e + a * b.x + c * b.y, y: f + bb * b.x + d * b.y, w: b.w, m: b.m }
      })
      return { ok, canvas, words }
    }
    /** A solid-colour PNG of w×h pixels, as a lazy media loader (what parse-slide.js produces). */
    const png = async (w, h, colour, type = 'image/png') => {
      const c = new OffscreenCanvas(w, h)
      const g = c.getContext('2d')
      g.fillStyle = colour
      g.fillRect(0, 0, w, h)
      const blob = await c.convertToBlob({ type })
      return () => Promise.resolve(blob)
    }
    const rgb = (canvas, x, y) => Array.from(canvas.getContext('2d').getImageData(x, y, 1, 1).data.slice(0, 3))
    window.t = { mod, run, para, text, box, slide, render, png, rgb }
  })
  return { page, problems }
}

const near = (a, b, tol = 24) => a.every((v, i) => Math.abs(v - b[i]) <= tol)

async function tables() {
  const { page } = await freshPage()
  const r = await page.evaluate(async () => {
    const { run, para, text, slide, render } = window.t
    const cell = (str, fill) => ({
      text: text([para([run(str, { size: 14 })])], { l: 4, r: 4, t: 2, b: 2 }),
      fill: { type: 'solid', color: fill }, borders: null, gridSpan: 1, rowSpan: 1, hMerge: false, vMerge: false,
    })
    // Three 20pt rows; the first holds far more text than 20pt in a 90pt column.
    const table = {
      type: 'table', x: 20, y: 20, w: 180, h: 60, colWidths: [90, 90],
      rows: [
        { h: 20, cells: [cell('one two three four five six seven eight nine ten', '#ffffff'), cell('TOPRIGHT', '#ffffff')] },
        { h: 20, cells: [cell('SECOND', '#ffeeee'), cell('ROW', '#ffeeee')] },
        { h: 20, cells: [cell('THIRD', '#eeffee'), cell('ROW', '#eeffee')] },
      ],
    }
    const { words, canvas } = await render(slide([table]))
    const g = canvas.getContext('2d')
    // Top of the second row's pink fill, down the middle of the first column.
    let pinkTop = -1
    for (let y = 0; y < canvas.height; y++) {
      const [R, G, B] = g.getImageData(65, y, 1, 1).data
      if (R > 250 && R - G > 10 && R - B > 10) { pinkTop = y; break }
    }
    const firstCell = words.filter((w) => /^[a-z]+$/.test(w.str))
    const lastBaseline = Math.max(...firstCell.map((w) => w.y))
    const second = words.find((w) => w.str === 'SECOND')
    const third = words.find((w) => w.str === 'THIRD')
    return { lines: new Set(firstCell.map((w) => w.y)).size, lastBaseline, pinkTop, second: second?.y, third: third?.y, size: second?.size }
  })
  check('canvas: the long table cell wraps onto several lines', r.lines >= 3, JSON.stringify(r))
  check('canvas: the next table row starts below the grown row\'s text', r.pinkTop > r.lastBaseline + 2, JSON.stringify(r))
  check('canvas: rows below a grown row keep their order and do not overlap', r.second > r.lastBaseline + r.size * 0.8 && r.third > r.second + r.size, JSON.stringify(r))
  await page.close()
}

async function splitRuns() {
  const { page } = await freshPage()
  const r = await page.evaluate(async () => {
    const { run, para, text, box, slide, render } = window.t
    // "Hello" is stored as two runs ("Hel" bold, "lo" red), as PowerPoint does after a partial format.
    const runs = [run('aaaa bbbb cccc Hel', { bold: true }), run('lo', { color: '#cc0000' }), run(' world dddd')]
    const broken = []
    let wrapped = 0
    for (let w = 40; w <= 260; w += 3) {
      const { words } = await render(slide([box(10, 10, w, 280, text([para(runs)]))]))
      const hel = words.find((x) => x.str === 'Hel')
      const lo = words.find((x) => x.str === 'lo')
      if (new Set(words.map((x) => x.line)).size > 1) wrapped++
      if (!hel || !lo || hel.line !== lo.line || Math.abs(hel.x + hel.w - lo.x) > 0.5) broken.push(w)
    }
    return { broken, wrapped }
  })
  check('canvas: the width sweep wraps the paragraph', r.wrapped > 20, JSON.stringify(r))
  check('canvas: a word stored as two runs never wraps between them', r.broken.length === 0, `widths ${r.broken.slice(0, 8).join(', ')}`)
  await page.close()
}

async function flippedGroups() {
  const { page } = await freshPage()
  const r = await page.evaluate(async () => {
    const { run, para, text, box, slide, render } = window.t
    const label = (x, y, extra) => box(x, y, 120, 40, text([para([run('Readable Ag')])]), { fill: { type: 'solid', color: '#ffe08a' }, ...extra })
    const group = (child, flip) => ({ type: 'group', x: 0, y: 0, w: 400, h: 300, rot: 0, shapes: [child], ...flip })
    const diff = (a, b) => {
      const da = a.getContext('2d').getImageData(0, 0, a.width, a.height).data
      const db = b.getContext('2d').getImageData(0, 0, b.width, b.height).data
      let n = 0
      let ink = 0
      for (let i = 0; i < da.length; i += 4) {
        if (da[i] < 100) ink++
        if (Math.abs(da[i] - db[i]) + Math.abs(da[i + 1] - db[i + 1]) + Math.abs(da[i + 2] - db[i + 2]) > 90) n++
      }
      return { n, ink }
    }
    // flipH: the child lands at the mirrored x and reads left to right, like an unflipped
    // shape placed there. flipV: PowerPoint turns the text upside down (a 180° rotation).
    const h = await render(slide([group(label(30, 50), { flipH: true })]))
    const hRef = await render(slide([label(400 - 30 - 120, 50)]))
    const v = await render(slide([group(label(30, 50), { flipV: true })]))
    const vRef = await render(slide([label(30, 300 - 50 - 40, { rot: 180 })]))
    return {
      h: diff(h.canvas, hRef.canvas), v: diff(v.canvas, vRef.canvas),
      hm: h.words[0]?.m, hx: h.words[0]?.x, refx: hRef.words[0]?.x,
    }
  })
  check('canvas: text in a horizontally flipped group is not mirrored', r.hm && r.hm[0] > 0 && Math.abs(r.hx - r.refx) < 0.5, JSON.stringify(r))
  check('canvas: a horizontally flipped group draws its text like an unflipped shape at the mirrored place', r.h.ink > 50 && r.h.n < 20, JSON.stringify(r.h))
  check('canvas: a vertically flipped group turns its text upside down, not mirrored', r.v.ink > 50 && r.v.n < 20, JSON.stringify(r.v))
  await page.close()
}

async function images() {
  const { page, problems } = await freshPage()
  const r = await page.evaluate(async () => {
    const { mod, box, slide, render, png, rgb } = window.t
    // More pictures on one slide than the old cache held (128): every one must be drawn.
    const N = 150
    const shapes = []
    for (let i = 0; i < N; i++) {
      const colour = `rgb(${(i * 37) % 200 + 20}, ${(i * 91) % 200 + 20}, ${(i * 53) % 200 + 20})`
      shapes.push({ type: 'image', x: (i % 15) * 26 + 5, y: Math.floor(i / 15) * 28 + 5, w: 22, h: 22, rot: 0, loadBlob: await png(4, 4, colour), crop: null, line: null, want: colour })
    }
    const many = await render(slide(shapes))
    const missing = shapes.filter((s) => {
      const want = s.want.match(/\d+/g).map(Number)
      const got = rgb(many.canvas, s.x + 11, s.y + 11)
      return got.some((v, k) => Math.abs(v - want[k]) > 6)
    }).length

    // A picture that times out once: the slide must not be cached without it, and the
    // next render retries it.
    mod.configureCaches({ imageTimeoutMs: 300 })
    const good = await (await png(8, 8, '#00a000'))()
    let calls = 0
    const flaky = () => { calls++; return calls === 1 ? new Promise(() => {}) : Promise.resolve(good) }
    const s = slide([box(0, 0, 10, 10, null), { type: 'image', x: 100, y: 100, w: 100, h: 100, rot: 0, loadBlob: flaky, crop: null, line: null }])
    const first = await render(s, { cache: true })
    const second = await render(s, { cache: true })

    // A picture that cannot be read (unzip.js keeps the rejected promise) or decoded is a
    // permanent failure: it is not retried, and the slide is cached.
    let badCalls = 0
    const unreadable = () => { badCalls++; return Promise.reject(new Error('corrupt part')) }
    const undecodable = () => { badCalls++; return Promise.resolve(new Blob(['not an image'], { type: 'image/png' })) }
    const bad = slide([{ type: 'image', x: 0, y: 0, w: 50, h: 50, rot: 0, loadBlob: unreadable, crop: null, line: null },
      { type: 'image', x: 60, y: 0, w: 50, h: 50, rot: 0, loadBlob: undecodable, crop: null, line: null }])
    const b1 = await render(bad, { cache: true })
    const b2 = await render(bad, { cache: true })
    const badCached = b1.ok && b2.ok && badCalls === 2
    return { missing, N, firstPixel: rgb(first.canvas, 150, 150), secondPixel: rgb(second.canvas, 150, 150), calls, badCached, badCalls }
  })
  check('canvas: a slide with more pictures than the old cache limit draws every picture', r.missing === 0, `${r.missing} of ${r.N} missing`)
  check('canvas: an unreadable or undecodable picture is a cached failure, not retried', r.badCached, JSON.stringify(r))
  check('canvas: a slide drawn while a picture timed out is not cached; the next render retries it',
    near(r.firstPixel, [255, 255, 255], 4) && near(r.secondPixel, [0, 160, 0]) && r.calls === 2, JSON.stringify(r))
  const unexpected = problems.filter((p) => !/Image failed to load/.test(p))
  check('canvas: pictures draw without console errors', unexpected.length === 0, unexpected.join(' | '))
  await page.close()
}

async function cacheLimits() {
  const { page } = await freshPage()
  const r = await page.evaluate(async () => {
    const { mod, slide, render, png, rgb } = window.t
    if (typeof mod.configureCaches !== 'function' || typeof mod.cacheStats !== 'function') return { missing: true }
    // Record every decode and every bitmap, to see what is decoded and what is closed.
    const bitmaps = []
    const real = window.createImageBitmap.bind(window)
    const sizes = []
    window.createImageBitmap = async (...args) => { const b = await real(...args); bitmaps.push(b); sizes.push([b.width, b.height]); return b }

    // A "deck" of 12 large photos (1000×1000, 4 MB decoded each), one per slide,
    // under a 10 MB image budget and a 400k-pixel render budget (a slide is 120k pixels).
    const IMAGE_BYTES = 10e6
    const RENDER_PIXELS = 400e3
    mod.configureCaches({ imageBytes: IMAGE_BYTES, renderPixels: RENDER_PIXELS })
    const colours = ['#ff0000', '#00ff00', '#0000ff', '#ffff00', '#00ffff', '#ff00ff', '#800000', '#008000', '#000080', '#808000', '#008080', '#800080']
    let peakImages = 0
    let peakRender = 0
    let wrong = 0
    for (let i = 0; i < colours.length; i++) {
      const loadBlob = await png(1000, 1000, colours[i])
      const s = slide([{ type: 'image', x: 0, y: 0, w: 400, h: 300, rot: 0, loadBlob, crop: null, line: null }])
      const out = await render(s, { cache: true })
      const want = colours[i].match(/[0-9a-f]{2}/g).map((h) => parseInt(h, 16))
      if (!rgb(out.canvas, 200, 150).every((v, k) => Math.abs(v - want[k]) < 4)) wrong++
      const st = mod.cacheStats()
      peakImages = Math.max(peakImages, st.imageBytes)
      peakRender = Math.max(peakRender, st.renderPixels)
    }
    const open = bitmaps.filter((b) => b.width > 0).length

    // A picture larger than the per-image limit is decoded straight to a reduced size
    // (aspect ratio kept). The size is read from the file header: PNG, JPEG and WebP.
    mod.configureCaches({ imagePixels: 1e6 })
    const half = async (type) => {
      // 2000×1000: red left half, blue right half.
      const c = new OffscreenCanvas(2000, 1000)
      const g = c.getContext('2d')
      g.fillStyle = '#ff0000'
      g.fillRect(0, 0, 1000, 1000)
      g.fillStyle = '#0000ff'
      g.fillRect(1000, 0, 1000, 1000)
      const blob = await c.convertToBlob({ type, quality: 1 })
      return () => Promise.resolve(blob)
    }
    const before = bitmaps.length
    const types = ['image/png', 'image/jpeg', 'image/webp']
    const big = []
    for (const type of types) big.push(await half(type))
    // Each picture drawn twice: whole, and cropped to its right half (which must be blue).
    const shapes = big.flatMap((loadBlob, i) => [
      { type: 'image', x: i * 130, y: 0, w: 120, h: 60, rot: 0, loadBlob, crop: null, line: null },
      { type: 'image', x: i * 130, y: 100, w: 120, h: 120, rot: 0, loadBlob, crop: { l: 0.5, t: 0, r: 0, b: 0 }, line: null },
    ])
    const reduced = await render(slide(shapes))
    const made = sizes.slice(before)
    const drawn = types.map((_, i) => ({
      left: rgb(reduced.canvas, i * 130 + 30, 30), right: rgb(reduced.canvas, i * 130 + 90, 30), crop: rgb(reduced.canvas, i * 130 + 10, 160),
    }))
    mod.clearCaches()
    const cleared = mod.cacheStats()
    const stillOpen = bitmaps.filter((b) => b.width > 0).length
    window.createImageBitmap = real
    return {
      peakImages, peakRender, wrong, open, cleared, stillOpen, IMAGE_BYTES, RENDER_PIXELS,
      made, drawn,
    }
  })
  if (r.missing) {
    check('canvas: the renderer exposes configureCaches() and cacheStats()', false)
    return page.close()
  }
  check('canvas: every large photo is drawn under a small image budget', r.wrong === 0, JSON.stringify(r))
  check('canvas: decoded images stay within the image byte budget', r.peakImages <= r.IMAGE_BYTES, JSON.stringify(r))
  check('canvas: cached slides stay within the render pixel budget', r.peakRender > 0 && r.peakRender <= r.RENDER_PIXELS, JSON.stringify(r))
  check('canvas: evicted pictures are closed', r.open <= Math.floor(r.IMAGE_BYTES / 4e6), JSON.stringify(r))
  check('canvas: an oversized picture is decoded at a reduced size with its aspect ratio',
    r.made.length === 3 && r.made.every(([w, h]) => w * h <= 1e6 && Math.abs(w / h - 2) < 0.01), JSON.stringify(r.made))
  check('canvas: a reduced picture draws whole and cropped like the original',
    r.drawn.every((d) => near(d.left, [255, 0, 0], 40) && near(d.right, [0, 0, 255], 40) && near(d.crop, [0, 0, 255], 40)), JSON.stringify(r.drawn))
  check('canvas: clearCaches() empties both caches and closes the pictures',
    r.cleared.imageBytes === 0 && r.cleared.renderPixels === 0 && r.stillOpen === 0, JSON.stringify(r))
  await page.close()
}

async function longPunctuation() {
  const { page } = await freshPage()
  const r = await page.evaluate(async () => {
    const { run, para, text, box, slide, render } = window.t
    // Thousands of characters that may not start a line, in a box narrower than one of them.
    const str = `日${'。'.repeat(6000)}本`
    const start = performance.now()
    const { words } = await render(slide([box(10, 10, 8, 280, text([para([run(str)])]))]))
    return { ms: performance.now() - start, kept: words.map((w) => w.str).join('').length === str.length }
  })
  check('canvas: a long run of line-start punctuation wider than the box lays out in linear time', r.ms < 1500 && r.kept, JSON.stringify(r))
  await page.close()
}

export default async function canvas() {
  for (const [name, fn] of [['tables', tables], ['split runs', splitRuns], ['flipped groups', flippedGroups], ['images', images], ['cache limits', cacheLimits], ['punctuation', longPunctuation]]) {
    try {
      await fn()
    } catch (err) {
      check(`canvas: ${name} checks ran`, false, String(err))
    }
  }
}
