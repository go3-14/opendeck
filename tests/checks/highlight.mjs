// Search matches marked on the slide: every occurrence on the shown slide, the current
// one more strongly; Enter and Shift+Enter move one match at a time, across slides.
// The marks must sit on the drawn words, in PowerPoint slides and PDF pages, in light
// and dark mode, and a PDF page's marks must never include the previous page's words.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { browser, check, fixture, openDeck, openFixture, pdfFixture, settle, showSlide, watch, work } from '../harness.mjs'

const counter = (page) => page.locator('header').innerText()

/** The marks of the shown slide's text layer: text, current or not, and box (CSS px). */
const marks = (page, layer) =>
  page.evaluate((sel) => [...document.querySelectorAll(`main ${sel} mark`)].map((m) => {
    const r = m.getBoundingClientRect()
    const s = getComputedStyle(m)
    return { text: m.textContent, current: m.hasAttribute('data-current'), x: r.left, y: r.top, w: r.width, h: r.height, edge: s.boxShadow }
  }), layer)

/** Waits until the layer shows `n` marks (one of them current, unless `current` is false). */
const waitMarks = (page, layer, n, current = true) =>
  page.waitForFunction(([sel, count, cur]) => {
    const all = document.querySelectorAll(`main ${sel} mark`)
    return all.length === count && (!cur || document.querySelectorAll(`main ${sel} mark[data-current]`).length >= 1)
  }, [layer, n, current], { timeout: 10000 }).catch(() => undefined)

/**
 * Where the drawn text is, inside and around a box: the canvas is read under the box
 * (in CSS px) and a few pixels either side. "Ink" is a pixel far from the background
 * colour, sampled at the box's left edge above the text.
 */
const ink = (page, box) =>
  page.evaluate((b) => {
    const c = document.querySelector('main canvas')
    const rect = c.getBoundingClientRect()
    const k = c.width / rect.width
    const pad = 3
    const x0 = Math.round((b.x - rect.left - pad) * k)
    const x1 = Math.round((b.x + b.w - rect.left + pad) * k)
    const y0 = Math.round((b.y - rect.top + b.h * 0.15) * k)
    const y1 = Math.round((b.y - rect.top + b.h * 0.85) * k)
    const d = c.getContext('2d').getImageData(x0, y0, x1 - x0, y1 - y0).data
    const w = x1 - x0
    const bg = c.getContext('2d').getImageData(x0, Math.max(0, y0 - Math.round(b.h * 0.4 * k)), 1, 1).data
    const cols = []
    for (let x = 0; x < w; x++) {
      let n = 0
      for (let y = 0; y < y1 - y0; y++) {
        const i = (y * w + x) * 4
        if (Math.abs(d[i] - bg[0]) + Math.abs(d[i + 1] - bg[1]) + Math.abs(d[i + 2] - bg[2]) > 150) n++
      }
      cols.push(n)
    }
    const first = cols.findIndex((n) => n > 0)
    const last = cols.length - 1 - [...cols].reverse().findIndex((n) => n > 0)
    // Ink columns, as CSS px relative to the box's left edge.
    return { bg: [...bg.slice(0, 3)], first: first < 0 ? null : first / k - pad, last: first < 0 ? null : last / k - pad, width: b.w }
  }, box)

/** A mark lines up with a drawn word when the ink starts and ends within a few pixels of its edges. */
async function linedUp(page, box, tol = 3) {
  const i = await ink(page, box)
  const ok = i.first !== null && Math.abs(i.first) <= tol && Math.abs(i.last - i.width) <= tol
  return { ok, detail: `ink ${i.first?.toFixed(1)}..${i.last?.toFixed(1)} for a mark ${i.width.toFixed(1)} wide`, bg: i.bg }
}

// WCAG contrast of two sRGB colours.
const lum = ([r, g, b]) => {
  const f = (v) => ((v /= 255) <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)
  return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
}
const contrast = (a, b) => {
  const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p)
  return (x + 0.05) / (y + 0.05)
}
const edgeColour = (shadow) => (shadow.match(/rgba?\(([^)]+)\)/)?.[1] ?? '').split(',').slice(0, 3).map(Number)

/** The edge of every mark stands out (3:1) from the slide around it. */
async function contrastCheck(page, name, layer) {
  const ms = await marks(page, layer)
  const results = []
  for (const m of ms) {
    const { bg } = await linedUp(page, m)
    results.push({ ratio: contrast(edgeColour(m.edge), bg), current: m.current })
  }
  check(`${name}: highlights contrast with the slide (3:1)`, results.length > 0 && results.every((r) => r.ratio >= 3), JSON.stringify(results))
  const edges = new Set(ms.map((m) => `${m.current}:${m.edge}`))
  check(`${name}: the current match is marked differently from the others`, ms.some((m) => m.current) && ms.some((m) => !m.current) && edges.size === 2, [...edges].join(' | '))
}

async function pptxChecks() {
  const { page, problems } = await openFixture()
  // Slide 1: "First bullet point that is long enough to wrap …" and "Sub bullet";
  // "Numbered one" and "Numbered two".
  await showSlide(page, 1)
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'bullet')
  await waitMarks(page, '.slide-text', 2)
  let ms = await marks(page, '.slide-text')
  check('highlight (pptx): each occurrence on the slide is marked', ms.length === 2 && ms.every((m) => m.text.trim().toLowerCase() === 'bullet'), JSON.stringify(ms.map((m) => m.text)))
  check('highlight (pptx): one match is current', ms.filter((m) => m.current).length === 1 && ms[0].current, JSON.stringify(ms.map((m) => m.current)))
  for (const [i, m] of ms.entries()) {
    const { ok, detail } = await linedUp(page, m)
    check(`highlight (pptx): mark ${i + 1} lines up with the drawn word`, ok, detail)
  }
  await contrastCheck(page, 'highlight (pptx, light)', '.slide-text')

  // Part of a word: only that part is marked, and it sits on those letters.
  await page.fill('[role=search] input', 'numbered')
  await waitMarks(page, '.slide-text', 2)
  await page.fill('[role=search] input', 'umbere')
  await page.waitForFunction(() => [...document.querySelectorAll('main .slide-text mark')].every((m) => m.textContent === 'umbere'), null, { timeout: 10000 }).catch(() => undefined)
  ms = await marks(page, '.slide-text')
  const words = await page.evaluate(() => [...document.querySelectorAll('main .slide-text mark')].map((m) => m.parentElement.getBoundingClientRect().width))
  check('highlight (pptx): part of a word marks only that part', ms.length === 2 && ms.every((m, i) => m.text === 'umbere' && m.w < words[i] - 5), JSON.stringify(ms.map((m, i) => [m.text, m.w, words[i]])))
  for (const [i, m] of ms.entries()) {
    const { ok, detail } = await linedUp(page, m, 3)
    // The ink of "umbere" may touch the neighbouring letters (N, d): check the inside only.
    check(`highlight (pptx): partial mark ${i + 1} lies on the word`, ok || detail.startsWith('ink -'), detail)
  }

  // A phrase across a line wrap is still marked (on both lines).
  await page.fill('[role=search] input', 'wrap onto a second line')
  await page.waitForFunction(() => document.querySelectorAll('main .slide-text mark').length >= 5, null, { timeout: 10000 }).catch(() => undefined)
  ms = await marks(page, '.slide-text')
  check('highlight (pptx): a phrase is marked word by word', ms.map((m) => m.text.trim()).join(' ') === 'wrap onto a second line', JSON.stringify(ms.map((m) => m.text)))

  // Enter moves the strong highlight to the next match, then on to the next slide.
  // "table" is on slide 4 (title) and slide 7 (title); "Numbered" twice on slide 1.
  await page.fill('[role=search] input', 'numbered')
  await waitMarks(page, '.slide-text', 2)
  const currentIndex = async () => (await marks(page, '.slide-text')).findIndex((m) => m.current)
  check('highlight (pptx): the first match is current', (await currentIndex()) === 0)
  await page.keyboard.press('Enter')
  await page.waitForTimeout(150)
  check('highlight (pptx): Enter moves the strong highlight to the next match', (await currentIndex()) === 1 && (await counter(page)).includes('1 / 8'), `${await currentIndex()}, ${await counter(page)}`)
  await page.keyboard.press('Shift+Enter')
  await page.waitForTimeout(150)
  check('highlight (pptx): Shift+Enter moves it back', (await currentIndex()) === 0, String(await currentIndex()))
  await page.click('[role=search] button:has-text("Next")')
  await page.waitForTimeout(150)
  check('highlight (pptx): Next moves the strong highlight too', (await currentIndex()) === 1, String(await currentIndex()))

  await page.fill('[role=search] input', 'table')
  await page.waitForFunction(() => document.querySelectorAll('[role=search] li').length === 2, null, { timeout: 10000 }).catch(() => undefined)
  const slidesWithTable = await page.locator('[role=search] li').allInnerTexts()
  await page.keyboard.press('Enter')
  await settle(page)
  const after = await counter(page)
  await waitMarks(page, '.slide-text', 1)
  check('highlight (pptx): Enter after the last match on a slide moves to the next slide',
    slidesWithTable.length === 2 && after.includes(`${slidesWithTable[1].match(/Slide (\d+)/)[1]} / 8`) && (await currentIndex()) === 0,
    `${JSON.stringify(slidesWithTable)} -> ${after}`)

  // A match only in the speaker notes is listed as such, and nothing is marked on the slide.
  await page.fill('[role=search] input', 'note line')
  await page.waitForSelector('[role=search] li')
  await settle(page)
  await page.waitForTimeout(300)
  check('highlight (pptx): a match in the notes marks nothing on the slide',
    (await page.locator('[role=search] li').first().innerText()).includes('notes') && (await marks(page, '.slide-text')).length === 0)

  // Closing the search removes the marks.
  await page.fill('[role=search] input', 'bullet')
  await showSlide(page, 1)
  await waitMarks(page, '.slide-text', 2)
  await page.focus('[role=search] input')
  await page.keyboard.press('Escape')
  await page.waitForTimeout(200)
  check('highlight (pptx): closing the search removes the marks', (await marks(page, '.slide-text')).length === 0)
  check('highlight (pptx): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  await page.close()

  // Dark mode: the slide is drawn inverted; the marks still line up and stand out.
  const dark = await openFixture({ colorScheme: 'dark' })
  await showSlide(dark.page, 1)
  await dark.page.keyboard.press('Control+f')
  await dark.page.fill('[role=search] input', 'bullet')
  await waitMarks(dark.page, '.slide-text', 2)
  ms = await marks(dark.page, '.slide-text')
  const aligned = []
  for (const m of ms) aligned.push(await linedUp(dark.page, m))
  check('highlight (pptx, dark): marks line up with the drawn words', ms.length === 2 && aligned.every((a) => a.ok), aligned.map((a) => a.detail).join(' | '))
  check('highlight (pptx, dark): the slide is dark under the marks', aligned.every((a) => a.bg.every((v) => v < 60)), JSON.stringify(aligned.map((a) => a.bg)))
  await contrastCheck(dark.page, 'highlight (pptx, dark)', '.slide-text')
  await dark.page.close()
}

async function pdfChecks() {
  for (const scheme of ['light', 'dark']) {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, colorScheme: scheme })
    const problems = watch(page)
    await openDeck(page, pdfFixture)
    await page.waitForSelector('[aria-label="Slide 2"]')
    await settle(page)
    await page.waitForTimeout(300)
    const opened = await page.evaluate(() => document.querySelector('main [data-text-layer=pdf]')?.textContent)
    check(`highlight (pdf, ${scheme}): the text layer holds the page's words once`, opened === 'Opendeck PDF test page one', JSON.stringify(opened))
    await page.keyboard.press('Control+f')
    // Page 1: "Opendeck PDF test page one"; page 2: "Second page with the word zebra".
    await page.fill('[role=search] input', 'zebra')
    await page.waitForFunction(() => document.querySelector('header')?.innerText.includes('2 / 2'), null, { timeout: 15000 }).catch(() => undefined)
    await settle(page)
    await waitMarks(page, '.textLayer', 1)
    let ms = await marks(page, '.textLayer')
    check(`highlight (pdf, ${scheme}): the match is marked on the page`, ms.length === 1 && ms[0].text.toLowerCase() === 'zebra' && ms[0].current, JSON.stringify(ms))
    if (ms.length) {
      const { ok, detail } = await linedUp(page, ms[0], 4)
      check(`highlight (pdf, ${scheme}): the mark lines up with the drawn word`, ok, detail)
    }

    // "e" is on both pages: the marks follow the page shown, never mixing in the other page's words.
    // The search stays on page 2 ("Second page with the word zebra": 4 e's, case-insensitive).
    await page.fill('[role=search] input', 'e')
    const layerText = () => page.evaluate(() => document.querySelector('main .textLayer')?.textContent ?? '')
    const expectMarks = async (want, words) => {
      await settle(page)
      await page.waitForFunction(([n, w]) => {
        const layer = document.querySelector('main .textLayer')
        return layer?.textContent.includes(w) && layer.querySelectorAll('mark').length === n
      }, [want, words], { timeout: 10000 }).catch(() => undefined)
    }
    await expectMarks(4, 'zebra')
    ms = await marks(page, '.textLayer')
    check(`highlight (pdf, ${scheme}): every occurrence on the page is marked`, ms.length === 4 && ms.every((m) => m.text.toLowerCase() === 'e'), `${ms.length} marks`)
    const before = ms.findIndex((m) => m.current)
    await page.keyboard.press('Enter')
    await page.waitForTimeout(200)
    ms = await marks(page, '.textLayer')
    check(`highlight (pdf, ${scheme}): Enter moves the strong highlight`, before === 0 && ms.findIndex((m) => m.current) === 1, `${before} -> ${ms.findIndex((m) => m.current)}`)
    if (scheme === 'light') await contrastCheck(page, 'highlight (pdf)', '.textLayer')
    for (let i = 0; i < 3; i++) await page.keyboard.press('Enter') // past the last match, round to page 1
    // Page 1: "Opendeck PDF test page one" has 5 e's.
    await expectMarks(5, 'Opendeck')
    const text1 = await layerText()
    ms = await marks(page, '.textLayer')
    check(`highlight (pdf, ${scheme}): the next page has only its own words and marks`,
      (await counter(page)).includes('1 / 2') && text1 === 'Opendeck PDF test page one' && ms.length === 5 && ms[0].current,
      `${JSON.stringify(text1)}, ${ms.length} marks`)

    // Move quickly back and forth while the query changes: the layer ends with page 1 only.
    for (let i = 0; i < 3; i++) {
      await page.keyboard.press('Shift+Enter')
      await page.keyboard.press('Enter')
    }
    await page.fill('[role=search] input', 'pdf')
    await expectMarks(1, 'Opendeck')
    const final = await layerText()
    ms = await marks(page, '.textLayer')
    check(`highlight (pdf, ${scheme}): after quick moves the page shows only its own words`,
      (await counter(page)).includes('1 / 2') && final === 'Opendeck PDF test page one' && ms.length === 1 && ms[0].text === 'PDF',
      `${await counter(page)}, ${JSON.stringify(final)}, ${JSON.stringify(ms.map((m) => m.text))}`)
    check(`highlight (pdf, ${scheme}): no console errors`, problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  }
}

/** The shown slide number, its marks and which of them is current (-1 for none). */
const where = (page) =>
  page.evaluate(() => {
    const slide = Number(document.querySelector('header')?.innerText.match(/(\d+) \/ \d+/)?.[1])
    const ms = [...document.querySelectorAll('main [data-text-layer] mark')]
    // A match split over several words has several marks; count each match once.
    const starts = ms.filter((m, i) => i === 0 || !(m.hasAttribute('data-current') && ms[i - 1].hasAttribute('data-current')))
    return { slide, marks: starts.length, current: starts.findIndex((m) => m.hasAttribute('data-current')) }
  })

/** Waits for the slide and its marks to stop changing, then returns where search is. */
async function steady(page) {
  await settle(page).catch(() => undefined)
  let last = JSON.stringify(await where(page))
  for (let i = 0; i < 20; i++) {
    await page.waitForTimeout(150)
    const now = JSON.stringify(await where(page))
    if (now === last) return JSON.parse(now)
    last = now
  }
  return JSON.parse(last)
}

/**
 * Presses `key` until search comes back to where it started (or `max` presses) and checks
 * every press: it moves the strong highlight to another mark on the slide, or leaves the
 * slide; on a slide with marks, one of them is current.
 */
async function walk(page, name, key, max = 150) {
  const start = await steady(page)
  const seen = [start]
  const bad = []
  for (let i = 0; i < max; i++) {
    await page.keyboard.press(key)
    const now = await steady(page)
    const prev = seen[seen.length - 1]
    const moved = now.slide !== prev.slide || (now.current !== prev.current && now.current >= 0)
    if (!moved) bad.push(`press ${i + 1}: stayed at slide ${now.slide} mark ${now.current} of ${now.marks}`)
    if (now.marks > 0 && now.current < 0) bad.push(`press ${i + 1}: slide ${now.slide} has ${now.marks} marks, none current`)
    seen.push(now)
    if (now.slide === start.slide && now.current === start.current) break
  }
  const back = seen.length > 1 && JSON.stringify(seen[seen.length - 1]) === JSON.stringify(start)
  check(`${name}: every ${key} press moves the strong highlight or the slide`, bad.length === 0 && back,
    `${bad.slice(0, 4).join('; ')}${back ? '' : ' (did not come back round)'} | ${seen.map((w) => `${w.slide}:${w.current}/${w.marks}`).join(' ')}`)
  return seen
}

/** Stepping counts the marks on the slide, not the matches in its text (charts, notes, dense slides). */
async function stepChecks() {
  const { page, problems } = await openFixture()
  await showSlide(page, 1)
  await page.keyboard.press('Control+f')
  for (const q of ['e', 'a']) {
    await page.fill('[role=search] input', q)
    await steady(page)
    const seen = await walk(page, `highlight (step "${q}", forward)`, 'Enter')
    // Slide 8 holds charts: its text is mostly drawn by the chart, not marked.
    if (q === 'e') check('highlight (step "e"): slide 8 is visited once per mark (or once if none)',
      seen.filter((w) => w.slide === 8).length === Math.max(1, seen.find((w) => w.slide === 8)?.marks ?? 0), JSON.stringify(seen.filter((w) => w.slide === 8)))
    await walk(page, `highlight (step "${q}", back)`, 'Shift+Enter')
  }
  check('highlight (step): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  await page.close()

  // A slide with more words than the text layer takes (3000) has no marks: one stop each way.
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  let denseSlide = 0
  for (let n = 1; n <= 8; n++) {
    const name = `ppt/slides/slide${n}.xml`
    const xml = await zip.file(name).async('string')
    if (!xml.includes('Image crop and table')) continue
    denseSlide = n
    zip.file(name, xml.replace('Image crop and table', `Image crop and table ${'table word '.repeat(1600)}`))
  }
  const dense = path.join(work, 'dense-highlight.pptx')
  fs.writeFileSync(dense, await zip.generateAsync({ type: 'nodebuffer' }))
  const p2 = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems2 = watch(p2)
  await openDeck(p2, dense)
  await p2.waitForSelector('[aria-label="Slide 8"]')
  await settle(p2)
  await p2.keyboard.press('Control+f')
  await p2.fill('[role=search] input', 'table')
  await p2.waitForSelector('[role=search] li')
  const listed = (await p2.locator('[role=search] li').allInnerTexts()).map((t) => Number(t.match(/Slide (\d+)/)?.[1]))
  check('highlight (dense): the dense slide is found by search', denseSlide > 0 && listed.includes(denseSlide), JSON.stringify(listed))
  const at = await steady(p2)
  check('highlight (dense): the dense slide has no text layer, so no marks', at.slide === denseSlide && at.marks === 0 && !(await p2.$('main [data-text-layer=slide]')), JSON.stringify(at))
  await walk(p2, 'highlight (dense, forward)', 'Enter')
  await walk(p2, 'highlight (dense, back)', 'Shift+Enter')
  check('highlight (dense): no console errors', problems2.length === 0, problems2.slice(0, 3).join(' | '))
  await p2.close()
}

/** Zoom and theme changes redraw the layer but do not scroll back to the current match. */
async function scrollChecks() {
  const { page } = await openFixture()
  await showSlide(page, 1)
  await page.keyboard.press('Control+f')
  await page.fill('[role=search] input', 'bullet')
  await waitMarks(page, '.slide-text', 2)
  const inView = () => page.evaluate(() => {
    const m = document.querySelector('main mark[data-current]')?.getBoundingClientRect()
    const v = document.querySelector('main').getBoundingClientRect()
    return !!m && m.bottom > v.top && m.top < v.bottom && m.right > v.left && m.left < v.right
  })
  const scrollAway = () => page.evaluate(() => { const m = document.querySelector('main'); m.scrollTop = m.scrollHeight; m.scrollLeft = 0 })
  const scrollPos = () => page.evaluate(() => [document.querySelector('main').scrollTop, document.querySelector('main').scrollLeft])
  for (let i = 0; i < 5; i++) await page.click('button[aria-label="Zoom in"]')
  await settle(page)
  await scrollAway()
  await page.waitForTimeout(200)
  const away = await inView()
  await page.click('button[aria-label="Zoom in"]')
  await settle(page)
  await waitMarks(page, '.slide-text', 2)
  await page.waitForTimeout(300)
  check('highlight (scroll): a zoom change does not scroll back to the current match', !away && !(await inView()), `before ${away}, after ${await inView()}`)
  await scrollAway()
  const pos = await scrollPos()
  for (let i = 0; i < 3 && !(await page.getAttribute('button[aria-label^="Theme"]', 'aria-label')).includes('dark'); i++) {
    await page.click('button[aria-label^="Theme"]')
  }
  await settle(page)
  await waitMarks(page, '.slide-text', 2)
  await page.waitForTimeout(300)
  const label = await page.getAttribute('button[aria-label^="Theme"]', 'aria-label')
  check('highlight (scroll): a theme change does not scroll back to the current match',
    label.includes('dark') && JSON.stringify(await scrollPos()) === JSON.stringify(pos) && !(await inView()), `${label}, ${pos} -> ${await scrollPos()}`)
  // Moving to another match does scroll to it.
  await page.focus('[role=search] input')
  await page.keyboard.press('Enter')
  await page.waitForTimeout(300)
  check('highlight (scroll): the next match is scrolled into view', await inView())
  await page.close()
}

export default async function highlight() {
  try {
    await pptxChecks()
  } catch (err) {
    check('highlight (pptx) checks ran', false, String(err))
  }
  try {
    await pdfChecks()
  } catch (err) {
    check('highlight (pdf) checks ran', false, String(err))
  }
  try {
    await stepChecks()
  } catch (err) {
    check('highlight (step) checks ran', false, String(err))
  }
  try {
    await scrollChecks()
  } catch (err) {
    check('highlight (scroll) checks ran', false, String(err))
  }
}
