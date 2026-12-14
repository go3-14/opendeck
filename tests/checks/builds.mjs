// By-paragraph builds (issue #2): a text box built by paragraph (<p:txEl><p:pRg>) reveals
// one paragraph per click in the slideshow. A paragraph not shown yet keeps its place (the
// ones already shown never move) and is left out of the selectable text and the links.
// Every static view (viewer, thumbnails, print) shows all paragraphs.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import {
  SHOW, browser, check, countColour, fixture, menuItem, openDeck, openMenu, origin, settle, watch, work,
} from '../harness.mjs'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LINK = 'https://example.com/builds'

// ─── Building blocks ──────────────────────────────────────────────────────────

/** One effect (entrance, exit or emphasis) on a target (<p:spTgt> contents). */
const effect = (id, cls, spid, target = '') =>
  `<p:par><p:cTn id="${id}" presetID="1" presetClass="${cls}" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
  `<p:set><p:cBhvr><p:cTn id="${id + 1}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}">${target}</p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>` +
  `<p:to><p:strVal val="${cls === 'exit' ? 'hidden' : 'visible'}"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`
/** A paragraph range target (<p:txEl>). */
const paras = (st, end = st) => `<p:txEl><p:pRg st="${st}" end="${end}"/></p:txEl>`
/** One click of the main sequence, playing the given effects. */
const click = (id, effects) =>
  `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
  `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>` +
  '</p:childTnLst></p:cTn></p:par>'
const timing = (clicks, bld = '') =>
  '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
  '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
  clicks.map((effects, k) => click(100 + 10 * k, effects)).join('') +
  `</p:childTnLst></p:cTn><p:prevCondLst/><p:nextCondLst/></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>${bld}</p:timing>`

/** A slide (960 × 540 pt) with text boxes 5 and 6, three paragraphs each, centred vertically. */
function modelSlide(clicks) {
  const box = (id, y) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="914400" y="${y}"/><a:ext cx="4572000" cy="2286000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:t>One</a:t></a:r></a:p><a:p><a:r><a:t>Two</a:t></a:r></a:p><a:p><a:r><a:t>Three</a:t></a:r></a:p></p:txBody></p:sp>'
  return `<p:sld xmlns:a="${A}" xmlns:p="${P}"><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
    `${box(5, 457200)}${box(6, 3657600)}</p:spTree></p:cSld>${timing(clicks, '<p:bldLst><p:bldP spid="5" grpId="0" build="p"/></p:bldLst>')}</p:sld>`
}

// Shape 5 built by paragraph, one click each; then shape 6 as a whole.
const BY_PARAGRAPH = [
  effect(1000, 'entr', 5, paras(0)),
  effect(1010, 'entr', 5, paras(1)),
  effect(1020, 'entr', 5, paras(2)),
  effect(1030, 'entr', 6),
]

/** Parses a slide in the page and returns its animation model. */
const parseAnimation = (page, xml) => page.evaluate(async (x) => {
  const { parseSlide } = await import('/__renderer/parse-slide.js')
  const { parseThemeChain } = await import('/__renderer/parse-theme.js')
  return parseSlide(x, parseThemeChain(x, null, null, null), new Map(), { width: 960, height: 540 }).animation
}, xml)

const key = (t) => (t.para === undefined ? `${t.id}` : `${t.id}:${t.para}`)
const stepKeys = (anim) => JSON.stringify((anim?.clickSteps ?? []).map((s) => s.map((e) => `${e.show ? '+' : '-'}${key(e)}`)))

// ─── The model ────────────────────────────────────────────────────────────────

async function model(page) {
  const anim = await parseAnimation(page, modelSlide(BY_PARAGRAPH))
  check('builds: every paragraph of a by-paragraph build starts hidden, and the whole shape 6',
    JSON.stringify((anim?.initialHidden ?? []).map(key).sort()) === '["5:0","5:1","5:2","6"]', JSON.stringify(anim?.initialHidden))
  check('builds: one click per paragraph, then shape 6 (4 clicks)',
    stepKeys(anim) === '[["+5:0"],["+5:1"],["+5:2"],["+6"]]', stepKeys(anim))

  // A range shows several paragraphs at once; an exit hides one again.
  const ranged = await parseAnimation(page, modelSlide([
    effect(1000, 'entr', 5, paras(0, 1)), effect(1010, 'entr', 5, paras(2)), effect(1020, 'exit', 5, paras(0)),
  ]))
  check('builds: a paragraph range is one click; an exit by paragraph is a click',
    stepKeys(ranged) === '[["+5:0","+5:1"],["+5:2"],["-5:0"]]', stepKeys(ranged))

  // Clicks that change nothing are still left out: an emphasis, or showing a shown paragraph.
  const empty = await parseAnimation(page, modelSlide([
    effect(1000, 'entr', 5, paras(0)), effect(1010, 'emph', 5, paras(0)), effect(1020, 'entr', 5, paras(0)), effect(1030, 'entr', 5, paras(1)),
  ]))
  check('builds: clicks that change nothing are left out (emphasis, an already shown paragraph)',
    stepKeys(empty) === '[["+5:0"],["+5:1"]]', stepKeys(empty))

  // A range is cut to the paragraphs the shape has (three), not two billion.
  const huge = await parseAnimation(page, modelSlide([effect(1000, 'entr', 5, paras(0, 2000000000))]))
  check('builds: a huge paragraph range is cut to the shape\'s paragraphs',
    stepKeys(huge) === '[["+5:0","+5:1","+5:2"]]', stepKeys(huge))
  // A range on a shape with no text counts as the whole shape.
  const noText = await parseAnimation(page, modelSlide([effect(1000, 'entr', 9, paras(0, 5))]))
  check('builds: a paragraph range on a shape without text is the whole shape', stepKeys(noText) === '[["+9"]]', stepKeys(noText))

  await hostileTiming(page)
}

/**
 * A shape with 1000 paragraphs and 200 effects in one click, each over all of them
 * (about 40 KB of XML). Listing every paragraph of every effect (200,000 targets) used
 * to overflow the stack, making the slide unreadable, and took seconds.
 */
async function hostileTiming(page) {
  const many = `<p:sp><p:nvSpPr><p:cNvPr id="7" name="Many"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    '<p:spPr><a:xfrm><a:off x="6400800" y="457200"/><a:ext cx="2286000" cy="2286000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${'<a:p/>'.repeat(1000)}</p:txBody></p:sp>`
  const effects = Array.from({ length: 200 }, (_, k) => effect(1000 + 10 * k, 'entr', 7, paras(0, 999))).join('')
  const xml = modelSlide([effects]).replace('</p:spTree>', `${many}</p:spTree>`)
  const result = await page.evaluate(async (x) => {
    const { parseSlide } = await import('/__renderer/parse-slide.js')
    const { parseThemeChain } = await import('/__renderer/parse-theme.js')
    const started = performance.now()
    try {
      const model = parseSlide(x, parseThemeChain(x, null, null, null), new Map(), { width: 960, height: 540 })
      const targets = model.animation?.clickSteps.reduce((n, s) => n + s.length, 0) ?? 0
      return { ms: performance.now() - started, shapes: model.shapes.length, steps: model.animation?.clickSteps.length ?? 0, targets }
    } catch (err) {
      return { error: String(err) }
    }
  }, xml)
  check('builds: 200 effects over 1000 paragraphs each do not make the slide unreadable', !result.error && result.shapes === 3, JSON.stringify(result))
  check('builds: such a timing list keeps its click', result.steps === 1, JSON.stringify(result))
  check('builds: paragraph targets per slide are capped', result.targets > 0 && result.targets <= 20000, JSON.stringify(result))
  check('builds: such a timing list parses quickly', result.ms < 1000, `${Math.round(result.ms ?? -1)} ms`)

  // A timing list that cannot be read costs only the builds: the slide still parses.
  const dropped = await page.evaluate(async (x) => {
    const { parseSlide } = await import('/__renderer/parse-slide.js')
    const { parseThemeChain } = await import('/__renderer/parse-theme.js')
    const theme = parseThemeChain(x, null, null, null)
    const real = Element.prototype.getAttribute
    const warn = console.warn
    console.warn = () => {} // the parser reports the failure; that is expected here
    Element.prototype.getAttribute = function (name) {
      if (name === 'presetClass') throw new Error('unreadable timing')
      return real.call(this, name)
    }
    try {
      const model = parseSlide(x, theme, new Map(), { width: 960, height: 540 })
      return { shapes: model.shapes.length, animation: model.animation }
    } catch (err) {
      return { error: String(err) }
    } finally {
      Element.prototype.getAttribute = real
      console.warn = warn
    }
  }, modelSlide(BY_PARAGRAPH))
  check('builds: an animation that fails to parse drops only the animation',
    !dropped.error && dropped.shapes === 2 && dropped.animation === null, JSON.stringify(dropped))
}

// ─── Drawing: hidden paragraphs, their place, text and the render cache ──────

async function drawing(page) {
  const result = await page.evaluate(async (xml) => {
    const { parseSlide } = await import('/__renderer/parse-slide.js')
    const { parseThemeChain } = await import('/__renderer/parse-theme.js')
    const { renderSlide, animationStepCount } = await import('/__renderer/render-canvas.js')
    const slide = parseSlide(xml, parseThemeChain(xml, null, null, null), new Map(), { width: 960, height: 540 })
    const canvas = document.createElement('canvas')
    const words = async (step, cache = false) => {
      let boxes = null
      await renderSlide(slide, canvas, 1, 1, { step, cache, onText: (b) => { boxes = b } })
      return (boxes ?? []).map((b) => ({ str: b.str, y: Math.round(b.y * 100) / 100 }))
    }
    const out = { count: animationStepCount(slide), steps: {} }
    for (const step of [0, 1, 2, 3, 4, 'all']) out.steps[step] = await words(step === 'all' ? undefined : step)
    // Cached renders of different steps stay apart.
    out.cached = [(await words(1, true)).map((w) => w.str), (await words(3, true)).map((w) => w.str), (await words(1, true)).map((w) => w.str)]
    return out
  }, modelSlide(BY_PARAGRAPH))

  const strs = (step) => (result.steps[step] ?? []).map((w) => w.str).join(' ')
  check('builds: the step count includes each paragraph click', result.count === 4, String(result.count))
  check('builds: before the first click no word of the built text is painted', strs(0) === '', strs(0))
  check('builds: click 1 paints only the first paragraph (and no other text)', strs(1) === 'One', strs(1))
  check('builds: click 2 adds the second paragraph', strs(2) === 'One Two', strs(2))
  check('builds: click 3 adds the third paragraph', strs(3) === 'One Two Three', strs(3))
  check('builds: click 4 shows shape 6 whole', strs(4) === 'One Two Three One Two Three', strs(4))
  check('builds: with no step (viewer, print, export, thumbnails) everything is painted', strs('all') === 'One Two Three One Two Three', strs('all'))
  // Centred text: if hidden paragraphs left the layout, "One" would move down.
  const yOf = (step, str) => result.steps[step]?.find((w) => w.str === str)?.y
  check('builds: a shown paragraph does not move when the next one appears',
    yOf(1, 'One') != null && yOf(1, 'One') === yOf(3, 'One') && yOf(1, 'One') === yOf('all', 'One') && yOf(2, 'Two') === yOf('all', 'Two'),
    `One at ${yOf(1, 'One')}, ${yOf(3, 'One')}, ${yOf('all', 'One')}; Two at ${yOf(2, 'Two')}, ${yOf('all', 'Two')}`)
  check('builds: the render cache keeps steps apart',
    JSON.stringify(result.cached) === '[["One"],["One","Two","Three"],["One"]]', JSON.stringify(result.cached))
}

// ─── End to end: viewer, thumbnail, print and slideshow ───────────────────────

const RED = [255, 0, 0]
const GREEN = [0, 176, 80]
const HLINK = [0x05, 0x63, 0xc1] // the fixture theme's hyperlink colour
const BODY = [40, 126, 924, 482] // slide 1's body placeholder, in points

/** The fixture deck with slide 1's body replaced by three paragraphs built one per click. */
async function buildDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const part = 'ppt/slides/slide1.xml'
  const xml = await zip.file(part).async('string')
  const para = (runs) => `<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>${runs}</a:p>`
  // Large bold text, so the colours still show in the small thumbnail.
  const run = (t, color) => `<a:r><a:rPr lang="en-US" sz="6000" b="1"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:rPr><a:t>${t}</a:t></a:r>`
  const body =
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>' +
    para(run('Alpha Alpha Alpha', 'FF0000')) +
    para(run('Bravo Bravo Bravo', '00B050')) +
    para(`<a:r><a:rPr lang="en-US" sz="6000" b="1"><a:hlinkClick r:id="rId90"/></a:rPr><a:t>Charlie link</a:t></a:r>`) +
    '</p:txBody>'
  let next = xml.replace(/<p:txBody>(?:(?!<\/p:txBody>)[\s\S])*First bullet[\s\S]*?<\/p:txBody>/, body)
  if (next === xml) throw new Error('slide 1 body text not found')
  const spid = /<p:cNvPr id="(\d+)" name="Content"/.exec(next)?.[1]
  if (!spid) throw new Error('slide 1 has no Content placeholder')
  next = next.replace('</p:sld>', `${timing([0, 1, 2].map((k) => effect(1000 + 10 * k, 'entr', spid, paras(k))))}</p:sld>`)
  zip.file(part, next)
  const relsPart = 'ppt/slides/_rels/slide1.xml.rels'
  const rels = await zip.file(relsPart).async('string')
  zip.file(relsPart, rels.replace('</Relationships>', `<Relationship Id="rId90" Type="${REL}/hyperlink" Target="${LINK}" TargetMode="External"/></Relationships>`))
  const file = path.join(work, 'paragraph-builds.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** Rows [top, bottom] (slide points) of a colour inside BODY on a canvas, or null. */
const inkRows = (page, rgb, selector) => page.evaluate(([b, want, sel]) => {
  const c = document.querySelector(sel)
  const k = c.width / 960
  const [x0, y0, x1, y1] = b.map((v) => Math.round(v * k))
  const w = x1 - x0
  const d = c.getContext('2d').getImageData(x0, y0, w, y1 - y0).data
  let top = null
  let bottom = null
  for (let i = 0; i < d.length; i += 4) {
    if (Math.abs(d[i] - want[0]) < 40 && Math.abs(d[i + 1] - want[1]) < 40 && Math.abs(d[i + 2] - want[2]) < 40) {
      const row = Math.floor(i / 4 / w)
      top ??= row
      bottom = row
    }
  }
  return top == null ? null : [(y0 + top) / k, (y0 + bottom) / k]
}, [BODY, rgb, selector])

const samePlace = (a, b) => !!a && !!b && Math.abs(a[0] - b[0]) < 1.5 && Math.abs(a[1] - b[1]) < 1.5

async function endToEnd() {
  const file = await buildDeck()
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await openDeck(page, file)
  await page.waitForSelector('[aria-label="Slide 8"]')
  await settle(page)

  // The viewer shows every paragraph, with all words and the link in the text layer.
  const viewer = { red: await inkRows(page, RED, 'main canvas'), green: await inkRows(page, GREEN, 'main canvas'), link: await inkRows(page, HLINK, 'main canvas') }
  check('builds: the viewer shows every paragraph of a built text', !!viewer.red && !!viewer.green && !!viewer.link, JSON.stringify(viewer))
  await page.waitForSelector('[data-text-layer=slide] span')
  const words = await page.$$eval('[data-text-layer=slide] span', (ss) => ss.map((s) => s.textContent.trim()))
  check('builds: the viewer\'s text layer has every paragraph', ['Alpha', 'Bravo', 'Charlie'].every((w) => words.includes(w)), JSON.stringify(words))

  // The thumbnail too.
  const thumb = '[aria-label="Slide 1"] canvas'
  await settle(page, thumb)
  const inThumb = await Promise.all([RED, GREEN, HLINK].map((c) => countColour(page, BODY, c, 60, thumb)))
  check('builds: the thumbnail shows every paragraph', inThumb.every((n) => n > 0), JSON.stringify(inThumb))

  // Print: the page image shows every paragraph.
  await page.evaluate(() => { window.print = () => { window.__printed = true } })
  await openMenu(page)
  await menuItem(page, 'Print…').click()
  await page.waitForSelector('.print-pages img', { state: 'attached', timeout: 15000 })
  const printed = await page.evaluate(async ([b, colours]) => {
    const img = document.querySelector('.print-pages img')
    await img.decode()
    const c = document.createElement('canvas')
    c.width = img.naturalWidth
    c.height = img.naturalHeight
    const g = c.getContext('2d')
    g.drawImage(img, 0, 0)
    const k = c.width / 960
    const [x0, y0, x1, y1] = b.map((v) => Math.round(v * k))
    const d = g.getImageData(x0, y0, x1 - x0, y1 - y0).data
    return colours.map((want) => {
      let n = 0
      for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - want[0]) < 40 && Math.abs(d[i + 1] - want[1]) < 40 && Math.abs(d[i + 2] - want[2]) < 40) n++
      return n
    })
  }, [BODY, [RED, GREEN, HLINK]])
  check('builds: print shows every paragraph', printed.every((n) => n > 0), JSON.stringify(printed))
  await page.evaluate(() => window.dispatchEvent(new Event('afterprint')))
  await page.waitForSelector('.print-pages', { state: 'detached' })

  // Slideshow: one paragraph per click, each in the place the viewer shows it.
  await page.click('button:has-text("Present")')
  await page.waitForSelector(SHOW)
  await settle(page, SHOW)
  const state = async () => ({
    red: await inkRows(page, RED, SHOW),
    green: await inkRows(page, GREEN, SHOW),
    link: await inkRows(page, HLINK, SHOW),
    links: await page.locator('[data-text-layer=links] a').count(),
  })
  const advance = async () => {
    await page.keyboard.press('ArrowRight')
    await settle(page, SHOW)
    return state()
  }
  const s0 = await state()
  check('builds: the slideshow starts with no paragraph of the built text', !s0.red && !s0.green && !s0.link, JSON.stringify(s0))
  const s1 = await advance()
  check('builds: click 1 shows the first paragraph only', !!s1.red && !s1.green && !s1.link, JSON.stringify(s1))
  check('builds: the first paragraph is where the viewer shows it', samePlace(s1.red, viewer.red), `${s1.red} vs ${viewer.red}`)
  check('builds: no link of a hidden paragraph is clickable', s1.links === 0, `${s1.links} link(s)`)
  const s2 = await advance()
  check('builds: click 2 adds the second paragraph', !!s2.red && !!s2.green && !s2.link, JSON.stringify(s2))
  check('builds: the first paragraph does not move when the second appears', samePlace(s2.red, s1.red), `${s2.red} vs ${s1.red}`)
  check('builds: the second paragraph is where the viewer shows it', samePlace(s2.green, viewer.green), `${s2.green} vs ${viewer.green}`)
  check('builds: still no link before its paragraph appears', s2.links === 0, `${s2.links} link(s)`)
  const s3 = await advance()
  check('builds: click 3 adds the third paragraph and its link', !!s3.link && s3.links === 1, JSON.stringify(s3))
  check('builds: the third paragraph is where the viewer shows it', samePlace(s3.link, viewer.link), `${s3.link} vs ${viewer.link}`)
  await page.keyboard.press('ArrowRight')
  const moved = await page.waitForFunction(() => [...document.querySelectorAll('.fixed.inset-0.z-50 span')].some((s) => s.textContent.startsWith('2 /')), null, { timeout: 5000 })
    .then(() => true, () => false)
  check('builds: the click after the last paragraph goes to the next slide', moved)
  await page.keyboard.press('Escape')

  check('builds: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  await page.close()
}

export default async function builds() {
  try {
    const page = await browser.newPage()
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)
    await model(page)
    await drawing(page)
    check('builds: no console errors (model and drawing)', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('builds: model and drawing checks ran', false, String(err))
  }
  try {
    await endToEnd()
  } catch (err) {
    check('builds: slideshow checks ran', false, String(err))
  }
}
