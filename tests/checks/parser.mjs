// Parser and package reader: variants of the fixture deck that exercise
// src/renderer/parse-slide.js and src/renderer/unzip.js, checked on the main canvas
// (pixels), in the parsed model, or by the error the viewer shows.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import {
  browser, check, countColour, fixture, near, openDeck, origin, pixel, showSlide, watch, work,
} from '../harness.mjs'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram'

/** The fixture deck with some parts rewritten ({ part: (xml) => xml }) or added ({ part: string }). */
async function variant(name, edits, { compression = 'DEFLATE' } = {}) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  for (const [part, edit] of Object.entries(edits)) {
    if (typeof edit === 'string') {
      zip.file(part, edit)
      continue
    }
    const xml = await zip.file(part).async('string')
    const next = edit(xml)
    if (next === xml) throw new Error(`${name}: the edit of ${part} changed nothing`)
    zip.file(part, next)
  }
  const file = path.join(work, `${name}.pptx`)
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression }))
  return file
}

/** Rejects after `ms` (a hung page never answers). */
const within = (ms, promise, what) => Promise.race([
  promise,
  new Promise((_, reject) => setTimeout(() => reject(new Error(`${what}: no answer after ${ms / 1000} s`)), ms)),
])

/** One isolated scenario: a failure (or a hang) is recorded and the next scenario still runs. */
async function scenario(name, run) {
  try {
    await run()
  } catch (err) {
    check(name, false, String(err?.message ?? err))
  }
}

/** Opens a deck in a new page and waits for all 8 slides; throws if the viewer shows an error. */
async function openVariant(file, what) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  try {
    await within(60000, openDeck(page, file), what)
    if (await page.locator('[role=alert]').count()) throw new Error(`${what}: ${await page.locator('[role=alert]').first().innerText()}`)
    await page.waitForSelector('[aria-label="Slide 8"]')
    return { page, problems }
  } catch (err) {
    page.close({ runBeforeUnload: false }).catch(() => {})
    throw err
  }
}

/** Vertical extent [top, bottom] in slide points of the pixels of a colour inside a box, or null. */
function inkRows(page, box, rgb, tol = 40) {
  return page.evaluate(([b, want, t]) => {
    const c = document.querySelector('main canvas')
    const k = c.width / 960
    const [x0, y0, x1, y1] = b.map((v) => Math.round(v * k))
    const w = x1 - x0
    const d = c.getContext('2d').getImageData(x0, y0, w, y1 - y0).data
    let top = null
    let bottom = null
    for (let i = 0; i < d.length; i += 4) {
      if (Math.abs(d[i] - want[0]) < t && Math.abs(d[i + 1] - want[1]) < t && Math.abs(d[i + 2] - want[2]) < t) {
        const row = Math.floor(i / 4 / w)
        top ??= row
        bottom = row
      }
    }
    return top == null ? null : [(y0 + top) / k, (y0 + bottom) / k]
  }, [box, rgb, tol])
}

// ─── Freeform path points ─────────────────────────────────────────────────────

async function freeformPoints() {
  // Slide 7's freeform gets a cubicBezTo with one point instead of three.
  await scenario('freeform: a malformed cubicBezTo drops only that freeform', async () => {
    const file = await variant('bad-freeform', {
      'ppt/slides/slide7.xml': (xml) => xml.replace('<a:close/>', '<a:cubicBezTo><a:pt x="10" y="10"/></a:cubicBezTo><a:close/>'),
    })
    const { page, problems } = await openVariant(file, 'bad freeform')
    await within(20000, showSlide(page, 7), 'slide 7')
    const bg = await pixel(page, 20, 20)
    check('freeform: the slide with a malformed cubicBezTo is drawn, not a placeholder', !near(bg, [244, 244, 245], 3), `got ${bg}`)
    check('freeform: the rest of that slide draws (table header)', near(await pixel(page, 300, 320), [68, 114, 196]))
    check('freeform: the rest of that slide draws (SmartArt)', near(await pixel(page, 275, 130), [197, 90, 17]))
    check('freeform: the malformed freeform itself is not drawn', (await countColour(page, [580, 120, 716, 255], [0, 176, 240])) === 0)
    check('freeform: no slide was reported unreadable', !problems.some((p) => /could not be read/.test(p)), problems.slice(0, 2).join(' | '))
    await page.close()
  })
}

// ─── SmartArt: pictures and text boxes ────────────────────────────────────────

async function smartArt() {
  await scenario('SmartArt: pictures and text positions', async () => {
    // A picture shape whose r:embed is a relationship of the drawing part. The slide has an
    // rId1 too (its layout), so resolving it against the slide finds no picture.
    const picture =
      `<dsp:sp modelId="{00000009-0000-0000-0000-000000000000}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>` +
      `<dsp:spPr><a:xfrm><a:off x="4900000" y="0"/><a:ext cx="600000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
      `<a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dsp:spPr></dsp:sp>`
    // "Step A" gets black text and a text box below its shape (txXfrm), as SmartArt does
    // for labels beside pictures.
    const txXfrm = '<dsp:txXfrm><a:off x="0" y="1000000"/><a:ext cx="1800000" cy="400000"/></dsp:txXfrm>'
    const file = await variant('smartart', {
      'ppt/diagrams/drawing1.xml': (xml) => xml
        .replace('<a:srgbClr val="FFFFFF"/>', '<a:srgbClr val="000000"/>') // the first shape's label (Step A)
        .replace('<a:t>Step A</a:t></a:r></a:p></dsp:txBody>', `<a:t>Step A</a:t></a:r></a:p></dsp:txBody>${txXfrm}`)
        .replace('</dsp:spTree>', `${picture}</dsp:spTree>`),
      'ppt/diagrams/_rels/drawing1.xml.rels':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>',
    })
    const { page, problems } = await openVariant(file, 'SmartArt')
    await within(20000, showSlide(page, 7), 'slide 7')
    // The frame is at (72, 115.2) pt; the picture at +385.8 pt, 47.2 pt square, red top-left quadrant.
    const red = await pixel(page, 466, 124)
    check('SmartArt: a picture from the drawing\'s own relationships is drawn', near(red, [255, 0, 0], 30), `got ${red}`)
    // Step A's shape spans y 115-186 pt; its text box y 194-225 pt.
    const inBox = await countColour(page, [74, 117, 212, 185], [0, 0, 0], 60)
    const below = await countColour(page, [72, 190, 214, 230], [0, 0, 0], 60)
    check('SmartArt: text is drawn in its txXfrm box, below the shape', below > 40, `${below} text pixels below`)
    check('SmartArt: no text is left inside the shape', inBox === 0, `${inBox} text pixels inside`)
    check('SmartArt: the shape itself is still drawn', near(await pixel(page, 80, 125), [112, 48, 160], 20))
    check('SmartArt: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  })
}

// ─── Default text styles ──────────────────────────────────────────────────────

// A text box with no formatting of its own, in an empty area of slide 7 (x 662-914 pt, y 302-374 pt).
const plainTextBox =
  '<p:sp><p:nvSpPr><p:cNvPr id="60" name="Text box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="8407400" y="3835400"/><a:ext cx="3200400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
  '<p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>HHHH</a:t></a:r></a:p></p:txBody></p:sp>'
const TEXT_BOX = [662, 302, 914, 374]
const addTextBox = (xml) => xml.replace('</p:spTree>', `${plainTextBox}</p:spTree>`)
const defaultTextStyle = (sz, color) =>
  `<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr><a:lvl1pPr><a:defRPr sz="${sz}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:defRPr></a:lvl1pPr></p:defaultTextStyle>`

async function defaultTextStyles() {
  await scenario('default text: a text box uses the presentation\'s default size and colour', async () => {
    const file = await variant('default-text', {
      'ppt/presentation.xml': (xml) => xml.replace('</p:presentation>', `${defaultTextStyle(4000, 'FF00FF')}</p:presentation>`),
      // The fixture master's otherStyle sets 18 pt, which would win over the default: leave it empty.
      'ppt/slideMasters/slideMaster1.xml': (xml) => xml.replace(/<p:otherStyle>.*<\/p:otherStyle>/, '<p:otherStyle/>'),
      'ppt/slides/slide7.xml': addTextBox,
    })
    const { page, problems } = await openVariant(file, 'default text')
    await within(20000, showSlide(page, 7), 'slide 7')
    const rows = await inkRows(page, TEXT_BOX, [255, 0, 255])
    check('default text: the text box uses defaultTextStyle\'s colour', rows != null, 'no magenta text')
    // Capital H at 40 pt is about 28 pt tall; at the 18 pt fallback it would be about 13 pt.
    const height = rows ? rows[1] - rows[0] : 0
    check('default text: the text box uses defaultTextStyle\'s size', height > 22, `text is ${height.toFixed(1)} pt tall`)
    check('default text: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  })

  await scenario('default text: the master\'s otherStyle wins over defaultTextStyle', async () => {
    const file = await variant('other-style', {
      'ppt/presentation.xml': (xml) => xml.replace('</p:presentation>', `${defaultTextStyle(4000, 'FF00FF')}</p:presentation>`),
      'ppt/slideMasters/slideMaster1.xml': (xml) => xml.replace(/<p:otherStyle>.*<\/p:otherStyle>/,
        '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle>'),
      'ppt/slides/slide7.xml': addTextBox,
    })
    const { page } = await openVariant(file, 'other style')
    await within(20000, showSlide(page, 7), 'slide 7')
    const green = await inkRows(page, TEXT_BOX, [0, 176, 80])
    const height = green ? green[1] - green[0] : 0
    check('default text: otherStyle\'s colour is used', green != null && (await countColour(page, TEXT_BOX, [255, 0, 255], 40)) === 0)
    check('default text: otherStyle\'s size is used', height > 8 && height < 18, `text is ${height.toFixed(1)} pt tall`)
    // Placeholders keep their own master styles: the title is not magenta or green.
    check('default text: the title placeholder keeps titleStyle', (await countColour(page, [36, 20, 924, 100], [255, 0, 255], 40)) === 0)
    await page.close()
  })

  // A defPPr is a source's default for every level, below level-specific properties:
  // a layout's defPPr with buNone keeps the master bodyStyle's lvl1 bullet, while its
  // algn (which no lvl1pPr sets) still applies.
  await scenario('default text: a higher defPPr does not override a lower lvl1pPr', async () => {
    const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
    const text = (p) => zip.file(p).async('string')
    const layout = await text('ppt/slideLayouts/slideLayout1.xml')
    const at = layout.indexOf('name="Content"')
    const lst = layout.indexOf('<a:lstStyle/>', at)
    if (at < 0 || lst < 0) throw new Error('layout 1 has no Content placeholder with an empty lstStyle')
    const edited = `${layout.slice(0, lst)}<a:lstStyle><a:defPPr algn="ctr"><a:buNone/></a:defPPr></a:lstStyle>${layout.slice(lst + '<a:lstStyle/>'.length)}`
    const parts = {
      slide: await text('ppt/slides/slide1.xml'), layout: edited,
      master: await text('ppt/slideMasters/slideMaster1.xml'), theme: await text('ppt/theme/theme1.xml'),
    }
    const page = await browser.newPage()
    await page.goto(`${origin}/__blank.html`)
    const para = await page.evaluate(async ({ slide, layout, master, theme }) => {
      const { parseSlide } = await import('/__renderer/parse-slide.js')
      const { parseThemeChain } = await import('/__renderer/parse-theme.js')
      const model = parseSlide(slide, parseThemeChain(slide, layout, master, theme), new Map(), { width: 960, height: 540 }, new Map(), {
        layoutXml: layout, masterXml: master, slideNumber: 1,
      })
      const p = model.shapes.flatMap((s) => s.text?.paragraphs ?? []).find((q) => q.runs[0]?.text.startsWith('First bullet'))
      return p ? { bullet: p.bullet?.kind ?? null, align: p.align } : null
    }, parts)
    check('default text: the master\'s lvl1 bullet survives a layout defPPr with buNone', para?.bullet === 'char', JSON.stringify(para))
    check('default text: the layout defPPr still sets what no level sets (algn)', para?.align === 'ctr', JSON.stringify(para))
    await page.close()
  })
}

// ─── By-paragraph builds ──────────────────────────────────────────────────────

async function paragraphBuilds() {
  await scenario('builds: a by-paragraph build has no clicks that show nothing', async () => {
    // Shape 5 has three paragraphs, each appearing on its own click (<p:txEl>).
    const par = (k) =>
      `<p:par><p:cTn id="${10 + k}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${20 + k}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
      `<p:par><p:cTn id="${30 + k}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>` +
      `<p:set><p:cBhvr><p:cTn id="${40 + k}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="5"><p:txEl><p:pRg st="${k}" end="${k}"/></p:txEl></p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>` +
      '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
    // Then shape 6 appears on a fourth click.
    const shape6 = par(3).replace('spid="5"><p:txEl><p:pRg st="3" end="3"/></p:txEl></p:spTgt>', 'spid="6"/>')
    const timing =
      '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
      '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
      par(0) + par(1) + par(2) + shape6 +
      '</p:childTnLst></p:cTn><p:prevCondLst/><p:nextCondLst/></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>' +
      '<p:bldLst><p:bldP spid="5" grpId="0" build="p"/></p:bldLst></p:timing>'
    const box = (id, y) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="914400" y="${y}"/><a:ext cx="4572000" cy="1371600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>One</a:t></a:r></a:p><a:p><a:r><a:t>Two</a:t></a:r></a:p><a:p><a:r><a:t>Three</a:t></a:r></a:p></p:txBody></p:sp>'
    const slide =
      `<p:sld xmlns:a="${A}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
      `${box(5, 914400)}${box(6, 3200400)}</p:spTree></p:cSld>${timing}</p:sld>`

    const page = await browser.newPage()
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)
    const animation = await page.evaluate(async (xml) => {
      const { parseSlide } = await import('/__renderer/parse-slide.js')
      const { parseThemeChain } = await import('/__renderer/parse-theme.js')
      return parseSlide(xml, parseThemeChain(xml, null, null, null), new Map(), { width: 960, height: 540 }).animation
    }, slide)
    const steps = animation?.clickSteps ?? []
    check('builds: shapes 5 and 6 start hidden', JSON.stringify([...(animation?.initialHidden ?? [])].sort()) === '[5,6]', JSON.stringify(animation))
    check('builds: the paragraph clicks that show nothing are left out (2 clicks, not 4)', steps.length === 2, JSON.stringify(steps))
    check('builds: the first click shows shape 5, the next shape 6',
      JSON.stringify(steps.map((s) => s.map((e) => e.id))) === '[[5],[6]]', JSON.stringify(steps))
    check('builds: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  })
}

// ─── ZIP size limits ──────────────────────────────────────────────────────────

/** Opens a deck and returns the error the viewer shows (or null if it opened). */
async function openError(file, what) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  try {
    await within(90000, openDeck(page, file), what)
    const alert = page.locator('[role=alert]')
    return (await alert.count()) ? await alert.first().innerText() : null
  } finally {
    page.close({ runBeforeUnload: false }).catch(() => {})
  }
}

async function zipLimits() {
  // 100 MB of spaces in a slide: about 100 KB once compressed.
  await scenario('zip limits: a part that unpacks to 100 MB is refused', async () => {
    const file = await variant('zip-bomb', {
      'ppt/slides/slide1.xml': (xml) => `${xml}<!--${' '.repeat(100 * 1024 * 1024)}-->`,
    })
    const error = await openError(file, 'zip bomb')
    check('zip limits: a part that unpacks to 100 MB is refused with a clear error',
      /too large to open safely/.test(error ?? ''), error ?? 'the deck opened')
  })

  // 60,000 tiny parts.
  await scenario('zip limits: an archive with 60,000 parts is refused', async () => {
    const edits = {}
    for (let i = 0; i < 60000; i++) edits[`junk/${i}`] = ''
    const file = await variant('zip-parts', edits, { compression: 'STORE' })
    const error = await openError(file, 'many parts')
    check('zip limits: an archive with 60,000 parts is refused with a clear error',
      /too large to open safely/.test(error ?? ''), error ?? 'the deck opened')
  })

  // Within the limits: the fixture (with its 6 MB of pictures) still opens and draws them.
  await scenario('zip limits: the fixture still opens and draws its pictures', async () => {
    const { page, problems } = await openVariant(fixture, 'fixture')
    await within(20000, showSlide(page, 5), 'slide 5')
    // Slide 5's pictures are large and slow to decode, and the canvas keeps the previous
    // slide until they are ready, so settle() can return first: wait for the picture.
    let got = await pixel(page, 205, 187)
    for (let i = 0; i < 50 && !near(got, [220, 60, 60], 45); i++) {
      await page.waitForTimeout(200)
      got = await pixel(page, 205, 187)
    }
    check('zip limits: the fixture still opens and draws its pictures', near(got, [220, 60, 60], 45), `got ${got}`)
    check('zip limits: no console errors on the fixture', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  })

  // ZIP64: the end record says "see the ZIP64 record" (0xffff entries). With bytes in front
  // of the archive the record's offset is off by that much; such a file must still open.
  await scenario('zip limits: a ZIP64 deck with bytes in front of it opens', async () => {
    const file = zip64Fixture('zip64-prefixed', { prefix: 1000 })
    const { page } = await openVariant(file, 'ZIP64 with a prefix')
    check('zip limits: a ZIP64 deck with bytes in front of it opens', (await page.locator('aside button[aria-label^="Slide"]').count()) === 8)
    await page.close()
  })
  await scenario('zip limits: a ZIP64 record declaring 1,000,000 parts is refused', async () => {
    const error = await openError(zip64Fixture('zip64-many', { entries: 1000000 }), 'ZIP64 many parts')
    check('zip limits: a ZIP64 record declaring 1,000,000 parts is refused with a clear error',
      /too large to open safely/.test(error ?? ''), error ?? 'the deck opened')
  })
}

/**
 * The fixture rewritten as ZIP64: a ZIP64 end record and locator, and an end record whose
 * counts and offsets say "see ZIP64". `prefix` bytes are put in front of the archive
 * (offsets stay relative to the archive, as in a self-extracting file); `entries`
 * overrides the count the ZIP64 record declares.
 */
function zip64Fixture(name, { prefix = 0, entries } = {}) {
  const zip = fs.readFileSync(fixture)
  const eocd = zip.length - 22
  if (zip.readUInt32LE(eocd) !== 0x06054b50) throw new Error('fixture: no end record at the end')
  const count = zip.readUInt16LE(eocd + 10)
  const cdSize = zip.readUInt32LE(eocd + 12)
  const cdOffset = zip.readUInt32LE(eocd + 16)
  const z64 = Buffer.alloc(56)
  z64.writeUInt32LE(0x06064b50, 0)
  z64.writeBigUInt64LE(44n, 4) // size of the rest of the record
  z64.writeUInt16LE(45, 12) // version made by
  z64.writeUInt16LE(45, 14) // version needed
  z64.writeBigUInt64LE(BigInt(entries ?? count), 24) // entries on this disk
  z64.writeBigUInt64LE(BigInt(entries ?? count), 32) // entries in total
  z64.writeBigUInt64LE(BigInt(cdSize), 40)
  z64.writeBigUInt64LE(BigInt(cdOffset), 48)
  const locator = Buffer.alloc(20)
  locator.writeUInt32LE(0x07064b50, 0)
  locator.writeBigUInt64LE(BigInt(eocd), 8) // where the ZIP64 record starts, within the archive
  locator.writeUInt32LE(1, 16) // number of disks
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(0xffff, 8)
  end.writeUInt16LE(0xffff, 10)
  end.writeUInt32LE(0xffffffff, 12)
  end.writeUInt32LE(0xffffffff, 16)
  const file = path.join(work, `${name}.pptx`)
  fs.writeFileSync(file, Buffer.concat([Buffer.alloc(prefix, 0x20), zip.subarray(0, eocd), z64, locator, end]))
  return file
}

export default async function parser() {
  await freeformPoints()
  await smartArt()
  await defaultTextStyles()
  await paragraphBuilds()
  await zipLimits()
}
