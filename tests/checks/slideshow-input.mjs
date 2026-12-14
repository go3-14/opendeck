// Slideshow input: the wheel over the speaker notes, the slide grid by keyboard, links in
// real full screen, and the link layer of a slide that is still being drawn.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { SHOW, browser, check, fixture, openDeck, settle, watch, work } from '../harness.mjs'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const URL_ = 'https://example.com/slideshow-input'
const SPEAKER = 'aside[aria-label="Speaker view"]'
const GRID = '[aria-label="All slides"]'
const LINKS = '[data-text-layer=links] a'

/** The fixture deck with slide 2's title as a link and long speaker notes on slide 6. */
async function inputDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const slide = 'ppt/slides/slide2.xml'
  const xml = await zip.file(slide).async('string')
  const title = '<a:rPr lang="en-US"></a:rPr><a:t>Groups, styles, connectors</a:t>'
  if (!xml.includes(title)) throw new Error('slide 2 title not found')
  zip.file(slide, xml.replace(title, `<a:rPr lang="en-US"><a:hlinkClick r:id="rId90"/></a:rPr><a:t>Groups, styles, connectors</a:t>`))
  const rels = 'ppt/slides/_rels/slide2.xml.rels'
  zip.file(rels, (await zip.file(rels).async('string')).replace('</Relationships>',
    `<Relationship Id="rId90" Type="${REL}/hyperlink" Target="${URL_}" TargetMode="External"/></Relationships>`))

  const notes = 'ppt/notesSlides/notesSlide1.xml'
  const nxml = await zip.file(notes).async('string')
  if (!nxml.includes('Second note line')) throw new Error('slide 6 notes not found')
  const long = Array.from({ length: 80 }, (_, i) => `Long note sentence number ${i + 1}.`).join(' ')
  zip.file(notes, nxml.replace('Second note line', `Second note line. ${long}`))

  const file = path.join(work, 'slideshow-input.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** A new context whose example.com tabs are stubbed, with the deck open on slide `n`. */
async function open(file, n, init) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  await context.route('https://example.com/**', (route) => route.fulfill({ contentType: 'text/html', body: '<title>stub</title>ok' }))
  if (init) await context.addInitScript(init)
  const page = await context.newPage()
  const problems = watch(page)
  await openDeck(page, file)
  await page.waitForSelector('[aria-label="Slide 8"]')
  await page.click(`aside button[aria-label="Slide ${n}"]`)
  return { context, page, problems }
}

/** The number of the slide the slideshow shows, from its label. */
const shown = (page) => page.locator(SHOW).getAttribute('aria-label').then((l) => l?.replace(/^Slide /, ''))

async function present(page) {
  await page.click('button:has-text("Present")')
  await page.waitForSelector(SHOW)
  await settle(page, SHOW)
}

export default async function slideshowInput() {
  let file
  try {
    file = await inputDeck()
  } catch (err) {
    check('slideshow input: fixture built', false, String(err))
    return
  }
  await notesWheel(file)
  await gridKeyboard(file)
  await linkInFullscreen(file)
  await staleLinks(file)
}

// The wheel over the speaker notes scrolls them; elsewhere it still changes slide.
async function notesWheel(file) {
  try {
    const { context, page, problems } = await open(file, 6)
    await settle(page)
    await present(page)
    await page.keyboard.press('s')
    const notes = `${SPEAKER} .overflow-auto`
    await page.waitForSelector(notes)
    const box = await page.locator(notes).boundingBox()
    const scrollable = await page.$eval(notes, (el) => el.scrollHeight > el.clientHeight + 20)
    check('slideshow input: the long notes overflow their panel', scrollable)
    const drawn = () => page.evaluate(() => document.querySelector('.fixed.inset-0.z-50 canvas[aria-label^="Slide"]')?.toDataURL())
    const before = await drawn()
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
    await page.mouse.wheel(0, 200)
    await page.waitForTimeout(400)
    const top = await page.$eval(notes, (el) => el.scrollTop)
    check('slideshow input: the wheel over the notes scrolls them', top > 0, `scrollTop ${top}`)
    const counter = await page.locator(SPEAKER).innerText()
    check('slideshow input: the wheel over the notes does not change slide or build',
      counter.includes('Slide 6 of 8') && (await shown(page)) === '6' && (await drawn()) === before, counter.split('\n')[0])
    // Over the slide itself the wheel still plays the next build.
    const stage = await page.locator(SHOW).boundingBox()
    await page.mouse.move(stage.x + stage.width / 2, stage.y + stage.height / 2)
    await page.mouse.wheel(0, 120)
    await settle(page, SHOW)
    check('slideshow input: the wheel over the slide still plays the next build', (await drawn()) !== before)

    // Notes that fit their panel cannot scroll, so the wheel over them still changes slide.
    await page.keyboard.press('Home')
    await page.waitForFunction(() => document.querySelector('aside[aria-label="Speaker view"]')?.textContent.includes('Slide 1 of 8'))
    const short = await page.$eval(notes, (el) => el.scrollHeight <= el.clientHeight)
    const shortBox = await page.locator(notes).boundingBox()
    await page.waitForTimeout(450)
    await page.mouse.move(shortBox.x + shortBox.width / 2, shortBox.y + shortBox.height / 2)
    await page.mouse.wheel(0, 120)
    await page.waitForTimeout(300)
    const moved = await shown(page)
    check('slideshow input: the wheel over notes that fit still changes slide', short && moved !== '1', `short ${short}, slide ${moved}`)
    await page.keyboard.press('Escape')
    check('slideshow input (notes wheel): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await context.close()
  } catch (err) {
    check('slideshow input (notes wheel) checks ran', false, String(err))
  }
}

// Enter or Space on a focused grid thumbnail opens that slide.
async function gridKeyboard(file) {
  try {
    const { context, page, problems } = await open(file, 1)
    await settle(page)
    await present(page)

    await page.keyboard.press('g')
    await page.waitForSelector(GRID)
    const focused = await page.evaluate(() => document.activeElement?.getAttribute('aria-label'))
    check('slideshow input: opening the grid focuses the current slide', focused === 'Go to slide 1', String(focused))

    await page.locator(`${GRID} button[aria-label="Go to slide 4"]`).focus()
    await page.keyboard.press('Enter')
    await page.waitForTimeout(200)
    const byEnter = await shown(page)
    const gridGone = !(await page.$(GRID))
    check('slideshow input: Enter on a focused grid thumbnail opens that slide', byEnter === '4' && gridGone, `slide ${byEnter}, grid ${gridGone ? 'closed' : 'open'}`)

    await page.keyboard.press('g')
    await page.waitForSelector(GRID)
    await page.locator(`${GRID} button[aria-label="Go to slide 7"]`).focus()
    await page.keyboard.press(' ')
    await page.waitForTimeout(200)
    const bySpace = await shown(page)
    check('slideshow input: Space on a focused grid thumbnail opens that slide', bySpace === '7' && !(await page.$(GRID)), `slide ${bySpace}`)

    // Typing a number and Enter still jumps while the grid is open.
    await page.keyboard.press('g')
    await page.waitForSelector(GRID)
    await page.keyboard.type('3')
    await page.keyboard.press('Enter')
    await page.waitForTimeout(200)
    check('slideshow input: a typed number still wins over the focused thumbnail', (await shown(page)) === '3', await shown(page))
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    check('slideshow input (grid): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await context.close()
  } catch (err) {
    check('slideshow input (grid) checks ran', false, String(err))
  }
}

// In real full screen, a click on a link opens it. The browser leaves full screen when the
// new tab comes up; the slideshow must stay open (as a window-sized overlay) rather than end.
async function linkInFullscreen(file) {
  try {
    const { context, page, problems } = await open(file, 2)
    await settle(page)
    await present(page)
    const full = await page.evaluate(() => !!document.fullscreenElement)
    check('slideshow input: the slideshow is in real full screen', full)

    const opened = context.waitForEvent('page', { timeout: 10000 })
    await page.click(LINKS)
    const tab = await opened
    const url = tab.url()
    const browserLeft = await page.evaluate(() => !document.fullscreenElement)
    console.log(`      (this browser ${browserLeft ? 'left' : 'kept'} full screen when the link opened)`)
    // Whether or not this browser drops full screen for the new tab, make it happen, as
    // Chrome does on the desktop when the new tab is brought to the front.
    await page.evaluate(() => (document.fullscreenElement ? document.exitFullscreen() : undefined))
    await page.waitForTimeout(300)
    check('slideshow input: a link clicked in full screen opens', url === new URL(URL_).href, url)
    const still = await page.$(SHOW)
    check('slideshow input: leaving full screen for a link does not end the slideshow', !!still && (await shown(page)) === '2')
    await tab.close()

    // Back on the slideshow: a click re-enters full screen, and Esc still ends the show.
    if (still) {
      await page.mouse.click(30, 450)
      await page.waitForTimeout(300)
      check('slideshow input: a click afterwards returns to full screen', await page.evaluate(() => !!document.fullscreenElement))
      await page.evaluate(() => document.exitFullscreen())
      await page.waitForSelector(SHOW, { state: 'detached', timeout: 3000 })
        .then(() => check('slideshow input: leaving full screen otherwise still ends the slideshow', true))
        .catch(() => check('slideshow input: leaving full screen otherwise still ends the slideshow', false))
    }
    check('slideshow input (full screen links): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await context.close()
  } catch (err) {
    check('slideshow input (full screen links) checks ran', false, String(err))
  }
}

// Pictures decode only once released, so slide 3 (which has one) stays pending while slide 2
// (with a link) is still on the canvas. The link must not be clickable after leaving slide 2.
const holdPictures = () => {
  const real = window.createImageBitmap
  let release
  const gate = new Promise((r) => { release = r })
  window.__releasePictures = () => release()
  window.createImageBitmap = (...args) => gate.then(() => real.apply(window, args))
}

async function staleLinks(file) {
  try {
    const { context, page, problems } = await open(file, 2, holdPictures)
    await settle(page)
    await page.waitForSelector('[data-text-layer=slide] a')

    // Viewer: slide 3 cannot be drawn yet.
    await page.click('aside button[aria-label="Slide 3"]')
    await page.waitForTimeout(300)
    const viewerLinks = await page.$$eval('[data-text-layer=slide] a', (as) => as.map((a) => a.getAttribute('href')))
    check('slideshow input: the viewer drops slide 2\'s links while slide 3 is drawn', viewerLinks.length === 0, JSON.stringify(viewerLinks))

    // Slideshow: from slide 2 to slide 3.
    await page.click('aside button[aria-label="Slide 2"]')
    await settle(page)
    await present(page)
    check('slideshow input: slide 2 has its link in the slideshow', (await page.$$(LINKS)).length === 1)
    await page.keyboard.press('ArrowRight')
    await page.waitForFunction(() => document.querySelector('.fixed.inset-0.z-50 canvas[aria-label^="Slide"]')?.getAttribute('aria-label') === 'Slide 3')
    await page.waitForTimeout(300)
    const stale = await page.$$eval(LINKS, (as) => as.map((a) => a.getAttribute('href')))
    check('slideshow input: slide 2\'s link cannot be clicked once on slide 3', stale.length === 0, JSON.stringify(stale))

    await page.evaluate(() => window.__releasePictures())
    await settle(page, SHOW)
    await page.keyboard.press('ArrowLeft')
    await page.waitForSelector(LINKS, { timeout: 5000 })
      .then(() => check('slideshow input: going back to slide 2 brings its link back', true))
      .catch(() => check('slideshow input: going back to slide 2 brings its link back', false))
    await page.keyboard.press('Escape')
    check('slideshow input (stale links): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await context.close()
  } catch (err) {
    check('slideshow input (stale links) checks ran', false, String(err))
  }
}
