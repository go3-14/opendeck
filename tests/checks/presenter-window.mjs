// Presenter window (O): the speaker view in a second window, kept in step with the slideshow.
// Covers moving from either window (with builds), notes staying out of the slideshow window,
// the timer, hidden slides, links, keys and the wheel in both windows, and the window going
// away when it is closed or reloaded, the show ends, the page reloads or another file opens.
// A real second screen cannot be tested here.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { SHOW, browser, check, fixture, near, openDeck, pdfFixture, pixel, settle, watch, work } from '../harness.mjs'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const URL_ = 'https://example.com/presenter-window'
const SPEAKER = '[data-speaker-window]'
const CURRENT = 'canvas[aria-label^="Current: slide"]'
const NOTES = '[data-speaker-notes]'
const LINKS = '[data-text-layer=links] a'
const RED_PLACE = [162, 234] // where slide 6's first build (a red square) appears
const NOTE = 'First note line'

/** The fixture deck with a link on slide 2, slide 4 hidden and long speaker notes on slide 6. */
async function presenterDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const slide = 'ppt/slides/slide2.xml'
  const xml = await zip.file(slide).async('string')
  const title = '<a:rPr lang="en-US"></a:rPr><a:t>Groups, styles, connectors</a:t>'
  if (!xml.includes(title)) throw new Error('slide 2 title not found')
  zip.file(slide, xml.replace(title, `<a:rPr lang="en-US"><a:hlinkClick r:id="rId90"/></a:rPr><a:t>Groups, styles, connectors</a:t>`))
  const rels = 'ppt/slides/_rels/slide2.xml.rels'
  zip.file(rels, (await zip.file(rels).async('string')).replace('</Relationships>',
    `<Relationship Id="rId90" Type="${REL}/hyperlink" Target="${URL_}" TargetMode="External"/></Relationships>`))

  const hidden = 'ppt/slides/slide4.xml'
  const hxml = await zip.file(hidden).async('string')
  if (!hxml.includes('<p:sld ')) throw new Error('slide 4 has no <p:sld> root')
  zip.file(hidden, hxml.replace('<p:sld ', '<p:sld show="0" '))

  const notes = 'ppt/notesSlides/notesSlide1.xml'
  const nxml = await zip.file(notes).async('string')
  if (!nxml.includes('Second note line')) throw new Error('slide 6 notes not found')
  const long = Array.from({ length: 80 }, (_, i) => `Long note sentence number ${i + 1}.`).join(' ')
  zip.file(notes, nxml.replace('Second note line', `Second note line. ${long}`))

  const file = path.join(work, 'presenter-window.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** A new context whose example.com tabs are stubbed, with the deck open and slide `n` chosen. */
async function open(file, n) {
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  await context.route('https://example.com/**', (route) => route.fulfill({ contentType: 'text/html', body: '<title>stub</title>ok' }))
  const page = await context.newPage()
  const problems = watch(page)
  await openDeck(page, file)
  await page.waitForSelector('aside button[aria-label^="Slide 8"]')
  await page.click(`aside button[aria-label^="Slide ${n}"]`)
  return { context, page, problems }
}

async function present(page) {
  await page.click('button:has-text("Present")')
  await page.waitForSelector(SHOW)
  await settle(page, SHOW)
}

/** Opens the presenter window by `action` (a key press by default); returns its page. */
async function openWindow(page, problems, action = () => page.keyboard.press('o')) {
  const [popup] = await Promise.all([page.waitForEvent('popup', { timeout: 5000 }), action()])
  const own = watch(popup)
  popup.on('close', () => problems.push(...own))
  await popup.waitForSelector(SPEAKER, { timeout: 5000 })
  await settle(popup, CURRENT)
  return popup
}

/** Resolves true once the page is closed, false if it is still open after `ms`. */
const closes = (p, ms = 3000) => p.isClosed() ? Promise.resolve(true) : p.waitForEvent('close', { timeout: ms }).then(() => true, () => false)

/** The slide the slideshow window shows ("6", "2 (hidden)"). */
const shown = (page) => page.locator(SHOW).getAttribute('aria-label').then((l) => l?.replace(/^Slide /, ''))
/** The slide and build step the speaker window shows ("6:1"). */
const speakerAt = (popup) => popup.locator(CURRENT).evaluate((c) => `${c.getAttribute('aria-label').replace(/^Current: slide /, '')}:${c.dataset.step}`)
/** Whether the slideshow window shows the notes anywhere. */
const audienceHasNotes = async (page) => (await page.locator('body').innerText()).includes(NOTE) || (await page.locator('aside[aria-label="Speaker view"]').count()) > 0

const redIn = async (p, sel) => near(await pixel(p, ...RED_PLACE, sel), [255, 0, 0], 20)
const blankIn = async (p, sel) => near(await pixel(p, ...RED_PLACE, sel), [255, 255, 255], 6)
const both = async (page, popup) => { await settle(page, SHOW); await settle(popup, CURRENT) }

/** The elapsed time the speaker window shows, in seconds. */
async function timerSeconds(popup) {
  const t = await popup.locator('[aria-label="Elapsed time"]').innerText()
  return t.split(':').map(Number).reduce((a, v) => a * 60 + v, 0)
}

export default async function presenterWindow() {
  let file
  try {
    file = await presenterDeck()
  } catch (err) {
    check('presenter window: fixture built', false, String(err))
    return
  }
  await sync(file)
  await lifecycle(file)
}

// Two windows in step: builds, keys, clicks, buttons and the wheel from either one.
async function sync(file) {
  let context
  try {
    const opened = await open(file, 6)
    context = opened.context
    const { page, problems } = opened
    await present(page)
    await page.keyboard.press('s') // speaker view beside the slide, before the window opens
    await page.waitForSelector('aside[aria-label="Speaker view"]')

    const popup = await openWindow(page, problems)
    check('presenter window: O opens a second window with the speaker view', true)
    const bg = await popup.locator(SPEAKER).evaluate((el) => getComputedStyle(el).backgroundColor)
    check('presenter window: the speaker window has the viewer\'s styles from the start', bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent', bg)
    check('presenter window: the slideshow keeps running when the window opens', (await page.locator(SHOW).count()) === 1)
    check('presenter window: the speaker window shows the notes', (await popup.locator(NOTES).innerText()).includes(NOTE))
    check('presenter window: the slideshow window no longer shows the notes', !(await audienceHasNotes(page)))
    check('presenter window: the speaker window shows the current slide and build', (await speakerAt(popup)) === '6:0')
    check('presenter window: both windows start with the builds hidden', (await blankIn(page, SHOW)) && (await blankIn(popup, CURRENT)))

    await popup.keyboard.press('ArrowRight')
    await both(page, popup)
    check('presenter window: → in the speaker window plays the next build in both windows',
      (await redIn(page, SHOW)) && (await redIn(popup, CURRENT)) && (await speakerAt(popup)) === '6:1')

    await page.keyboard.press('ArrowRight')
    await both(page, popup)
    check('presenter window: → in the slideshow window plays the next build in both windows',
      (await blankIn(page, SHOW)) && (await blankIn(popup, CURRENT)) && (await speakerAt(popup)) === '6:2')

    await popup.click('button:has-text("Previous")')
    await both(page, popup)
    check('presenter window: Previous in the speaker window goes back one build in both',
      (await redIn(page, SHOW)) && (await speakerAt(popup)) === '6:1')

    await popup.click(CURRENT)
    await both(page, popup)
    check('presenter window: a click on the speaker window\'s slide moves on exactly one build', (await speakerAt(popup)) === '6:2' && (await blankIn(page, SHOW)))

    await popup.click('button:has-text("Next")')
    await both(page, popup)
    check('presenter window: Next in the speaker window moves on exactly one build', (await speakerAt(popup)) === '6:3')

    // Long notes scroll under the wheel; over the slide the wheel changes slide.
    const notes = popup.locator(NOTES)
    const nb = await notes.boundingBox()
    await popup.mouse.move(nb.x + nb.width / 2, nb.y + nb.height / 2)
    await popup.mouse.wheel(0, 300)
    await popup.waitForTimeout(400)
    check('presenter window: the wheel over long notes scrolls them', (await notes.evaluate((el) => el.scrollTop)) > 0)
    check('presenter window: … and does not change slide', (await speakerAt(popup)) === '6:3' && (await shown(page)) === '6')
    await popup.keyboard.press('ArrowLeft')
    await both(page, popup)
    const cb = await popup.locator(CURRENT).boundingBox()
    await popup.mouse.move(cb.x + cb.width / 2, cb.y + cb.height / 2)
    await popup.mouse.wheel(0, 120)
    await both(page, popup)
    check('presenter window: the wheel over the speaker window\'s slide moves on in both', (await speakerAt(popup)) === '6:3')
    await page.waitForTimeout(450)
    await page.mouse.move(700, 450)
    await page.mouse.wheel(0, -120)
    await both(page, popup)
    check('presenter window: the wheel in the slideshow window moves the speaker window too', (await speakerAt(popup)) === '6:2')

    // The timer counts on while the speaker window is resized and moved.
    await page.waitForTimeout(2200)
    const wBefore = (await popup.locator(CURRENT).boundingBox()).width
    await popup.setViewportSize({ width: 820, height: 560 })
    await popup.evaluate(() => window.moveTo(40, 40))
    await popup.waitForTimeout(300)
    const wAfter = (await popup.locator(CURRENT).boundingBox()).width
    check('presenter window: the speaker window fits its slide to a new window size', wAfter < wBefore, `${wBefore} → ${wAfter}`)
    const t1 = await timerSeconds(popup)
    check('presenter window: the timer is not reset by resizing the speaker window', t1 >= 2, `${t1} s`)
    await popup.waitForTimeout(1300)
    const t2 = await timerSeconds(popup)
    check('presenter window: the timer keeps running after the resize', t2 > t1, `${t1} → ${t2} s`)

    // Hidden slide 4 is skipped, and the preview says so.
    await popup.keyboard.type('3')
    await popup.keyboard.press('Enter')
    await both(page, popup)
    check('presenter window: a slide number typed in the speaker window opens it in both', (await shown(page)) === '3' && (await speakerAt(popup)).startsWith('3:'))
    const nextLabel = await popup.locator('canvas[aria-label^="Next: slide"]').getAttribute('aria-label')
    check('presenter window: the next-slide preview skips hidden slide 4', nextLabel === 'Next: slide 5', nextLabel)
    await popup.keyboard.press('ArrowRight')
    await both(page, popup)
    check('presenter window: → skips hidden slide 4 in both windows', (await shown(page)) === '5' && (await speakerAt(popup)).startsWith('5:'))

    // S, ? and B pressed in the speaker window.
    await popup.keyboard.press('s')
    await page.waitForTimeout(200)
    check('presenter window: S does not bring the notes back to the slideshow window', !(await audienceHasNotes(page)))
    await popup.keyboard.press('?')
    await popup.waitForSelector('[aria-label="Keyboard shortcuts"]')
    check('presenter window: ? shows the help in the speaker window, not the slideshow window', (await page.locator('[aria-label="Keyboard shortcuts"]').count()) === 0)
    await popup.keyboard.press('?')
    await popup.keyboard.press('b')
    await page.waitForSelector('.absolute.inset-0.z-20.bg-black')
    check('presenter window: B in the speaker window blanks the slideshow window and says so',
      (await popup.locator('[role=status]', { hasText: 'black screen' }).count()) === 1)
    await popup.keyboard.press('b')
    await page.waitForSelector('.absolute.inset-0.z-20.bg-black', { state: 'detached' })

    // A link on the slide in the speaker window opens, and the show goes on.
    await popup.keyboard.type('2')
    await popup.keyboard.press('Enter')
    await both(page, popup)
    await popup.waitForSelector(LINKS, { timeout: 5000 })
    const [tab] = await Promise.all([context.waitForEvent('page', { timeout: 5000 }), popup.click(LINKS)])
    await tab.waitForLoadState().catch(() => undefined)
    check('presenter window: a link on the speaker window\'s slide opens', tab.url() === new URL(URL_).href, tab.url())
    await tab.close()
    await page.waitForTimeout(300)
    check('presenter window: opening a link leaves both windows on the slide',
      (await shown(page)) === '2' && !popup.isClosed() && (await speakerAt(popup)).startsWith('2:'))

    // The user closes the speaker window: the slideshow goes on, without the notes, and is
    // moved once per key (no listeners left behind in it).
    await popup.close()
    await page.waitForTimeout(700)
    check('presenter window: closing the speaker window leaves the slideshow running', (await page.locator(SHOW).count()) === 1)
    check('presenter window: … without bringing the notes back', !(await audienceHasNotes(page)))
    await page.keyboard.press('ArrowRight')
    await page.waitForTimeout(200)
    check('presenter window: … and keys still move it one slide at a time', (await shown(page)) === '3', await shown(page))

    // Opened again, then the show ended from the speaker window: both close.
    const again = await openWindow(page, problems)
    check('presenter window: it can be opened again after being closed', (await speakerAt(again)).startsWith('3:'))
    await page.keyboard.press('ArrowLeft')
    await settle(again, CURRENT)
    check('presenter window: the reopened window follows the slideshow', (await speakerAt(again)).startsWith('2:'))
    // The window can be gone before the key is released, which the press reports as an error.
    await again.keyboard.press('Escape').catch((err) => { if (!/has been closed/.test(String(err))) throw err })
    check('presenter window: Esc in the speaker window ends the show and closes the window', await closes(again))
    await page.waitForSelector(SHOW, { state: 'detached', timeout: 3000 })
      .then(() => check('presenter window: … and the slideshow window leaves the show', true))
      .catch(() => check('presenter window: … and the slideshow window leaves the show', false))

    check('presenter window: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  } catch (err) {
    check('presenter window checks ran', false, String(err))
  } finally {
    await context?.close()
  }
}

// The window goes away with the show, the page or the document; a blocked pop-up is reported.
async function lifecycle(file) {
  let context
  try {
    const opened = await open(file, 1)
    context = opened.context
    const { page, problems } = opened

    // Opened from the button in the speaker view; the show ended from the slideshow window.
    await present(page)
    await page.keyboard.press('s')
    const viaButton = await openWindow(page, problems, () => page.click('button:has-text("Open presenter window")'))
    check('presenter window: the speaker view\'s button opens the window', !viaButton.isClosed())
    await page.keyboard.press('Escape')
    check('presenter window: ending the show in the slideshow window closes the speaker window', await closes(viaButton))

    // The speaker window reloaded: it would be left empty, so it closes; the show goes on.
    await present(page)
    const reloaded = await openWindow(page, problems)
    await reloaded.evaluate(() => location.reload()).catch(() => undefined)
    check('presenter window: reloading the speaker window closes it', await closes(reloaded))
    check('presenter window: … and the slideshow goes on', (await page.locator(SHOW).count()) === 1)

    // Another file opened while presenting replaces the document: the window closes.
    const replaced = await openWindow(page, problems)
    await page.setInputFiles('input[type=file]', pdfFixture)
    check('presenter window: opening another file closes the speaker window', await closes(replaced))
    await page.waitForSelector('[aria-label="Slide 1"]', { timeout: 30000 })

    // The slideshow page reloaded: the window closes with it.
    await openDeck(page, file)
    await page.waitForSelector('aside button[aria-label^="Slide 8"]')
    await present(page)
    const orphan = await openWindow(page, problems)
    await page.reload()
    check('presenter window: reloading the slideshow page closes the speaker window', await closes(orphan))

    // A blocked pop-up is reported, and the show goes on.
    await openDeck(page, file)
    await page.waitForSelector('aside button[aria-label^="Slide 8"]')
    await present(page)
    await page.evaluate(() => { window.open = () => null })
    await page.keyboard.press('o')
    const notice = page.locator('[role=status]', { hasText: 'blocked the presenter window' })
    check('presenter window: a blocked pop-up is reported', await notice.waitFor({ timeout: 2000 }).then(() => true, () => false))
    await page.keyboard.press('ArrowRight')
    await page.waitForTimeout(200)
    check('presenter window: … and the slideshow goes on without it', (await shown(page)) === '2')
    await page.keyboard.press('Escape')

    check('presenter window (closing): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
  } catch (err) {
    check('presenter window (closing) checks ran', false, String(err))
  } finally {
    await context?.close()
  }
}
