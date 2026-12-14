// Slideshow: animation builds, speaker view, the mouse wheel, dark mode, render failures and hidden slides.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { SHOW, base, browser, check, fixture, near, openFixture, pixel, settle, showSlide, watch, work } from '../harness.mjs'

export default async function slideshow() {
  try {
    const { page, problems } = await openFixture()

    // Builds, then speaker notes
    await showSlide(page, 6)
    await page.click('button:has-text("Present")')
    await page.waitForSelector(SHOW)
    await settle(page, SHOW)
    const redPlace = [162, 234]
    const isBlank = async () => near(await pixel(page, ...redPlace, SHOW), [255, 255, 255], 6)
    check('slideshow starts with animated shapes hidden', await isBlank())
    await page.keyboard.press('ArrowRight')
    await settle(page, SHOW)
    check('first click reveals the red square', near(await pixel(page, ...redPlace, SHOW), [255, 0, 0], 20))
    await page.keyboard.press('ArrowRight')
    await settle(page, SHOW)
    check('second click hides it again (exit effect)', await isBlank())
    await page.keyboard.press('s')
    await page.waitForSelector('aside[aria-label="Speaker view"]')
    check('speaker view shows notes', (await page.locator('aside[aria-label="Speaker view"]').innerText()).includes('First note line'))

    // The timer counts from the start of the slideshow, so hiding and showing it does not reset it.
    await page.waitForTimeout(2000)
    await page.keyboard.press('s')
    await page.waitForSelector('aside[aria-label="Speaker view"]', { state: 'detached' })
    await page.keyboard.press('s')
    const timer = await page.locator('aside[aria-label="Speaker view"] .tabular-nums').innerText()
    const [mins, secs] = timer.split(':').slice(-2).map(Number)
    check('speaker view timer keeps running when toggled', mins * 60 + secs >= 2, `timer shows ${timer}`)
    await page.keyboard.press('Escape')

    // Mouse wheel: down = next build, up = previous
    await showSlide(page, 6)
    await page.click('button:has-text("Present")')
    await page.waitForSelector(SHOW)
    await settle(page, SHOW)
    await page.mouse.move(700, 400)
    await page.mouse.wheel(0, 120)
    await settle(page, SHOW)
    check('slideshow: wheel down plays the next build', near(await pixel(page, ...redPlace, SHOW), [255, 0, 0], 20))
    await page.waitForTimeout(450)
    await page.mouse.wheel(0, -120)
    await settle(page, SHOW)
    check('slideshow: wheel up goes back a build', await isBlank())
    await page.keyboard.press('Escape')

    check('slideshow: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slideshow checks ran', false, String(err))
  }

  await darkSlideshow()
  await renderFailure()
  await hiddenSlides()
  await allSlidesHidden()
}

// A slide that fails to draw shows an error placeholder, not the previous slide.
async function renderFailure() {
  try {
    const { page, problems } = await openFixture()
    await showSlide(page, 1)
    await page.click('button:has-text("Present")')
    await page.waitForSelector(SHOW)
    await settle(page, SHOW)
    const corner = [20, 20]
    const before = await pixel(page, ...corner, SHOW)

    // Make every new slide drawing fail (renderSlide scales its off-screen canvas first).
    await page.evaluate(() => {
      const scale = CanvasRenderingContext2D.prototype.scale
      window.__realScale = scale
      CanvasRenderingContext2D.prototype.scale = function () { throw new Error('test: drawing broken') }
    })
    await page.keyboard.press('ArrowRight')
    await page.waitForSelector(`${SHOW}[data-render-error]`, { timeout: 5000 }).catch(() => undefined)
    const failed = await page.$(`${SHOW}[data-render-error]`)
    const bg = await pixel(page, ...corner, SHOW)
    check('slideshow: a slide that fails to draw shows the error placeholder', !!failed && near(bg, [228, 228, 231], 6) && !near(bg, before, 6), `got ${bg}, before ${before}`)

    await page.evaluate(() => { CanvasRenderingContext2D.prototype.scale = window.__realScale })
    await page.keyboard.press('ArrowRight')
    await settle(page, SHOW)
    check('slideshow: the next slide that draws clears the placeholder', !(await page.$(`${SHOW}[data-render-error]`)))
    await page.keyboard.press('Escape')

    const unexpected = problems.filter((p) => !p.includes('Slide render failed'))
    check('slideshow (render failure): no other console errors', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slideshow (render failure) checks ran', false, String(err))
  }
}

// Dark mode inverts slides in the viewer only: the slideshow, its next-slide
// preview and its grid show the authored colours.
async function darkSlideshow() {
  try {
    const { page, problems } = await openFixture({ colorScheme: 'dark' })
    await showSlide(page, 1)
    const white = [900, 300] // slide 1's background is white
    const viewerBg = await pixel(page, ...white)
    check('slideshow (dark): the viewer itself still inverts', viewerBg.every((v) => v < 45), `got ${viewerBg}`)

    await page.keyboard.press('F5')
    await page.waitForSelector(SHOW)
    await settle(page, SHOW)
    const bg = await pixel(page, ...white, SHOW)
    check('slideshow (dark): a white slide stays white', near(bg, [255, 255, 255], 6), `got ${bg}`)

    await page.keyboard.press('s')
    const next = 'aside[aria-label="Speaker view"] canvas'
    await page.waitForSelector(next)
    await settle(page, next)
    // The preview shows slide 2, whose background there is a pale blue (dark if inverted).
    const nextBg = await pixel(page, ...white, next)
    check('slideshow (dark): the next-slide preview is not inverted', nextBg.every((v) => v > 190), `got ${nextBg}`)
    await page.keyboard.press('s')

    await page.keyboard.press('g')
    const thumb = '[aria-label="All slides"] canvas'
    await page.waitForSelector(thumb)
    await settle(page, thumb)
    const thumbBg = await pixel(page, ...white, thumb)
    check('slideshow (dark): grid thumbnails are not inverted', near(thumbBg, [255, 255, 255], 6), `got ${thumbBg}`)
    await page.keyboard.press('Escape')

    check('slideshow (dark): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slideshow (dark) checks ran', false, String(err))
  }
}

/** The fixture deck with the given slides (1-based) marked hidden, as PowerPoint saves them (show="0" on <p:sld>). */
async function deckWithHidden(name, numbers) {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  for (const n of numbers) {
    const part = `ppt/slides/slide${n}.xml`
    const xml = await zip.file(part).async('string')
    if (!xml.includes('<p:sld ')) throw new Error(`slide ${n} has no <p:sld> root`)
    zip.file(part, xml.replace('<p:sld ', '<p:sld show="0" '))
  }
  const file = path.join(work, `${name}.pptx`)
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** Opens a deck and waits until its last slide is listed (by number, hidden or not). */
async function openHiddenDeck(file) {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  await page.goto(base)
  await page.setInputFiles('input[type=file]', file)
  await page.waitForSelector('aside button[aria-label^="Slide 8"]', { timeout: 60000 })
  return { page, problems }
}

/** The number of the slide the slideshow shows, from its label ("Slide 3" or "Slide 2 (hidden)"). */
async function shown(page) {
  const label = await page.locator(SHOW).getAttribute('aria-label')
  return label?.replace(/^Slide /, '')
}

/** Presses a key and returns the slide the slideshow then shows. */
async function press(page, key) {
  await page.keyboard.press(key)
  await page.waitForTimeout(150)
  return shown(page)
}

/** Steps forward until the slide changes (skipping any animation builds), and returns it. */
async function forward(page) {
  const from = await shown(page)
  for (let i = 0; i < 10; i++) {
    const now = await press(page, 'ArrowRight')
    if (now !== from) return now
  }
  return from
}

// Slides hidden in PowerPoint (here 2 and 8) are skipped by the slideshow, but
// can still be shown on purpose. Slide 7 is the last one shown.
async function hiddenSlides() {
  try {
    const file = await deckWithHidden('hidden-2-8', [2, 8])
    const { page, problems } = await openHiddenDeck(file)
    const list = page.locator('aside button[aria-label^="Slide"]')

    // The slide list keeps every slide, with the hidden ones dimmed and marked.
    check('hidden slides: the slide list still shows all 8 slides', (await list.count()) === 8)
    const row = page.locator('aside button[aria-label="Slide 2 (hidden)"]')
    check('hidden slides: the hidden slide is labelled "(hidden)" in the slide list', (await row.count()) === 1)
    check('hidden slides: other slides are not labelled hidden', (await page.locator('aside button[aria-label="Slide 3"]').count()) === 1)
    const dim = await row.locator('canvas').evaluate((c) => Number(getComputedStyle(c).opacity)).catch(() => 1)
    check('hidden slides: the hidden slide\'s thumbnail is dimmed', dim < 0.75, `opacity ${dim}`)
    check('hidden slides: the hidden slide\'s thumbnail is marked', /hidden/i.test(await row.innerText().catch(() => '')))

    // F5 then → skips slide 2; ← from slide 3 lands on slide 1.
    await page.click('aside button[aria-label="Slide 1"]')
    await page.keyboard.press('F5')
    await page.waitForSelector(SHOW)
    check('hidden slides: the slideshow starts on slide 1', (await shown(page)) === '1')
    check('hidden slides: → from slide 1 skips hidden slide 2 to slide 3', (await forward(page)) === '3')
    check('hidden slides: ← from slide 3 skips hidden slide 2 to slide 1', (await press(page, 'ArrowLeft')) === '1')

    // The speaker view previews the next shown slide.
    await page.keyboard.press('s')
    const next = page.locator('aside[aria-label="Speaker view"] canvas')
    await next.waitFor()
    check('hidden slides: the speaker view previews slide 3 after slide 1', (await next.getAttribute('aria-label')) === 'Next: slide 3', await next.getAttribute('aria-label'))

    // End goes to the last shown slide; from there the show has nowhere further to go.
    check('hidden slides: End goes to the last shown slide (7, not hidden 8)', (await press(page, 'End')) === '7')
    check('hidden slides: the speaker view says the show ends after slide 7', (await page.locator('aside[aria-label="Speaker view"]').innerText()).includes('End of slideshow'))
    await page.keyboard.press('s')
    check('hidden slides: → on the last shown slide stays there', (await press(page, 'ArrowRight')) === '7')
    check('hidden slides: Home goes to the first shown slide', (await press(page, 'Home')) === '1')

    // A typed number opens a hidden slide on purpose; → then continues past it.
    await page.keyboard.type('2')
    check('hidden slides: typing 2 and Enter opens hidden slide 2', (await press(page, 'Enter')) === '2 (hidden)')
    check('hidden slides: → from hidden slide 2 goes on to slide 3', (await forward(page)) === '3')
    await page.keyboard.type('8')
    check('hidden slides: typing 8 and Enter opens hidden slide 8', (await press(page, 'Enter')) === '8 (hidden)')
    check('hidden slides: ← from hidden slide 8 goes back to slide 7', (await press(page, 'ArrowLeft')) === '7')

    // The grid lists hidden slides, marked, and choosing one shows it.
    await page.keyboard.press('g')
    const cell = page.locator('[aria-label="All slides"] button[aria-label="Go to slide 2 (hidden)"]')
    await cell.waitFor()
    check('hidden slides: the grid marks the hidden slide', /hidden/i.test(await cell.innerText()))
    await cell.click()
    await page.waitForTimeout(150)
    check('hidden slides: choosing a hidden slide in the grid shows it', (await shown(page)) === '2 (hidden)')
    await page.keyboard.press('Escape')
    await page.waitForSelector(SHOW, { state: 'detached' })

    // Starting the show on a hidden slide shows it; the show then skips hidden slides.
    await page.click('aside button[aria-label="Slide 2 (hidden)"]')
    await page.keyboard.press('F5')
    await page.waitForSelector(SHOW)
    check('hidden slides: starting on a hidden slide shows it', (await shown(page)) === '2 (hidden)')
    check('hidden slides: ← from a hidden start slide goes to slide 1', (await press(page, 'ArrowLeft')) === '1')
    await page.keyboard.press('Escape')

    check('hidden slides: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slideshow (hidden slides) checks ran', false, String(err))
  }
}

// With every slide hidden there is nothing left to skip to, so the show plays them all.
async function allSlidesHidden() {
  try {
    const file = await deckWithHidden('hidden-all', [1, 2, 3, 4, 5, 6, 7, 8])
    const { page, problems } = await openHiddenDeck(file)
    await page.keyboard.press('F5')
    await page.waitForSelector(SHOW)
    check('all slides hidden: the slideshow starts on slide 1', (await shown(page)) === '1 (hidden)')
    check('all slides hidden: → still moves on to slide 2', (await forward(page)) === '2 (hidden)')
    check('all slides hidden: End goes to slide 8', (await press(page, 'End')) === '8 (hidden)')
    await page.keyboard.press('Escape')
    check('all slides hidden: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slideshow (all slides hidden) checks ran', false, String(err))
  }
}
