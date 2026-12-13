// Slideshow: animation builds, speaker view, the mouse wheel, dark mode and render failures.
import { SHOW, check, near, openFixture, pixel, settle, showSlide } from '../harness.mjs'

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
