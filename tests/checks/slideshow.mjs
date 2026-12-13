// Slideshow: animation builds, speaker view and the mouse wheel.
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
}
