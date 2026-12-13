// Dark mode: slides are colour-inverted, pictures are not; the theme button.
import { check, closeMenu, countColour, menuItem, near, openFixture, openMenu, pixel, settle, showSlide } from '../harness.mjs'

export default async function dark() {
  try {
    const { page, problems } = await openFixture({ colorScheme: 'dark' })
    const slide = (n) => showSlide(page, n)
    check('dark: app theme follows the system', await page.evaluate(() => document.documentElement.classList.contains('dark')))
    await slide(1)
    const bg = await pixel(page, 900, 300)
    check('dark: a white slide background is drawn dark', bg.every((v) => v < 45), `got ${bg}`)
    const text = await countColour(page, [60, 120, 700, 200], [235, 235, 235], 40)
    check('dark: slide text is drawn light', text > 50, `light pixels: ${text}`)
    await slide(3)
    check('dark: pictures keep their colours', near(await pixel(page, 180, 237), [255, 0, 0], 30))
    await slide(4)
    const dk = await pixel(page, 10, 200)
    check('dark: a dark slide background becomes light', dk.every((v) => v > 190), `got ${dk}`)

    await slide(1)
    await openMenu(page)
    await menuItem(page, 'Invert slides in dark mode').click()
    await closeMenu(page)
    await settle(page)
    await page.waitForTimeout(300)
    check('dark: turning inversion off restores the authored colours', near(await pixel(page, 900, 300), [255, 255, 255], 6))

    await page.click('button[aria-label^="Theme"]')
    check('theme button switches away from auto', !(await page.getAttribute('button[aria-label^="Theme"]', 'aria-label')).includes('auto'))
    check('dark mode: no console errors', problems.length === 0, problems.join(' | '))
    await page.close()
  } catch (err) {
    check('dark mode checks ran', false, String(err))
  }
}
