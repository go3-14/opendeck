// Normal view: moving between slides and zooming (mouse wheel, keys, header).
import { check, openFixture, showSlide } from '../harness.mjs'

export default async function viewer() {
  try {
    const { page, problems } = await openFixture()

    // Mouse wheel: changes slides in the viewer (Ctrl+wheel still zooms)
    await showSlide(page, 6)
    await page.mouse.move(700, 500)
    const counter = async () => (await page.locator('header').innerText()).match(/(\d+) \/ 8/)?.[0]
    await page.mouse.wheel(0, 120)
    await page.waitForTimeout(150)
    check('wheel down moves to the next slide', (await counter()) === '7 / 8', String(await counter()))
    await page.waitForTimeout(450)
    await page.mouse.wheel(0, -120)
    await page.waitForTimeout(150)
    check('wheel up moves to the previous slide', (await counter()) === '6 / 8', String(await counter()))
    await page.waitForTimeout(450)
    const zoomText = async () => (await page.locator('header').innerText()).match(/(\d+)%/)?.[1]
    const zoomBefore = await zoomText()
    await page.keyboard.down('Control')
    await page.mouse.wheel(0, -120)
    await page.keyboard.up('Control')
    await page.waitForTimeout(200)
    check('Ctrl+wheel zooms instead of changing slides', (await zoomText()) !== zoomBefore && (await counter()) === '6 / 8')
    await page.keyboard.press('0') // back to fit

    check('viewer: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('viewer checks ran', false, String(err))
  }
}
