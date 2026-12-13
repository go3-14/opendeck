// Search in a presentation (Ctrl+F, the search bar and its results).
// PDF search is checked in pdf.mjs.
import { check, openFixture, showSlide } from '../harness.mjs'

export default async function search() {
  try {
    const { page, problems } = await openFixture()
    await showSlide(page, 8)
    await page.keyboard.press('Control+f')
    await page.fill('[role=search] input', 'note')
    await page.waitForSelector('[role=search] li')
    check('search finds speaker notes', (await page.locator('[role=search] li').first().innerText()).includes('Slide 6'))
    await page.keyboard.press('Escape')
    check('search: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('search checks ran', false, String(err))
  }
}
