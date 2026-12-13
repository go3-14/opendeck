// Recent files: an opened file is remembered and listed on the start screen.
import { base, check, closeMenu, menuItem, openFixture, openMenu } from '../harness.mjs'

export default async function recent() {
  try {
    const { page, problems } = await openFixture()
    // The file is saved to Recents in the background; the More menu lists it once it is stored.
    await openMenu(page)
    await menuItem(page, 'rich.pptx').waitFor({ timeout: 30000 })
    await closeMenu(page)

    // Recent files are listed after reload
    await page.goto(base)
    await page.waitForSelector('section[aria-label="Recent files"] li')
    check('recent files listed on the start screen', (await page.locator('section[aria-label="Recent files"] li').count()) >= 1)
    check('recent files: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('recent files checks ran', false, String(err))
  }
}
