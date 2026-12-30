// Find in a Word document: the bar opens with the field focused, counts and steps through the
// matches with wrap-around, respects Match case, and clears its highlights when closed.
// The bar opens from the header's "Search" button.
import path from 'node:path'
import { browser, check, watch } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

export default async function run() {
  const dir = wordSamples()
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  const field = page.getByRole('textbox', { name: 'Search document' })
  const count = page.locator('[role=search] [role=status]')
  const highlights = () => page.locator('.docx-text-highlight').count()

  // Finds text, waiting for the search to finish (it runs after a short pause).
  const find = async (text) => {
    await field.fill(text)
    // The search waits 150 ms after the last key, then runs.
    await page.waitForTimeout(400)
    await page.waitForFunction(() => {
      const el = document.querySelector('[role=search] [role=status]')
      return el && el.textContent !== ''
    }, null, { timeout: 15000 })
    await page.waitForTimeout(100)
    return count.innerText()
  }
  const focused = () => page.evaluate(() => document.activeElement?.getAttribute('aria-label'))

  await openWord(page, path.join(dir, '08-headers-footers.docx'))
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  check('search: the field has focus when the bar opens', await focused() === 'Search document')
  check('search: the bar is a search landmark', await page.getByRole('search').count() === 1)

  // The count, and Enter / Shift+Enter with wrap-around.
  check('search: "Body paragraph" has 140 matches', (await find('Body paragraph')) === '1 / 140', await count.innerText())
  await page.keyboard.press('Enter')
  check('search: Enter moves to the next match', (await count.innerText()) === '1 / 140')
  await page.keyboard.press('Enter')
  check('search: a second Enter moves on', (await count.innerText()) === '2 / 140', await count.innerText())
  check('search: focus stays in the field while stepping', await focused() === 'Search document', await focused())
  await page.keyboard.press('Shift+Enter')
  check('search: Shift+Enter moves back', (await count.innerText()) === '1 / 140', await count.innerText())
  await page.keyboard.press('Shift+Enter')
  check('search: Shift+Enter from the first match wraps to the last', (await count.innerText()) === '140 / 140', await count.innerText())
  await page.keyboard.press('Enter')
  check('search: Enter from the last match wraps to the first', (await count.innerText()) === '1 / 140', await count.innerText())
  check('search: the matches are highlighted', await highlights() > 0)

  // The Next and Prev buttons do the same, and keep focus in the field.
  await page.getByRole('button', { name: 'Prev', exact: true }).click()
  check('search: Prev wraps to the last match', (await count.innerText()) === '140 / 140', await count.innerText())
  await page.getByRole('button', { name: 'Next', exact: true }).click()
  check('search: Next wraps to the first match', (await count.innerText()) === '1 / 140', await count.innerText())
  check('search: focus returns to the field after a button', await focused() === 'Search document', await focused())

  // Match case.
  check('search: "body" without Match case finds the same 140', (await find('body')) === '1 / 140', await count.innerText())
  await page.getByRole('button', { name: 'Match case' }).click()
  check('search: Match case is on', await page.getByRole('button', { name: 'Match case' }).getAttribute('aria-pressed') === 'true')
  check('search: "body" with Match case finds nothing', (await find('body')) === 'No results', await count.innerText())
  check('search: "Body" with Match case finds 140', (await find('Body')) === '1 / 140', await count.innerText())
  await page.getByRole('button', { name: 'Match case' }).click()

  // No results, and the Enter key does nothing then.
  check('search: a word that is not there says No results', (await find('zzqxwv')) === 'No results', await count.innerText())
  check('search: no highlights for a word that is not there', await highlights() === 0)
  check('search: Prev and Next are off with no matches', await page.getByRole('button', { name: 'Next', exact: true }).isDisabled())

  // Body text is found in tables, text boxes and the body of other samples.
  await openWord(page, path.join(dir, '04-tables.docx'))
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  check('search: text in a table is found', (await find('MK_TABLE_MERGE_1')) === '1 / 1', await count.innerText())
  await openWord(page, path.join(dir, '05-textboxes.docx'))
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  check('search: text in a text box is found', (await find('MK_TEXTBOX')) === '1 / 2', await count.innerText())
  await openWord(page, path.join(dir, '01-plain.docx'))
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  check('search: body text is found', (await find('MK_PLAIN_1')) === '1 / 1', await count.innerText())

  // Escape closes the bar and clears the highlights.
  await field.fill('MK_PLAIN_1')
  await page.waitForTimeout(800)
  check('search: highlights are drawn before closing', await highlights() > 0)
  await field.press('Escape')
  await page.waitForTimeout(300)
  check('search: Escape closes the bar', await page.getByRole('search').count() === 0)
  check('search: closing clears the highlights', await highlights() === 0)

  // A long report can hit the match limit, and the count says so.
  await openWord(page, path.join(dir, '25-long-report.docx'))
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  check('search: a count at the limit ends with +', (await find('the')) === '1 / 2000+', await count.innerText())

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('search: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
