// The Word outline: the headings of a long report are listed and indented, clicking one
// moves to it, and a document without headings draws no panel.
import path from 'node:path'
import { browser, check, watch } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

export default async function run() {
  const dir = wordSamples()
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  const entries = page.locator('nav[aria-label="Outline"] button')

  // A long report lists all of its headings.
  await openWord(page, path.join(dir, '25-long-report.docx'))
  await entries.first().waitFor({ timeout: 30000 })
  const titles = await entries.allInnerTexts()
  check('outline: the long report lists 100 or more headings', titles.length >= 100, `${titles.length} entries`)
  check('outline: the panel is titled Outline', await page.getByRole('heading', { name: 'Outline', exact: true }).count() === 1)
  const labels = await entries.evaluateAll((els) => els.map((el) => [el.getAttribute('title'), el.innerText.trim()]))
  check('outline: every entry has a title attribute with its full text', labels.every(([t, text]) => t === text), labels.find(([t, text]) => t !== text)?.join(' | '))

  // Deeper headings are indented further than their chapter.
  const indent = (text) => entries.filter({ hasText: new RegExp(`^${text.replace('.', '\\.')}`) }).first().evaluate((el) => parseFloat(getComputedStyle(el).paddingLeft))
  const chapter = await indent('1. ')
  const section = await indent('1.1 ')
  check('outline: sections are indented under their chapter', section > chapter, `${chapter}px vs ${section}px`)

  // Clicking chapter 10 moves to it: its heading is on the page now and is the highlighted entry.
  const tenth = entries.filter({ hasText: /^10\. / }).first()
  const heading = (await tenth.innerText()).trim()
  await tenth.click()
  check('outline: the clicked entry is marked current', await tenth.getAttribute('aria-current') !== null)
  check('outline: only one entry is marked current', await page.locator('nav[aria-label="Outline"] [aria-current]').count() === 1)
  // The page scrolls smoothly, so wait for the heading to arrive rather than for a fixed time.
  const shown = await page.waitForFunction((text) => {
    const pages = document.querySelector('.opendeck-word-pages')
    const box = pages.getBoundingClientRect()
    // The page shows the number too, and the title can be split over spans: match the whole block.
    return [...pages.querySelectorAll('div, p')].some((el) => {
      if (el.textContent.replace(/\s+/g, ' ').trim() !== text) return false
      const r = el.getBoundingClientRect()
      return r.top >= box.top && r.bottom <= box.bottom
    })
  }, heading, { timeout: 8000 }).then(() => true, () => false)
  check(`outline: clicking "${heading}" shows its heading in view`, shown)

  // A document with no headings draws no panel.
  await openWord(page, path.join(dir, '01-plain.docx'))
  await page.waitForTimeout(800)
  check('outline: a plain document draws no outline panel', await page.getByRole('navigation', { name: 'Outline' }).count() === 0)

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('outline: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
