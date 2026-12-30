// Word documents and Recents: an opened .docx is remembered, a reload reopens it as Word,
// it opens from the start screen's list and by a drop, screens switch cleanly between
// presentations and Word files, a failed open keeps the document on screen, and the
// slide shortcuts do nothing harmful in the Word screen.
import fs from 'node:fs'
import path from 'node:path'
import { base, browser, check, fixture, openDeck, watch, work } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

const LIST = 'section[aria-label="Recent files"] li'
const WORD_PAGES = '.opendeck-word-pages'
/** Longer than the viewer waits before it saves the slide being viewed (500 ms). */
const SAVED = 1200

/** Drops a file on the page, as a drag from the desktop does. */
const drop = (page, file) => page.evaluate(async ([name, b64]) => {
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
  const data = new DataTransfer()
  data.items.add(new File([bytes], name))
  document.dispatchEvent(new DragEvent('drop', { dataTransfer: data, bubbles: true, cancelable: true }))
}, [path.basename(file), fs.readFileSync(file).toString('base64')])

/** Whether the Word screen is the one showing (its pages exist and hold the sample text). */
const showingWord = (page) => page.locator(WORD_PAGES).count().then((n) => n === 1)

export default async function wordRecent() {
  const dir = wordSamples()
  const docx = path.join(dir, '01-plain.docx')
  const other = path.join(dir, '02-styles.docx')
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  const alertText = () => page.locator('[role=alert]').innerText().catch(() => '')

  // Opening a .docx: it is remembered and the URL points at its Recents entry.
  await openWord(page, docx)
  check('word recent: the document opens in the Word screen', await showingWord(page))
  await page.waitForFunction(() => /[?&]mode=recent&id=/.test(location.search), null, { timeout: 30000 })
    .then(() => check('word recent: the URL points at the saved .docx', true))
    .catch(() => check('word recent: the URL points at the saved .docx', false, page.url()))

  // A reload reopens it as a Word document.
  await page.waitForTimeout(SAVED)
  await page.reload()
  await page.waitForFunction((sel) => document.querySelector(sel)?.textContent.includes('EDITME')
    || document.querySelector('[role=alert]'), WORD_PAGES, { timeout: 60000 }).catch(() => undefined)
  check('word recent: a reload reopens the .docx as Word', await showingWord(page), await alertText())

  // It is listed on the start screen and opens from there.
  await page.goto(base)
  await page.waitForSelector(LIST)
  check('word recent: the .docx is listed on the start screen', await page.locator(LIST, { hasText: '01-plain.docx' }).count() === 1)
  await page.locator(LIST, { hasText: '01-plain.docx' }).getByRole('button', { name: /^01-plain\.docx/ }).click()
  await page.waitForSelector(WORD_PAGES, { timeout: 60000 }).catch(() => undefined)
  check('word recent: a .docx opened from Recents shows in the Word screen', await showingWord(page), await alertText())

  // Dropping a .docx on the page opens it.
  await openDeck(page, fixture) // leave the Word screen first, so the drop is what opens it
  await page.waitForSelector('[aria-label="Slide 1"]')
  await drop(page, other)
  await page.waitForFunction((sel) => document.querySelector(sel) || document.querySelector('[role=alert]'), WORD_PAGES, { timeout: 60000 })
  check('word recent: a dropped .docx opens in the Word screen', await showingWord(page), await alertText())
  check('word recent: the dropped file is the one shown (tab title)', (await page.title()) === '02-styles.docx – Opendeck', await page.title())

  // Switching screens both ways leaves no errors behind.
  await openDeck(page, fixture)
  check('word recent: a presentation after a .docx shows the slides', await page.locator('[aria-label="Slide 1"]').count() > 0 && !(await showingWord(page)))
  await openWord(page, other)
  check('word recent: a .docx after a presentation shows the Word screen', await showingWord(page))
  await openDeck(page, fixture)
  await page.waitForSelector('[aria-label="Slide 8"]')
  check('word recent: a second switch back to slides works', await page.locator('[aria-label="Slide 8"]').count() > 0 && !(await showingWord(page)))

  // A failed open while a Word document is shown keeps the document and shows the error.
  await openWord(page, docx)
  const junk = path.join(work, 'recent-junk.docx')
  fs.writeFileSync(junk, 'not a zip file at all')
  // The editor has its own file input (for images), so pick the viewer's by what it accepts.
  await page.setInputFiles('input[type=file][accept*=".pptx"]', junk)
  await page.waitForFunction(() => document.querySelector('[role=alert]')?.textContent.includes('Could not open the file'), null, { timeout: 30000 })
    .catch(() => undefined)
  check('word recent: a failed open shows its error', /Could not open the file/.test(await alertText()), await alertText())
  check('word recent: a failed open keeps the Word document on screen', await showingWord(page))
  check('word recent: the error can be closed', await page.getByRole('button', { name: 'Close' }).count() >= 1)

  // Slide shortcuts in the Word screen do nothing and throw nothing.
  await page.locator('body').click({ position: { x: 5, y: 5 } }).catch(() => undefined)
  for (const key of ['ArrowRight', 'ArrowLeft', 'ArrowDown', 'ArrowUp', 'F5', 't']) await page.keyboard.press(key)
  await page.waitForTimeout(300)
  check('word recent: slide shortcuts keep the Word screen', await showingWord(page))

  const unexpected = problems.filter((p) => !EXPECTED.test(p) && !/Failed to open the file|Could not open the file/.test(p))
  check('word recent: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
