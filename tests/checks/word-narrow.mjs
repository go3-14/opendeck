// The Word header and search bar in narrow windows (360 to 900 px), and the wide window
// (1100 px), which must keep its layout. Measures real boxes: nothing is outside the window,
// nothing overlaps, no text is cut, and the page never scrolls sideways. Also checks which
// controls hide at each width (theme, then Fit width, then the zoom buttons, then the page
// counter) and that the hidden ones keep their keyboard shortcuts. Uses a long file name.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, watch, work } from '../harness.mjs'
import { EXPECTED, fakeDisk, openWord, saveState, wordSamples } from '../word/open.mjs'

const NAME = 'Quarterly board pack for the northern region sales review and budget forecast FINAL v3 reviewed by legal and finance.docx'
const WIDTHS = [360, 480, 600, 700, 900]

/**
 * Boxes of the visible text controls inside `root`, and what is wrong with them: a box outside
 * the window, two boxes on top of each other, or text that is cut off inside its box.
 */
const measure = (page, selector, name) => page.evaluate(([sel, text]) => {
  const root = document.querySelector(sel)
  const shown = (el) => el.getClientRects().length > 0 && getComputedStyle(el).visibility !== 'hidden'
  const leaves = [...root.querySelectorAll('button, input, span')].filter((el) => (el.tagName === 'BUTTON' || el.tagName === 'INPUT' || el.children.length === 0) && shown(el))
  const boxes = leaves.map((el) => {
    const r = el.getBoundingClientRect()
    return { label: (el.getAttribute('aria-label') || el.value || el.textContent || '').trim().slice(0, 40), el, l: r.left, t: r.top, r: r.right, b: r.bottom, w: r.width }
  })
  const problems = []
  const inWindow = window.innerWidth
  for (const box of boxes) {
    if (box.l < -0.5 || box.r > inWindow + 0.5) problems.push(`outside the window: ${box.label}`)
    // The file name is cut with an ellipsis on purpose; every other control must show all of its text.
    if (box.el.tagName !== 'SPAN' && box.el.scrollWidth > box.el.clientWidth + 1) problems.push(`text cut: ${box.label}`)
  }
  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      const a = boxes[i]
      const b = boxes[j]
      if (Math.min(a.r, b.r) - Math.max(a.l, b.l) > 1 && Math.min(a.b, b.b) - Math.max(a.t, b.t) > 1) problems.push(`overlap: ${a.label} / ${b.label}`)
    }
  }
  const named = (text) => boxes.find((b) => b.label.startsWith(text))
  const nameEl = [...root.querySelectorAll('span')].find((el) => el.textContent === text)
  return {
    problems,
    labels: boxes.map((b) => b.label),
    scrollWidth: document.documentElement.scrollWidth,
    innerWidth: window.innerWidth,
    headerHeight: root.getBoundingClientRect().height,
    nameWidth: nameEl ? nameEl.getBoundingClientRect().width : 0,
    nameTruncated: nameEl ? nameEl.scrollWidth > nameEl.clientWidth : false,
    status: root.querySelector('[role=status]')?.textContent.trim() ?? null,
    has: {
      edit: !!(named('Edit') || named('Done')),
      save: !!named('Save'),
      more: !!named('More actions'),
      theme: !!named('Theme:'),
      fit: !!named('Fit width'),
      zoom: !!named('Zoom in') && !!named('Zoom out'),
      counter: !!named('Go to page'),
      outline: !!named('Outline'),
      search: !!named('Search'),
    },
  }
}, [selector, name])

/** Waits for the page count, so the counter shows its final value. */
const settled = (page) => page.waitForFunction(() => /of \d+$/.test(document.querySelector('button[aria-label^="Go to page"]')?.getAttribute('aria-label') || ''), null, { timeout: 60000 })

/** The expected hidden controls for a window width (see the classes in WordHeader.tsx). */
const EXPECT = (w) => ({ theme: w >= 680, fit: w >= 580, zoom: w >= 480, counter: w >= 400 })

/** Checks one state of the header, at one width. */
function checkHeader(label, m, w, expectSave) {
  check(`narrow ${label}: nothing outside the window and no overlap`, m.problems.length === 0, m.problems.slice(0, 4).join(' | '))
  check(`narrow ${label}: the page does not scroll sideways`, m.scrollWidth === w, `${m.scrollWidth} px for a ${w} px window`)
  check(`narrow ${label}: the file name keeps at least about 80 px and is cut with an ellipsis`, m.nameWidth >= 78 && m.nameTruncated, `${Math.round(m.nameWidth)} px, truncated ${m.nameTruncated}`)
  check(`narrow ${label}: Edit or Done, More and the outline and search buttons are shown`, m.has.edit && m.has.more && m.has.outline && m.has.search)
  check(`narrow ${label}: Save is shown ${expectSave ? 'while editing' : 'only when reading'}`, m.has.save === expectSave)
  const want = EXPECT(w)
  check(`narrow ${label}: the theme button is ${want.theme ? 'shown' : 'hidden'} at ${w} px`, m.has.theme === want.theme)
  check(`narrow ${label}: Fit width is ${want.fit ? 'shown' : 'hidden'} at ${w} px`, m.has.fit === want.fit)
  check(`narrow ${label}: the zoom buttons are ${want.zoom ? 'shown' : 'hidden'} at ${w} px`, m.has.zoom === want.zoom)
  check(`narrow ${label}: the page counter is ${want.counter ? 'shown' : 'hidden'} at ${w} px`, m.has.counter === want.counter)
}

export default async function run() {
  const dir = wordSamples()
  const folder = path.join(work, 'word-narrow')
  fs.mkdirSync(folder, { recursive: true })
  const longFile = path.join(folder, NAME)
  fs.copyFileSync(path.join(dir, '04-tables.docx'), longFile)
  for (const w of WIDTHS) {
    for (const theme of ['light', 'dark']) {
      const page = await browser.newPage({ viewport: { width: w, height: 800 } })
      const seen = watch(page)
      await page.addInitScript((t) => localStorage.setItem('opendeck-theme', t), theme)
      await fakeDisk(page)
      await openWord(page, longFile)
      await settled(page)
      await page.waitForTimeout(300)
      const shot = (state) => page.screenshot({ path: path.join(folder, `${w}-${theme}-${state}.png`) })
      const tag = `${w}px ${theme}`

      // Reading.
      checkHeader(`${tag} reading`, await measure(page, 'header', NAME), w, false)
      await shot('read')

      // The outline would cover the page of a narrow window, so it starts closed there and opens on request.
      const outlineButton = page.getByRole('button', { name: 'Outline', exact: true })
      const panel = page.getByRole('navigation', { name: 'Outline' })
      check(`narrow ${tag}: the outline starts ${w < 700 ? 'closed' : 'open'}`, await panel.count() === (w < 700 ? 0 : 1))
      if (w < 700) {
        await outlineButton.click()
        check(`narrow ${tag}: the button opens the outline`, await panel.count() === 1)
        check(`narrow ${tag}: the open outline floats over the pages, so they keep their width`, await page.evaluate(() => document.querySelector('main').getBoundingClientRect().width === innerWidth))
        await outlineButton.click()
      }

      // Editing, then a change: unsaved, then saved.
      await page.getByRole('button', { name: 'Edit', exact: true }).click()
      await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
      checkHeader(`${tag} editing`, await measure(page, 'header', NAME), w, true)
      const line = page.locator('.opendeck-word-pages .docx-line', { hasText: 'EDITME' }).first()
      await line.click()
      await page.keyboard.press('End')
      await page.keyboard.type('X')
      check(`narrow ${tag}: a change is marked unsaved`, await saveState(page, 'changed'))
      const unsaved = await measure(page, 'header', NAME)
      checkHeader(`${tag} unsaved`, unsaved, w, true)
      check(`narrow ${tag}: the unsaved state says "Not saved"`, unsaved.status === 'Not saved', unsaved.status)
      await shot('unsaved')

      await page.evaluate((n) => { window.__disk.pick = n }, NAME)
      await page.keyboard.press('Control+s')
      check(`narrow ${tag}: Ctrl+S saves`, await saveState(page, 'saved'))
      const saved = await measure(page, 'header', NAME)
      checkHeader(`${tag} saved`, saved, w, true)
      check(`narrow ${tag}: the saved state says "Saved"`, saved.status === 'Saved', saved.status)
      await shot('saved')

      // Keyboard shortcuts still work for the controls that are hidden.
      await page.locator('header span', { hasText: NAME }).click()
      const zoomOf = () => page.evaluate(() => document.querySelector('header').textContent.match(/\d+%/)?.[0] ?? '')
      const before = await zoomOf()
      await page.keyboard.press('+')
      check(`narrow ${tag}: + zooms in, even when the zoom buttons are hidden`, (await zoomOf()) !== before, `${before} -> ${await zoomOf()}`)
      await page.keyboard.press('0')
      const fitPressed = await page.locator('header button', { hasText: 'Fit width' }).getAttribute('aria-pressed')
      check(`narrow ${tag}: 0 fits the width, even when Fit width is hidden`, fitPressed === 'true', String(fitPressed))
      await page.keyboard.press('Control+g')
      const field = page.locator('input[aria-label^="Page number"]')
      check(`narrow ${tag}: Ctrl+G opens the page field, even when the counter is hidden`, await field.isVisible())
      await page.keyboard.press('Escape')

      // Search with its Replace row, in the editing state.
      await page.keyboard.press('Control+f')
      await page.keyboard.type('Table')
      await page.locator('[role=search] [role=status]').waitFor()
      await page.waitForTimeout(500)
      const search = await measure(page, '[role=search]', NAME)
      check(`narrow ${tag}: the search bar and its Replace row stay in the window, with no overlap or cut text`, search.problems.length === 0 && search.scrollWidth === w, search.problems.slice(0, 4).join(' | ') || `${search.scrollWidth}`)
      check(`narrow ${tag}: Replace and Replace all are shown in the search bar`, search.labels.includes('Replace') && search.labels.includes('Replace all'), search.labels.join(', '))
      await shot('search')
      await page.keyboard.press('Escape')

      check(`narrow ${tag}: no console errors except the expected ones`, !seen.filter((p) => !EXPECTED.test(p)).length, seen.filter((p) => !EXPECTED.test(p)).slice(0, 2).join(' | '))
      await page.close()
    }
  }

  // The wide window: one row, every control shown, and the same header height as before.
  const wide = await browser.newPage({ viewport: { width: 1100, height: 800 } })
  await fakeDisk(wide)
  await openWord(wide, longFile)
  await settled(wide)
  const m = await measure(wide, 'header', NAME)
  check('wide 1100 px: the header is one row, 48 px high', m.headerHeight === 48, `${m.headerHeight} px`)
  const { save, ...shown } = m.has
  check('wide 1100 px: every control is shown, the same as before (Save only while editing)', Object.values(shown).every(Boolean) && save === false, JSON.stringify(m.has))
  check('wide 1100 px: nothing overlaps and the page does not scroll sideways', m.problems.length === 0 && m.scrollWidth === 1100, m.problems.slice(0, 3).join(' | '))
  await wide.close()

  // A document without headings: the Outline button is off, with the reason as its tooltip.
  const plain = await browser.newPage({ viewport: { width: 1100, height: 800 } })
  await fakeDisk(plain)
  await openWord(plain, path.join(dir, '01-plain.docx'))
  await settled(plain)
  const outline = plain.getByRole('button', { name: 'Outline', exact: true })
  check('outline: with no headings the button is off (aria-disabled) and not pressed', (await outline.getAttribute('aria-disabled')) === 'true' && (await outline.getAttribute('aria-pressed')) === 'false')
  await outline.hover()
  await plain.waitForFunction(() => [...document.querySelectorAll('[data-slot=tooltip-content]')].some((el) => el.textContent === 'This document has no headings'), null, { timeout: 5000 }).then(() => true, () => false)
    .then((shown) => check('outline: the tooltip says "This document has no headings"', shown))
  await plain.keyboard.press('t')
  check('outline: T does nothing when there are no headings', (await outline.getAttribute('aria-pressed')) === 'false' && await plain.getByRole('navigation', { name: 'Outline' }).count() === 0)
  await plain.close()

}
