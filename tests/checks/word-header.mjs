// The Word header: page counter and jump, zoom, theme, the More menu (Download original is
// byte-identical), and the keyboard shortcuts. Runs on the sample documents.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, menuItem, closeMenu, openMenu, watch } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

const COUNTER = 'button[aria-label^="Go to page"]'
const PAGE_FIELD = 'input[aria-label^="Page number"]'

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)

  const counterText = () => page.locator(COUNTER).innerText()
  // The total is shown once every page is laid out.
  const settled = () => page.waitForFunction((sel) => /\/ \d+/.test(document.querySelector(sel)?.textContent || ''), COUNTER, { timeout: 30000 })
  const pct = () => page.getByText(/^\d+%$/).innerText()
  const pageWidth = () => page.evaluate(() => document.querySelector('.docx-page').getBoundingClientRect().width)
  const pressed = (name) => page.getByRole('button', { name, exact: true }).getAttribute('aria-pressed')
  const fieldOpen = () => page.locator(PAGE_FIELD).count().then((n) => n > 0)
  // Dispatches a key on the window and says whether the page cancelled it (browser shortcuts).
  const keyCancelled = (init) => page.evaluate((i) => !window.dispatchEvent(new KeyboardEvent('keydown', { ...i, cancelable: true, bubbles: true })), init)

  // ── Counter and jump ────────────────────────────────────────────────────────
  await openWord(page, sample('04-tables.docx'))
  await settled()
  const tables = await counterText()
  check('header: counter shows the page total of 04-tables.docx (4)', /^1 \/ 4$/.test(tables), tables)

  await openWord(page, sample('25-long-report.docx'))
  await settled()
  const longTotal = (await counterText()).match(/\/ (\d+)/)?.[1]
  check('header: long report has 150 or more pages', Number(longTotal) >= 150, `total ${longTotal}`)
  await page.keyboard.press('Control+g')
  check('header: Ctrl+G turns the counter into a page field', await fieldOpen() && await page.locator(PAGE_FIELD).evaluate((el) => el === document.activeElement))
  await page.keyboard.type('150')
  await page.keyboard.press('Enter')
  await page.waitForFunction((sel) => /^150 \//.test(document.querySelector(sel)?.textContent || ''), COUNTER, { timeout: 30000 }).catch(() => {})
  check('header: page 150 is reached and the counter shows 150', /^150 \//.test(await counterText()), await counterText())
  check('header: focus goes back to the counter after Enter', await page.locator(COUNTER).evaluate((el) => el === document.activeElement))

  await page.keyboard.press('Control+g')
  await page.keyboard.type('9999')
  await page.keyboard.press('Enter')
  await page.waitForFunction((n) => document.querySelector('button[aria-label^="Go to page"]')?.textContent.startsWith(`${n} /`), longTotal, { timeout: 30000 }).catch(() => {})
  check('header: a page past the end is clamped to the last page', (await counterText()).startsWith(`${longTotal} /`), await counterText())

  await page.keyboard.press('Control+g')
  await page.keyboard.type('3')
  await page.keyboard.press('Escape')
  check('header: Escape cancels the page field', !(await fieldOpen()) && (await counterText()).startsWith(`${longTotal} /`))

  // On a slow computer the total must stay unknown until it is final, and a jump made
  // meanwhile must still land on the page asked for.
  const slow = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  await slow.addInitScript((sel) => {
    window.__seen = new Set()
    const look = () => {
      const text = document.querySelector(sel)?.textContent
      if (text) window.__seen.add(text.split('/')[1].trim())
      requestAnimationFrame(look)
    }
    look()
  }, COUNTER)
  const cdp = await slow.context().newCDPSession(slow)
  await cdp.send('Emulation.setCPUThrottlingRate', { rate: 6 })
  await openWord(slow, sample('25-long-report.docx'))
  await slow.keyboard.press('Control+g')
  await slow.keyboard.type('150')
  const early = await slow.evaluate((sel) => document.querySelector(sel)?.parentElement.textContent, PAGE_FIELD)
  await slow.keyboard.press('Enter')
  const landed = await slow.waitForFunction((sel) => /^150 \/ \d/.test(document.querySelector(sel)?.textContent || ''), COUNTER, { timeout: 90000 }).then(() => true, () => false)
  check('header: a jump while pages are being laid out lands', landed, `total then: ${early}; now ${await slow.locator(COUNTER).innerText().catch(() => 'no counter')}`)
  const seen = await slow.evaluate(() => [...window.__seen])
  check('header: no unfinished total is shown', seen.every((t) => t === '…' || t === longTotal), seen.join(', '))
  await slow.close()

  await page.click(COUNTER)
  await page.keyboard.type('7')
  await page.locator('header span.truncate').click()
  check('header: leaving the page field cancels it', !(await fieldOpen()))

  // ── Zoom and fit width ──────────────────────────────────────────────────────
  await openWord(page, sample('04-tables.docx'))
  await settled()
  const w0 = await pageWidth()
  const p0 = await pct()
  await page.click('button[aria-label="Zoom in"]')
  await page.waitForTimeout(300)
  const w1 = await pageWidth()
  check('zoom: zoom in raises the percentage', (await pct()) !== p0, `${p0} -> ${await pct()}`)
  check('zoom: zoom in widens the drawn page', w1 > w0 + 1, `${w0} -> ${w1}`)
  check('zoom: Fit width is not pressed after a zoom', (await pressed('Fit width')) === 'false', await pressed('Fit width'))
  await page.getByRole('button', { name: 'Fit width', exact: true }).click()
  await page.waitForTimeout(300)
  check('zoom: Fit width is pressed after a click', (await pressed('Fit width')) === 'true', await pressed('Fit width'))

  // ── Theme darkens the page (the More menu must allow it) ─────────────────────
  // The setting is a checkbox that is on by default; set it on, and put it back at the end.
  const darkenBox = async (on) => {
    await openMenu(page)
    const before = await menuItem(page, 'Darken pages in dark mode').getAttribute('aria-checked')
    if (before !== String(on)) await menuItem(page, 'Darken pages in dark mode').click()
    await closeMenu(page)
    return before
  }
  const wasDarken = await darkenBox(true)
  const lightBg = await page.evaluate(() => getComputedStyle(document.querySelector('.docx-page')).backgroundColor)
  for (let i = 0; i < 3; i++) {
    if ((await page.getByRole('button', { name: /^Theme:/ }).getAttribute('aria-label')) === 'Theme: dark') break
    await page.getByRole('button', { name: /^Theme:/ }).click()
  }
  check('theme: the theme button reaches dark', (await page.getByRole('button', { name: /^Theme:/ }).getAttribute('aria-label')) === 'Theme: dark')
  await page.waitForTimeout(400)
  const darkBg = await page.evaluate(() => getComputedStyle(document.querySelector('.docx-page')).backgroundColor)
  check('theme: dark mode darkens the page', darkBg !== lightBg && !/^rgb\(25[0-5], 25[0-5], 25[0-5]\)$/.test(darkBg), `${lightBg} -> ${darkBg}`)
  // Put the theme and the setting back, so later checks see the defaults.
  for (let i = 0; i < 3; i++) {
    if ((await page.getByRole('button', { name: /^Theme:/ }).getAttribute('aria-label')) === 'Theme: auto') break
    await page.getByRole('button', { name: /^Theme:/ }).click()
  }
  await darkenBox(wasDarken === 'true')

  // ── More menu: Download original ────────────────────────────────────────────
  await openMenu(page)
  const [download] = await Promise.all([page.waitForEvent('download'), menuItem(page, 'Download original').click()])
  const saved = fs.readFileSync(await download.path())
  const original = fs.readFileSync(sample('04-tables.docx'))
  check('menu: Download original is byte-identical', saved.equals(original) && download.suggestedFilename() === '04-tables.docx', `${saved.length} vs ${original.length} bytes`)
  await page.waitForTimeout(200)

  // ── Keyboard shortcuts ──────────────────────────────────────────────────────
  await page.locator('header span.truncate').click()
  const before = await pct()
  await page.keyboard.press('+')
  check('keys: + zooms in', (await pct()) !== before, `${before} -> ${await pct()}`)
  await page.keyboard.press('Equal')
  const afterEqual = await pct()
  await page.keyboard.press('-')
  check('keys: - zooms out', (await pct()) !== afterEqual, `${afterEqual} -> ${await pct()}`)
  await page.keyboard.press('0')
  check('keys: 0 fits the width', (await pressed('Fit width')) === 'true')
  await page.keyboard.press('t')
  check('keys: T hides the outline', (await pressed('Outline')) === 'false', await pressed('Outline'))
  await page.keyboard.press('t')
  check('keys: T shows the outline again', (await pressed('Outline')) === 'true')
  // The synthetic events run the shortcut too: Ctrl+F opens search, Ctrl+G opens the field.
  check('keys: Ctrl+F is taken from the browser', await keyCancelled({ key: 'f', ctrlKey: true }) === true)
  check('keys: Ctrl+F opens search', (await pressed('Search')) === 'true', await pressed('Search'))
  await page.locator('.opendeck-word-pages .docx-page').first().click()
  await page.keyboard.press('Control+f')
  const field = await page.evaluate(() => document.activeElement?.closest('[role=search]') !== null)
  check('keys: Ctrl+F goes back to the open search field', field && (await pressed('Search')) === 'true')
  await page.keyboard.press('Control+f')
  check('keys: Ctrl+F in the search field keeps it open', (await pressed('Search')) === 'true')
  await page.keyboard.press('Escape')
  check('keys: Escape closes search', (await pressed('Search')) === 'false')
  // A click in the page must not turn the shortcuts off.
  await page.locator('.opendeck-word-pages .docx-page').first().click()
  const withOutline = await pct()
  await page.keyboard.press('t')
  check('keys: T works after a click in the page', (await pressed('Outline')) === 'false', await page.evaluate(() => document.activeElement?.outerHTML.slice(0, 200)))
  await page.keyboard.press('t')
  check('keys: Ctrl+G is taken from the browser', await keyCancelled({ key: 'g', ctrlKey: true }) === true)
  check('keys: Ctrl+G opens the page field', await fieldOpen())
  // With Fit width on, closing and opening the outline zooms in and back, a moment later.
  for (let i = 0; i < 40 && (await pct()) !== withOutline; i++) await page.waitForTimeout(50)
  await page.waitForTimeout(200)
  const zoomInField = await pct()
  await page.keyboard.press('+')
  await page.waitForTimeout(200)
  check('keys: + typed in the page field does not zoom', (await pct()) === zoomInField && await fieldOpen())
  await page.keyboard.press('Escape')

  // ── Print from the menu ─────────────────────────────────────────────────────
  await page.evaluate(() => { window.__printed = 0; window.print = () => { window.__printed++ } })
  await openMenu(page)
  await menuItem(page, 'Print…').click()
  const printed = await page.waitForFunction(() => window.__printed === 1, null, { timeout: 30000 }).then(() => true, () => false)
  check('menu: Print prepares the pages and prints', printed && await page.locator('.word-print .docx-page').count() > 0)
  await page.evaluate(() => window.dispatchEvent(new Event('afterprint')))

  // ── Labels ──────────────────────────────────────────────────────────────────
  const unnamed = await page.evaluate(() => [...document.querySelectorAll('header button')].filter((b) => !b.textContent.trim() && !b.getAttribute('aria-label')).length)
  check('access: every icon button has a label', unnamed === 0, `${unnamed} unlabelled`)

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('header: no console errors except the expected ones', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
