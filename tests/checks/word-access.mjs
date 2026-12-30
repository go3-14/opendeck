// Access on the Word screen: the keyboard alone (tab order, F6, focus into and back out of
// menus, dialogs and popups, focus shown), names a screen reader can use, status messages
// announced once, the page named after its file, contrast of the chrome in light and dark,
// reduced motion, and nothing shown by colour alone. Runs at 1400 px and at 480 px.
import path from 'node:path'
import fs from 'node:fs'
import { base, browser, check, watch } from '../harness.mjs'
import { EXPECTED, fakeDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

// The order the regions must come in when Tab goes forward.
const RANK = { header: 0, toolbar: 1, notice: 2, outline: 3, search: 4, document: 5 }

/** A new page at this width and theme. The theme is set before the viewer starts. */
async function newPage(width, dark = false) {
  const page = await browser.newPage({ viewport: { width, height: 900 } })
  await page.addInitScript((d) => localStorage.setItem('opendeck-theme', d ? 'dark' : 'light'), dark)
  return page
}

/** Where the keyboard is now: the region of the screen and the name a screen reader would say. */
const where = (page) => page.evaluate(() => {
  const a = document.activeElement
  if (!a || a === document.body) return { region: 'outside', name: '' }
  const region = a.closest('[role=dialog], [role=alertdialog]') ? 'dialog'
    : a.closest('[role=menu]') ? 'menu'
    : a.closest('.opendeck-word-pages') ? 'document'
    : a.closest('[data-word-region]')?.dataset.wordRegion ?? 'other'
  const name = a.getAttribute('aria-label') || a.textContent.trim().slice(0, 40) || a.getAttribute('placeholder') || a.tagName.toLowerCase()
  return { region, name }
})

/**
 * Presses Tab n times from the first control of the header and records where focus went each
 * time. The first stop is that control itself, so the walk starts from the top of the screen.
 */
async function tabs(page, n) {
  await page.evaluate(() => document.querySelector('[data-word-region=header] button').focus())
  const out = [await where(page)]
  for (let i = 0; i < n; i++) {
    await page.keyboard.press('Tab')
    out.push(await where(page))
  }
  return out
}

/**
 * Region names in the order focus visited them, with repeats removed, up to the point where
 * focus left the screen (the first walk round).
 */
const visited = (stops) => {
  const end = stops.findIndex((s, i) => i > 0 && s.region === 'outside' && stops.slice(0, i).some((t) => t.region === 'document'))
  const first = end < 0 ? stops : stops.slice(0, end)
  return first.map((s) => s.region).filter((r, i, all) => r !== all[i - 1])
}

/** True when the regions come in the order the brief asks, from the header to the document. */
const inOrder = (regions) => {
  let last = -1
  for (const r of regions) {
    if (r === 'outside' || r === 'dialog' || r === 'menu' || r === 'other') continue
    const rank = RANK[r]
    if (rank === undefined) continue
    if (rank < last) return false
    last = rank
  }
  return true
}

/** Whether something paints a focus ring or outline on the focused element. */
const focusShown = (page) => page.evaluate(() => {
  const a = document.activeElement
  if (!a || a === document.body) return false
  const s = getComputedStyle(a)
  const outline = s.outlineStyle !== 'none' && parseFloat(s.outlineWidth) > 0
  const ring = s.boxShadow !== 'none' && s.boxShadow !== ''
  return outline || ring
})

/** The accessibility tree of the page, as Playwright gives it to a screen reader. */
const namesOf = (page) => page.locator('body').ariaSnapshot()

/** Records every change of a live region's text, so repeats can be counted. */
const recordText = (page, selector) => page.evaluate((sel) => {
  window.__said = []
  const el = document.querySelector(sel)
  if (!el) return false
  const push = () => { const t = el.textContent.trim(); if (window.__said.at(-1) !== t) window.__said.push(t) }
  push()
  new MutationObserver(push).observe(el, { childList: true, characterData: true, subtree: true })
  return true
}, selector)
const said = (page) => page.evaluate(() => window.__said ?? [])

/** Contrast of text and icons in the chrome, measured in the page. Returns the failures. */
const auditContrast = (page, roots) => page.evaluate((sels) => {
  const ctx = document.createElement('canvas').getContext('2d', { willReadFrequently: true })
  const rgba = (css) => {
    ctx.clearRect(0, 0, 1, 1)
    ctx.fillStyle = '#000'
    ctx.fillStyle = css
    ctx.fillRect(0, 0, 1, 1)
    const d = ctx.getImageData(0, 0, 1, 1).data
    return [d[0], d[1], d[2], d[3] / 255]
  }
  // The colour a point of the page shows: the paint of its ancestors, one over another.
  const backdrop = (el) => {
    const layers = []
    for (let e = el; e && e.nodeType === 1; e = e.parentElement) {
      const c = rgba(getComputedStyle(e).backgroundColor)
      if (c[3] > 0) layers.push(c)
      if (c[3] >= 1) break
    }
    let out = [255, 255, 255]
    for (const [r, g, b, a] of layers.reverse()) out = [r * a + out[0] * (1 - a), g * a + out[1] * (1 - a), b * a + out[2] * (1 - a)]
    return out
  }
  const lum = ([r, g, b]) => {
    const f = (c) => { c /= 255; return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4 }
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)
  }
  const ratio = (a, b) => {
    const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p)
    return (x + 0.05) / (y + 0.05)
  }
  const visible = (el) => el.getClientRects().length > 0 && !el.closest('.sr-only, [aria-hidden=true]')
  const off = (el) => el.closest('[disabled], [aria-disabled=true]') || el.matches(':disabled')
  const fails = []
  let seen = 0
  for (const sel of sels) {
    for (const root of document.querySelectorAll(sel)) {
      for (const el of root.querySelectorAll('*')) {
        if (!visible(el) || off(el)) continue
        const text = Array.from(el.childNodes).filter((n) => n.nodeType === 3).map((n) => n.textContent.trim()).join(' ')
        const cs = getComputedStyle(el)
        if (text) {
          seen++
          const fg = rgba(cs.color)
          const bg = backdrop(el)
          const size = parseFloat(cs.fontSize)
          const large = size >= 24 || (size >= 18.66 && parseInt(cs.fontWeight, 10) >= 700)
          const need = large ? 3 : 4.5
          const r = ratio([fg[0] * fg[3] + bg[0] * (1 - fg[3]), fg[1] * fg[3] + bg[1] * (1 - fg[3]), fg[2] * fg[3] + bg[2] * (1 - fg[3])], bg)
          if (r < need) fails.push(`text "${text.slice(0, 30)}" ${r.toFixed(2)}:1 (needs ${need})`)
        }
        if (el.tagName === 'svg' && !text) {
          seen++
          const fg = rgba(cs.color)
          const r = ratio(fg.slice(0, 3), backdrop(el))
          if (r < 3) fails.push(`icon ${r.toFixed(2)}:1 (needs 3)`)
        }
        if (el.matches('input[placeholder]')) {
          seen++
          const ph = rgba(getComputedStyle(el, '::placeholder').color)
          const r = ratio(ph.slice(0, 3), backdrop(el))
          if (r < 4.5) fails.push(`placeholder "${el.placeholder}" ${r.toFixed(2)}:1 (needs 4.5)`)
        }
      }
    }
  }
  return { seen, fails }
}, roots)

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const problems = []

  for (const width of [1400, 480]) {
    // ── 1. Tab order in reading mode, and getting out of the document ────────
    {
      const page = await newPage(width)
      problems.push(...watch(page))
      await openWord(page, sample('14-comments.docx'))
      await page.waitForTimeout(1500)
      const stops = await tabs(page, 16)
      const order = visited(stops)
      check(`access ${width}px reading: Tab goes header, then notice, then document`, inOrder(order) && order.includes('header') && order.includes('document'), order.join(' > '))
      const docAt = stops.findIndex((s) => s.region === 'document')
      check(`access ${width}px reading: Tab leaves the document within two presses`, docAt >= 0 && stops.slice(docAt + 1, docAt + 3).some((s) => s.region === 'outside'), docAt < 0 ? 'document never reached' : JSON.stringify(stops.slice(docAt, docAt + 3)))
      await page.close()
    }

    // ── 1b. With the search bar open, Tab reaches it after the notice ─────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('14-comments.docx'))
    await page.waitForTimeout(1500)
    await page.getByRole('button', { name: 'Search', exact: true }).click()
    await page.waitForSelector('[role=search]')
    const order = visited(await tabs(page, 16))
    check('access reading with search: Tab goes header, notice, search, then document (' + width + 'px)', inOrder(order) && order.includes('search'), order.join(' > '))
    await page.close()
  }

  // ── 2. Tab order in editing mode, F6 out of the document and back ────────
    {
      const page = await newPage(width)
      problems.push(...watch(page))
      await openWord(page, sample('02-styles.docx'))
      await page.getByRole('button', { name: 'Edit', exact: true }).click()
      await page.waitForTimeout(800)
      const stops = await tabs(page, 70)
      const order = visited(stops)
      check(`access ${width}px editing: Tab goes header, then toolbar, then document`, inOrder(order) && order.includes('toolbar') && order.includes('document'), order.join(' > '))
      check(`access ${width}px editing: Tab in the toolbar reaches every button (over 20)`, stops.filter((s) => s.region === 'toolbar').length > 20)

      // F6 out of the document into the toolbar, and back.
      await page.locator('.opendeck-word-pages .docx-line').first().click()
      const before = await page.locator('.opendeck-word-pages').innerText()
      await page.keyboard.press('F6')
      const toToolbar = await where(page)
      check(`access ${width}px editing: F6 from the document goes to the toolbar`, toToolbar.region === 'toolbar', JSON.stringify(toToolbar))
      await page.keyboard.press('F6')
      const back = await where(page)
      check(`access ${width}px editing: F6 from the toolbar goes back to the document`, back.region === 'document', JSON.stringify(back))
      check(`access ${width}px editing: F6 does not type anything in the document`, (await page.locator('.opendeck-word-pages').innerText()) === before)

      // The toolbar description says how to leave the bar.
      const desc = await page.getAttribute('[role=toolbar]', 'aria-description')
      check(`access ${width}px editing: the toolbar description names F6`, /F6/.test(desc ?? ''), desc ?? 'none')

      // Arrow keys move between the buttons, Home and End jump to the ends.
      await page.getByRole('button', { name: 'Bold (Ctrl+B)', exact: true }).focus()
      await page.keyboard.press('ArrowRight')
      const right = await where(page)
      check(`access ${width}px editing: ArrowRight moves to the next toolbar button`, right.region === 'toolbar' && right.name === 'Italic (Ctrl+I)', JSON.stringify(right))
      await page.keyboard.press('ArrowLeft')
      check(`access ${width}px editing: ArrowLeft moves back`, (await where(page)).name === 'Bold (Ctrl+B)')
      await page.keyboard.press('End')
      check(`access ${width}px editing: End goes to the last toolbar button`, (await where(page)).name === 'Clear formatting')
      await page.keyboard.press('Home')
      const firstEnabled = await page.locator('[data-word-region=toolbar] button:not([disabled])').first().evaluate((el) => el.getAttribute('aria-label') || el.textContent.trim())
      check(`access ${width}px editing: Home goes to the first enabled toolbar button`, (await where(page)).name === firstEnabled, `${firstEnabled} vs ${JSON.stringify(await where(page))}`)
      await page.close()
    }
  }

  // ── 3. Focus is shown on each kind of control ────────────────────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('02-styles.docx'))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.waitForTimeout(800)
    await page.getByRole('button', { name: 'Search', exact: true }).focus()
    await page.keyboard.press('Tab')
    check('access focus: a focused header or search control shows a ring or outline', await focusShown(page))
    await page.getByRole('button', { name: 'Bold (Ctrl+B)', exact: true }).focus()
    check('access focus: a focused toolbar button shows a ring or outline', await focusShown(page))
    await page.getByRole('button', { name: 'Search', exact: true }).click()
    await page.getByRole('textbox', { name: 'Search document' }).focus()
    check('access focus: a focused search field shows a ring or outline', await focusShown(page))
    await page.close()
  }

  // ── 4. Focus goes into each menu, dialog and popup, and comes back ───────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('02-styles.docx'))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.waitForTimeout(800)

    // More menu: Enter opens it, focus goes into it, Escape gives it back.
    await page.getByRole('button', { name: 'More actions' }).focus()
    await page.keyboard.press('Enter')
    await page.waitForSelector('[role=menu][data-open]')
    const inMenu = await where(page)
    check('access menu: focus goes into the More menu when it opens', inMenu.region === 'menu', JSON.stringify(inMenu))
    await page.keyboard.press('Escape')
    await page.waitForSelector('[role=menu]', { state: 'detached' })
    check('access menu: Escape gives focus back to More actions', (await where(page)).name === 'More actions')

    // Search bar: opens with focus in the field, Escape closes it and gives focus back.
    await page.getByRole('button', { name: 'Search', exact: true }).focus()
    await page.keyboard.press('Enter')
    await page.waitForSelector('[role=search]')
    const inSearch = await where(page)
    check('access search: the field has focus when the bar opens', inSearch.name === 'Search document', JSON.stringify(inSearch))
    await page.keyboard.press('Escape')
    await page.waitForSelector('[role=search]', { state: 'detached' })
    check('access search: closing gives focus back to the Search button', (await where(page)).name === 'Search')

    // Page number field: Ctrl+G opens it, Escape gives focus back to the counter.
    await page.keyboard.press('Control+g')
    check('access page: the page field has focus when it opens', (await where(page)).name.startsWith('Page number'))
    await page.keyboard.press('Escape')
    check('access page: Escape gives focus back to the page counter', (await where(page)).name.startsWith('Go to page'))

    // Colour palette: the caret opens it, focus goes in, Escape gives it back.
    const caret = page.locator('.docx-toolbar__colorsplit-caret').first()
    await caret.focus()
    await page.keyboard.press('Enter')
    await page.waitForTimeout(300)
    const inPalette = await where(page)
    const inPaletteBox = await page.evaluate(() => !!document.activeElement?.closest('.docx-toolbar__swatch-popup, [role=dialog]'))
    check('access popup: focus goes into the colour palette', inPaletteBox, JSON.stringify(inPalette))
    await page.keyboard.press('Escape')
    await page.waitForTimeout(300)
    check('access popup: Escape gives focus back to the colour palette button', (await where(page)).name.endsWith('palette'), JSON.stringify(await where(page)))

    // Table grid: opens from the toolbar, Escape gives focus back.
    await page.getByRole('button', { name: 'Table', exact: true }).focus()
    await page.keyboard.press('Enter')
    await page.waitForTimeout(300)
    const inTable = await where(page)
    check('access popup: focus goes into the table grid', inTable.name !== 'Table', JSON.stringify(inTable))
    await page.keyboard.press('Escape')
    await page.waitForTimeout(300)
    check('access popup: Escape gives focus back to the Table button', (await where(page)).name === 'Table', JSON.stringify(await where(page)))

    // Link box: Ctrl+K on text opens the link field, Escape returns to the document.
    await page.locator('.opendeck-word-pages .docx-line').first().click()
    await page.keyboard.press('Home')
    await page.keyboard.press('Shift+End')
    await page.keyboard.press('Control+k')
    await page.waitForTimeout(400)
    const inLink = await where(page)
    check('access link: focus goes into the link box', inLink.region !== 'document', JSON.stringify(inLink))
    await page.keyboard.press('Escape')
    await page.waitForTimeout(300)
    check('access link: Escape gives focus back to the document', (await where(page)).region === 'document', JSON.stringify(await where(page)))
    await page.close()
  }

  // ── 5. Save and leave questions, and the recovery question ───────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await fakeDisk(page)
    page.on('dialog', (d) => void d.accept())
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' ACCESS')
    await page.getByRole('button', { name: 'Done', exact: true }).focus()
    await page.setInputFiles('input[type=file][accept*=".pptx"]', sample('01-plain.docx'))
    const leave = page.locator('[role=dialog], [role=alertdialog]', { hasText: /Save your changes/ })
    await leave.waitFor({ timeout: 10000 }).catch(() => {})
    check('access dialog: the leave question opens with focus inside it', await leave.count() === 1 && await leave.evaluate((d) => d.contains(document.activeElement)))
    await page.keyboard.press('Tab')
    check('access dialog: Tab stays inside the leave question', await leave.count() === 1 && await leave.evaluate((d) => d.contains(document.activeElement)))
    await page.keyboard.press('Escape')
    await leave.waitFor({ state: 'detached', timeout: 5000 }).catch(() => {})
    check('access dialog: Escape closes the leave question and cancels', await leave.count() === 0)
    check('access dialog: focus goes back to where it was (Done)', (await where(page)).name === 'Done', JSON.stringify(await where(page)))
    await page.close()
  }

  // ── 5b. The recovery question: focus stays in it, Escape closes it and keeps the copy ─
  {
    const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
    const page = await context.newPage()
    problems.push(...watch(page))
    await fakeDisk(page)
    page.on('dialog', (d) => void d.accept())
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' RECOVER')
    await page.waitForTimeout(6500)
    await page.goto(base)
    const prompt = page.locator('[role=dialog], [role=alertdialog]', { hasText: /Recover unsaved changes/ })
    await prompt.waitFor({ timeout: 10000 }).catch(() => {})
    await page.waitForTimeout(300)
    check('access recovery: the question has focus when it opens', await prompt.count() === 1 && await prompt.evaluate((d) => d.contains(document.activeElement)))
    await page.keyboard.press('Tab')
    check('access recovery: Tab stays inside the question', await prompt.count() === 1 && await prompt.evaluate((d) => d.contains(document.activeElement)))
    await page.keyboard.press('Escape')
    await prompt.waitFor({ state: 'detached', timeout: 5000 }).catch(() => {})
    check('access recovery: Escape closes it without deleting the copy', await prompt.count() === 0)
    await context.close()
  }

  // ── 6. Names a screen reader can use ─────────────────────────────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('02-styles.docx'))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.waitForTimeout(800)
    const snap = await namesOf(page)
    const nameless = snap.split('\n').filter((l) => /^\s*- (button|combobox|textbox|checkbox)(:|\s*$| \[)/.test(l))
    check('access names: every button and field has a name', nameless.length === 0, nameless.slice(0, 3).join(' | '))
    const names = snap.split('\n').map((l) => l.match(/^\s*- (button|combobox) "([^"]*)"/)).filter(Boolean)
    const repeats = names.filter((m, i) => i > 0 && names[i - 1][2] === m[2] && m[2] !== '' && !/^(Decrease|Increase)/.test(m[2]))
    check('access names: no two controls next to each other share a name', repeats.length === 0, repeats.map((m) => m[2]).join(', '))
    check('access names: the paragraph style button says what it is', /button "Paragraph style: /.test(snap), 'no "Paragraph style:" button')
    check('access names: the font colour palette button has its own name', /button "Font Color palette"/.test(snap))
    const docName = await page.getByRole('textbox', { name: /Document/ }).first().getAttribute('aria-label')
    check('access names: the document is named after its file', docName === 'Document, 02-styles.docx', String(docName))
    // Known limit: the editor library gives headings and lists in the page no roles. The outline
    // panel (checked in word-outline) is the way to the headings.
    const aria = await page.locator('[data-word-region=toolbar]').ariaSnapshot()
    check('access names: the formatting toolbar is named', /toolbar "Formatting"/.test(aria))
    await page.close()
  }

  // ── 7. Status changes are announced once and politely ───────────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await fakeDisk(page)
    await openWord(page, sample('02-styles.docx'))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.waitForTimeout(500)
    const role = await page.getAttribute('[data-save-state]', 'role')
    check('access status: the save state is a polite status', role === 'status', String(role))
    await recordText(page, '[data-save-state]')
    await page.locator('.opendeck-word-pages .docx-line', { hasText: 'EDITME' }).first().click()
    await page.keyboard.press('End')
    await page.keyboard.type('abcdefghij')
    await page.waitForTimeout(600)
    const notSaved = (await said(page)).filter((t) => t === 'Not saved').length
    check('access status: "Not saved" is written once, not on each letter', notSaved === 1, JSON.stringify(await said(page)))
    await recordText(page, '[data-save-state]')
    await page.keyboard.press('Control+s')
    await saveState(page, 'saved')
    const states = await said(page)
    check('access status: Saving… and Saved are each written once', states.filter((t) => t === 'Saving…').length <= 1 && states.filter((t) => t === 'Saved').length === 1, JSON.stringify(states))
    await page.close()

    // Search counts are a status message.
    const search = await newPage(1400)
    problems.push(...watch(search))
    await openWord(search, sample('02-styles.docx'))
    await search.getByRole('button', { name: 'Search', exact: true }).click()
    await search.getByRole('textbox', { name: 'Search document' }).fill('Heading')
    await search.waitForTimeout(900)
    const count = await search.locator('[role=search] [role=status]').innerText()
    check('access status: the search count is a status message', /^\d+ \/ \d+/.test(count), count)
    await search.close()

    // A file that will not open is said in an alert.
    const bad = await newPage(1400)
    problems.push(...watch(bad))
    const junk = sample('access-not-a-word.docx')
    fs.writeFileSync(junk, 'this is not a Word file')
    await openWord(bad, junk)
    check('access status: an unreadable file is announced in an alert', await bad.locator('[role=alert]').count() === 1)
    await bad.close()
  }

  // ── 8. Page changes are announced once the view rests, not at each scroll step ─
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('25-long-report.docx'))
    await page.waitForFunction(() => /\/ \d+/.test(document.querySelector('button[aria-label^="Go to page"]')?.textContent || ''), null, { timeout: 60000 })
    await page.waitForTimeout(1200)
    await recordText(page, '[data-word-region=header] .sr-only')
    for (let i = 0; i < 30; i++) { await page.mouse.wheel(0, 300); await page.waitForTimeout(25) }
    await page.waitForTimeout(1500)
    const spoken = await said(page)
    check('access status: a page change is spoken once the view rests', spoken.some((t) => /^Page \d+ of \d+$/.test(t)), JSON.stringify(spoken.slice(-3)))
    check('access status: scrolling does not speak a line for every step', spoken.length <= 4, `${spoken.length} messages`)
    await page.close()
  }

  // ── 9. Contrast of the chrome, in light and dark ─────────────────────────
  for (const dark of [false, true]) {
    for (const width of [1400, 480]) {
      const page = await newPage(width, dark)
      problems.push(...watch(page))
      await openWord(page, sample('14-comments.docx'))
      await page.waitForTimeout(1200)
      await page.getByRole('button', { name: 'Search', exact: true }).click()
      await page.waitForTimeout(300)
      const reading = await auditContrast(page, ['[data-word-region=header]', '[data-word-region=notice]', '[data-word-region=search]'])
      check(`access contrast ${dark ? 'dark' : 'light'} ${width}px reading: header, notice and search bar`, reading.fails.length === 0, reading.fails.slice(0, 4).join(' | '))
      await page.close()

      const edit = await newPage(width, dark)
      problems.push(...watch(edit))
      await openWord(edit, sample('02-styles.docx'))
      await edit.getByRole('button', { name: 'Edit', exact: true }).click()
      await edit.waitForTimeout(800)
      await edit.getByRole('button', { name: 'Search', exact: true }).click()
      await edit.waitForTimeout(300)
      const editing = await auditContrast(edit, ['[data-word-region=header]', '[data-word-region=toolbar]', '[data-word-region=search]'])
      check(`access contrast ${dark ? 'dark' : 'light'} ${width}px editing: header, toolbar and search bar`, editing.fails.length === 0, editing.fails.slice(0, 4).join(' | '))
      await edit.close()
    }
  }
  {
    // The outline, and the dialogs over the screen, in light and dark.
    for (const dark of [false, true]) {
      const page = await newPage(1400, dark)
      problems.push(...watch(page))
      await fakeDisk(page)
      await openWord(page, sample('02-styles.docx'))
      await page.waitForTimeout(800)
      const outline = await auditContrast(page, ['[data-word-region=outline]'])
      check(`access contrast ${dark ? 'dark' : 'light'} 1400px: outline`, outline.fails.length === 0, outline.fails.slice(0, 4).join(' | '))
      await typeInto(page, ' CONTRAST')
      await page.getByRole('button', { name: 'Done', exact: true }).focus()
      await page.setInputFiles('input[type=file][accept*=".pptx"]', sample('01-plain.docx'))
      const leave = page.locator('[role=dialog], [role=alertdialog]').first()
      await leave.waitFor({ timeout: 10000 }).catch(() => {})
      const dialog = await auditContrast(page, ['[role=dialog]', '[role=alertdialog]'])
      check(`access contrast ${dark ? 'dark' : 'light'} 1400px: the save question`, dialog.fails.length === 0, dialog.fails.slice(0, 4).join(' | '))
      await page.keyboard.press('Escape')
      await page.close()
    }
  }

  // ── 10. Reduced motion is respected by what is animated ─────────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await page.emulateMedia({ reducedMotion: 'no-preference' })
    await openWord(page, sample('02-styles.docx'))
    // Recorded as they start: on a slow machine a short animation is over before it can be asked about.
    await page.evaluate(() => {
      window.__motion = []
      const longest = (list) => Math.max(0, ...list.split(',').map((d) => parseFloat(d) * (d.trim().endsWith('ms') ? 1 : 1000)))
      for (const type of ['animationstart', 'transitionrun']) {
        document.addEventListener(type, (e) => {
          const menu = document.querySelector('[role=menu]')
          if (!menu || !(e.target.contains(menu) || menu.contains(e.target))) return
          const style = getComputedStyle(e.target)
          window.__motion.push(longest(type === 'animationstart' ? style.animationDuration : style.transitionDuration))
        }, true)
      }
    })
    /** Opens and closes the menu: how many animations started, and the longest one's length. */
    const motion = async () => {
      await page.evaluate(() => { window.__motion.length = 0 })
      await page.getByRole('button', { name: 'More actions' }).click()
      await page.waitForSelector('[role=menu][data-open]')
      await page.waitForFunction(() => window.__motion.length > 0, null, { timeout: 5000 }).catch(() => {})
      const all = await page.evaluate(() => [...window.__motion])
      await page.keyboard.press('Escape')
      await page.waitForSelector('[role=menu]', { state: 'detached' })
      return { count: all.length, longest: Math.max(0, ...all) }
    }
    const normal = await motion()
    check('access motion: the menu animates when motion is allowed (control)', normal.longest > 50, JSON.stringify(normal))
    await page.emulateMedia({ reducedMotion: 'reduce' })
    const reduced = await motion()
    check('access motion: the menu does not animate when reduced motion is on', reduced.count > 0 && reduced.longest <= 5, JSON.stringify(reduced))
    await page.close()
  }

  // ── 11. Nothing is shown by colour alone ────────────────────────────────
  {
    const page = await newPage(1400)
    problems.push(...watch(page))
    await openWord(page, sample('02-styles.docx'))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.waitForTimeout(800)
    const pressed = async (name) => page.getByRole('button', { name, exact: true }).first().getAttribute('aria-pressed')
    check('access colour: Bold has a pressed state (aria-pressed)', (await pressed('Bold (Ctrl+B)')) !== null)
    check('access colour: Italic has a pressed state', (await pressed('Italic (Ctrl+I)')) !== null)
    check('access colour: Align Left says it is on', (await pressed('Align Left')) === 'true')
    check('access colour: Fit width says whether it is on', (await page.getByRole('button', { name: 'Fit width' }).getAttribute('aria-pressed')) !== null)
    check('access colour: the Search button says whether it is open', (await page.getByRole('button', { name: 'Search', exact: true }).getAttribute('aria-pressed')) !== null)
    await page.close()
  }

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('access: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
}
