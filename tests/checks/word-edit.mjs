// Editing in the Word viewer: the toolbar, the popups, paste, replace and the keyboard. Each
// edit is checked in the XML the editor would save, and undo must bring back the original part.
// The editor is found through React, as tests/checks/word-damage.mjs does.
import fs from 'node:fs'
import path from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import { browser, check, origin, watch, work } from '../harness.mjs'
import { damage, xmlText } from '../word/damage.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

// A 1 x 1 transparent PNG.
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

/** The bytes the open editor would write. */
async function save(page) {
  const base64 = await page.evaluate(async () => {
    const element = document.querySelector('.opendeck-word-pages')
    let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
    const canSave = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.load === 'function'
    let editor = null
    for (; fiber && !editor; fiber = fiber.return) {
      const value = fiber.memoizedProps?.value
      if (canSave(value)) editor = value
      else if (value && typeof value === 'object') editor = Object.values(value).find(canSave) ?? null
      for (let hook = fiber.memoizedState; hook && !editor && typeof hook === 'object'; hook = hook.next) {
        if (canSave(hook.memoizedState)) editor = hook.memoizedState
        else if (canSave(hook.memoizedState?.current)) editor = hook.memoizedState.current
      }
    }
    if (!editor) return null
    const bytes = new Uint8Array(await editor.save())
    let text = ''
    for (let i = 0; i < bytes.length; i += 32768) text += String.fromCharCode(...bytes.subarray(i, i + 32768))
    return btoa(text)
  })
  return base64 && Buffer.from(base64, 'base64')
}

const part = (bytes, name) => {
  const files = unzipSync(bytes)
  return files[name] ? strFromU8(files[name]) : ''
}
const count = (text, re) => (text.match(re) || []).length
const paragraphs = (bytes) => count(part(bytes, 'word/document.xml'), /<w:p[ >]/g)
const bold = (bytes) => count(xmlText(bytes), /<w:b\/>|<w:b w:val="(?:1|true)"\/>/g)
/** The text of each table cell in the saved document, in order. */
const cells = (bytes) => [...part(bytes, 'word/document.xml').matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)]
  .map((m) => [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''))

/** The text on the open pages, as one line. */
const pageText = (page) => page.evaluate(() => document.querySelector('.opendeck-word-pages').textContent)

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const pngPath = path.join(work, 'picture.png')
  fs.writeFileSync(pngPath, Buffer.from(PNG, 'base64'))

  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin })
  const page = await context.newPage()
  const problems = watch(page)
  // Any request that does not stay on the viewer's own origin is a failure.
  const outside = []
  page.on('request', (r) => {
    const url = r.url()
    if (!url.startsWith(origin) && !url.startsWith('data:') && !url.startsWith('blob:')) outside.push(url)
  })
  // Every toolbar and popup text seen during the run, for the scan of forbidden words.
  const seenText = []
  const noteMenus = () => page.evaluate(() => [
    ...document.querySelectorAll('[role=toolbar][aria-label=Formatting], [role=listbox], [role=dialog], [role=grid]'),
  ].map((e) => e.innerText || e.getAttribute('aria-label') || '').join('\n')).then((t) => seenText.push(t))

  // The state the open document starts from, as the editor saves it. Undo must return to it.
  let start = null
  const open = async (name) => {
    await openWord(page, sample(name))
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
    await page.waitForTimeout(400)
    start = await save(page)
    return name
  }
  /** Presses Undo. False, without pressing anything, when the editor has nothing to undo. */
  const undo = async () => {
    const button = page.getByRole('button', { name: /^Undo/ })
    if (await button.isDisabled()) return false
    await button.click()
    return true
  }
  /** Whether the document, as saved now, differs from `base`. */
  const differs = async (base) => {
    // Undo leaves the definition of a list and the address of a link behind, for Redo. They
    // are unused, and fine, only when the text itself is back to what it was.
    const found = damage(base, await save(page))
    if (found.some((d) => d.startsWith('word/document.xml:'))) return found
    return found.filter((d) => !/numbering.*(gained|part added)|^\[Content_Types\]\.xml: gained .*numbering|^word\/_rels\/document\.xml\.rels: gained .*(relationships\/hyperlink|relationships\/numbering)/.test(d))
  }
  /** Puts the selection on the whole EDITME line. */
  const selectLine = async (text = 'EDITME') => {
    const line = page.locator('.opendeck-word-pages .docx-line', { hasText: text }).first()
    await line.click()
    await page.keyboard.press('Home')
    await page.keyboard.press('Shift+End')
  }
  const endOfLine = async (text = 'EDITME') => {
    await page.locator('.opendeck-word-pages .docx-line', { hasText: text }).first().click()
    await page.keyboard.press('End')
  }

  // ── Toolbar: formatting, each undone ───────────────────────────────────────
  await open('01-plain.docx')
  /**
   * Runs one edit on the EDITME line: it must change the file, and undo must bring back the
   * state from before it. If undo cannot run, the file is opened again so later checks start clean.
   */
  const edit = async (label, act, { select = true, file = '01-plain.docx', verify = null } = {}) => {
    if (select) await selectLine()
    const base = await save(page)
    await act()
    await page.waitForTimeout(300)
    const found = await differs(base)
    check(`word edit: ${label} changes the document`, found.length > 0, found.slice(0, 2).join('; '))
    if (verify) verify(await save(page))
    const undone = await undo()
    await page.waitForTimeout(300)
    const left = undone ? await differs(base) : ['undo is disabled, so there is nothing to undo']
    check(`word edit: undo after ${label} brings back the original`, left.length === 0, left.slice(0, 2).join('; '))
    if (left.length) await open(file)
  }
  /** Undo until the document is back to `base`, for an action that the editor records in several steps. */
  const undoAll = async (base, max = 12) => {
    let steps = 0
    while (steps < max && await undo()) {
      steps++
      await page.waitForTimeout(250)
      if (!(await differs(base)).length) break
    }
    return { steps, left: await differs(base) }
  }

  await edit('bold', () => page.getByRole('button', { name: 'Bold (Ctrl+B)' }).click())
  await edit('italic', () => page.getByRole('button', { name: 'Italic (Ctrl+I)' }).click())
  await edit('underline', () => page.getByRole('button', { name: 'Underline (Ctrl+U)' }).click())
  await edit('paragraph style', async () => {
    await page.locator('.docx-toolbar__style-trigger').click()
    await page.getByRole('option', { name: 'Heading 2', exact: true }).click()
  })
  await edit('font', async () => {
    await page.getByRole('button', { name: /Select font family/ }).click()
    await page.getByRole('listbox').getByText('Arial', { exact: true }).click()
  })
  await edit('font size', () => page.getByRole('button', { name: 'Increase font size' }).click())
  await edit('text colour', async () => {
    await page.locator('.docx-toolbar__colorsplit-caret').first().click()
    await page.getByRole('dialog', { name: 'Font Color' }).locator('[data-value="FF0000"]').first().click()
  })
  await edit('highlight', () => page.getByRole('button', { name: 'Text Highlight Color' }).first().click())
  await edit('align centre', () => page.getByRole('button', { name: 'Center', exact: true }).click())
  await edit('align right', () => page.getByRole('button', { name: 'Align Right' }).click())
  await edit('align justify', () => page.getByRole('button', { name: 'Justify', exact: true }).click())
  await edit('bullet list', () => page.getByRole('button', { name: 'Bullet List' }).click())
  await edit('numbered list', () => page.getByRole('button', { name: 'Numbered List' }).click())
  await edit('indent', () => page.getByRole('button', { name: 'Increase Indent' }).click())

  // Outdent needs an indented paragraph: indent, keep it, then outdent and undo that one step.
  await selectLine()
  await page.getByRole('button', { name: 'Increase Indent' }).click()
  await page.waitForTimeout(300)
  const indented = await save(page)
  await selectLine()
  await page.getByRole('button', { name: 'Decrease Indent' }).click()
  await page.waitForTimeout(300)
  const outdented = await save(page)
  check('word edit: outdent changes an indented paragraph', damage(indented, outdented).length > 0)
  await undo()
  await undo()
  await page.waitForTimeout(300)
  check('word edit: undo after indent and outdent brings back the original', (await differs(start)).length === 0)
  await noteMenus()

  // ── Toolbar: insertions, each undone ───────────────────────────────────────
  await edit('page break', async () => {
    await endOfLine()
    await page.getByRole('button', { name: 'Page break' }).click()
  }, { select: false })

  await selectLine()
  const linkBase = await save(page)
  await page.getByRole('button', { name: 'Insert link (Ctrl+K)' }).click()
  await page.getByPlaceholder('https://example.com').fill('https://example.com/opendeck')
  await page.getByRole('button', { name: 'Apply', exact: true }).click()
  await page.waitForTimeout(400)
  const linked = await save(page)
  check('word edit: the link address is stored', part(linked, 'word/_rels/document.xml.rels').includes('https://example.com/opendeck'))
  check('word edit: the link wraps the text it was made from', /<w:hyperlink[\s\S]*?EDITME/.test(part(linked, 'word/document.xml')))
  const linkUndone = await undo()
  await page.waitForTimeout(300)
  const linkLeft = linkUndone ? await differs(linkBase) : ['undo is disabled, so there is nothing to undo']
  check('word edit: undo after link brings back the original', linkLeft.length === 0, linkLeft.slice(0, 2).join('; '))
  if (linkLeft.length) await open('01-plain.docx')
  await noteMenus()

  // The same with Ctrl+K.
  await selectLine()
  await page.keyboard.press('Control+k')
  await page.getByPlaceholder('https://example.com').fill('https://example.com/key')
  await page.keyboard.press('Enter')
  await page.waitForTimeout(400)
  check('word edit: Ctrl+K links a whole selected line', /<w:hyperlink[\s\S]*?EDITME/.test(part(await save(page), 'word/document.xml')))
  await undo()

  await edit('picture', async () => {
    await endOfLine()
    const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.getByRole('button', { name: 'Image', exact: true }).click()])
    await chooser.setFiles(pngPath)
  }, {
    select: false,
    verify: (bytes) => check('word edit: the picture bytes are in word/media/', !!bytes && Object.keys(unzipSync(bytes)).some((n) => n.startsWith('word/media/'))),
  })

  // Table: 3 columns by 2 rows, then typing and Tab through the cells.
  await endOfLine()
  await page.getByRole('button', { name: 'Table', exact: true }).click()
  await page.getByRole('gridcell', { name: '3 × 2', exact: true }).click()
  await page.waitForTimeout(400)
  const withTable = await save(page)
  check('word edit: a 3 x 2 table is inserted', withTable && count(part(withTable, 'word/document.xml'), /<w:tc>/g) === 6, withTable ? `cells ${count(part(withTable, 'word/document.xml'), /<w:tc>/g)}` : 'no bytes')
  await page.keyboard.type('CellOne')
  await page.keyboard.press('Tab')
  await page.keyboard.type('CellTwo')
  await page.waitForTimeout(500)
  const typed = await save(page)
  const table = cells(typed)
  const first = table.findIndex((c) => c.includes('CellOne'))
  check('word edit: typing in a cell stays in that cell, and Tab moves to the next', first >= 0 && table[first + 1]?.includes('CellTwo'), JSON.stringify(table.slice(0, 6)))
  const tableUndo = await undoAll(start)
  check('word edit: undo after the table and typing brings back the original', tableUndo.left.length === 0, `${tableUndo.steps} undo steps, ${tableUndo.left.slice(0, 2).join('; ')}`)
  if (tableUndo.left.length) await open('01-plain.docx')
  await noteMenus()

  // ── Paste ──────────────────────────────────────────────────────────────────
  // A real paste event with a clipboard of our own, sent to the element that has the caret.
  const paste = (data) => page.evaluate((d) => {
    const transfer = new DataTransfer()
    for (const [type, value] of Object.entries(d.text || {})) transfer.setData(type, value)
    if (d.png) transfer.items.add(new File([Uint8Array.from(atob(d.png), (c) => c.charCodeAt(0))], 'pasted.png', { type: 'image/png' }))
    document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: transfer, bubbles: true, cancelable: true }))
  }, data)

  await open('01-plain.docx')
  await endOfLine()
  await paste({ text: { 'text/plain': 'Pasted plain words' } })
  await page.waitForTimeout(400)
  check('word paste: plain text goes into the document', (await pageText(page)).includes('Pasted plain words'))
  await undo()
  await page.waitForTimeout(300)
  check('word paste: undo after plain text brings back the original', (await differs(start)).length === 0)

  await endOfLine()
  const htmlWeb = '<h1>Pasted heading</h1><p>Some <b>bold words</b> and a <a href="https://example.com/pasted">link</a>.</p>'
    + '<ul><li>First item</li><li>Second item</li></ul><table><tr><td>Cell A</td><td>Cell B</td></tr></table>'
  await paste({ text: { 'text/html': htmlWeb, 'text/plain': 'Pasted heading Some bold words' } })
  await page.waitForTimeout(600)
  const pastedWeb = await save(page)
  const webXml = pastedWeb ? xmlText(pastedWeb) : ''
  check('word paste: web HTML keeps its heading', /Pasted heading/.test(webXml) && /Heading1|heading 1/i.test(webXml))
  check('word paste: web HTML keeps bold text', /<w:b\/>[\s\S]{0,200}bold words|bold words[\s\S]{0,200}<\/w:t>/.test(part(pastedWeb, 'word/document.xml')) && bold(pastedWeb) > bold(start))
  check('word paste: web HTML keeps the list', /First item/.test(webXml) && /<w:numPr>/.test(part(pastedWeb, 'word/document.xml')))
  check('word paste: web HTML keeps the link', part(pastedWeb, 'word/_rels/document.xml.rels').includes('https://example.com/pasted'))
  check('word paste: web HTML keeps the table', cells(pastedWeb).some((c) => c.includes('Cell A')) && cells(pastedWeb).some((c) => c.includes('Cell B')))
  const htmlUndo = await undoAll(start)
  check('word paste: undo after web HTML brings back the original', htmlUndo.left.length === 0, `${htmlUndo.steps} undo steps, ${htmlUndo.left.slice(0, 2).join('; ')}`)
  if (htmlUndo.left.length) await open('01-plain.docx')

  // Hostile HTML: nothing in it may run, and nothing may be fetched from another origin.
  await endOfLine()
  const hostile = '<p>Safe text</p><script>window.__ran = "script"</script>'
    + '<img src="x" onerror="window.__ran = \'onerror\'"><img src="https://tracker.example.test/p.png">'
  const beforeOutside = outside.length
  await paste({ text: { 'text/html': hostile, 'text/plain': 'Safe text' } })
  await page.waitForTimeout(800)
  const ran = await page.evaluate(() => window.__ran ?? null)
  check('word paste: script and onerror in pasted HTML do not run', ran === null, `ran: ${ran}`)
  check('word paste: pasted HTML does not fetch another origin', outside.length === beforeOutside, outside.slice(beforeOutside, beforeOutside + 2).join(' '))
  check('word paste: the safe text of hostile HTML is kept', (await pageText(page)).includes('Safe text'))
  await undo()
  await page.waitForTimeout(300)

  // A picture from the clipboard.
  await endOfLine()
  await paste({ png: PNG })
  await page.waitForTimeout(800)
  const pastedPicture = await save(page)
  check('word paste: a clipboard picture is stored in word/media/', pastedPicture && Object.keys(unzipSync(pastedPicture)).some((n) => n.startsWith('word/media/')))
  const pictureUndo = await undoAll(start)
  check('word paste: undo after a clipboard picture brings back the original', pictureUndo.left.length === 0, `${pictureUndo.steps} undo steps, ${pictureUndo.left.slice(0, 2).join('; ')}`)
  if (pictureUndo.left.length) await open('01-plain.docx')

  // Copy inside the document, paste somewhere else: the bold stays.
  await selectLine()
  await page.keyboard.press('Control+b')
  await page.waitForTimeout(300)
  const boldBefore = bold(await save(page))
  await selectLine()
  await page.keyboard.press('Control+c')
  await page.waitForTimeout(200)
  await endOfLine()
  await page.keyboard.press('Enter')
  await page.keyboard.press('Control+v')
  await page.waitForTimeout(600)
  const copied = await save(page)
  check('word paste: copy inside the document and paste elsewhere keeps the bold', bold(copied) > boldBefore, `bold runs ${boldBefore} -> ${bold(copied)}`)
  const copyUndo = await undoAll(start)
  check('word paste: undo after copy and paste brings back the original', copyUndo.left.length === 0, `${copyUndo.steps} undo steps, ${copyUndo.left.slice(0, 2).join('; ')}`)
  if (copyUndo.left.length) await open('01-plain.docx')

  // ── Done, Edit again ───────────────────────────────────────────────────────
  await endOfLine()
  await page.keyboard.type(' ONE')
  await page.getByRole('button', { name: 'Done', exact: true }).click()
  await page.getByRole('button', { name: 'Edit', exact: true }).click()
  await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
  await page.waitForTimeout(400)
  await endOfLine()
  await page.keyboard.type(' TWO')
  await page.waitForTimeout(1200)
  await page.keyboard.type(' THREE')
  await page.waitForTimeout(400)
  const text = await pageText(page)
  check('word edit: typing still works after Done and Edit again', text.includes('ONE') && text.includes('TWO') && text.includes('THREE'))
  await undo()
  await page.waitForTimeout(300)
  const afterUndo = await pageText(page)
  check('word edit: undo still works after Done and Edit again', !afterUndo.includes('THREE') && afterUndo.includes('TWO'), afterUndo.slice(-80))
  const doneUndo = await undoAll(start)
  check('word edit: undo after Done and Edit again reaches the original', doneUndo.left.length === 0, `${doneUndo.steps} more undo steps, ${doneUndo.left.slice(0, 2).join('; ')}`)

  // ── Replace ────────────────────────────────────────────────────────────────
  await open('01-plain.docx')
  await endOfLine()
  await page.keyboard.type(' alpha beta alpha')
  await page.waitForTimeout(500)
  const replaceBase = await save(page)
  await page.getByRole('button', { name: 'Search', exact: true }).click()
  await page.getByPlaceholder('Search document').fill('alpha')
  await page.getByPlaceholder('Replace with').fill('gamma')
  await page.waitForTimeout(700)
  const countOf = async (word) => (await pageText(page)).split(word).length - 1
  await page.getByRole('button', { name: 'Replace', exact: true }).click()
  await page.getByRole('button', { name: 'Replace', exact: true }).click()
  await page.waitForTimeout(500)
  check('word replace: Replace changes one match (two presses: select, then replace)', await countOf('alpha') === 1 && await countOf('gamma') === 1, `alpha ${await countOf('alpha')}, gamma ${await countOf('gamma')}`)
  await page.getByRole('button', { name: 'Replace all', exact: true }).click()
  await page.waitForTimeout(500)
  check('word replace: Replace all changes every match', await countOf('alpha') === 0 && await countOf('gamma') === 2, `alpha ${await countOf('alpha')}, gamma ${await countOf('gamma')}`)
  await undo()
  await page.waitForTimeout(300)
  check('word replace: undo after Replace all brings the matches back', await countOf('alpha') >= 1, `alpha ${await countOf('alpha')}`)
  check('word replace: the bar starts from the same text', replaceBase && damage(start, replaceBase).length > 0)
  await page.keyboard.press('Escape')
  await noteMenus()

  // ── Keyboard ───────────────────────────────────────────────────────────────
  await open('01-plain.docx')
  await selectLine()
  await page.keyboard.press('Control+b')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+B makes the selection bold', (await differs(start)).length > 0)
  await page.keyboard.press('Control+z')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+Z undoes it', (await differs(start)).length === 0)
  await page.keyboard.press('Control+y')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+Y redoes it', (await differs(start)).length > 0)
  await page.keyboard.press('Control+z')
  await page.waitForTimeout(300)
  await page.keyboard.press('Control+Shift+z')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+Shift+Z redoes it', (await differs(start)).length > 0)
  await page.keyboard.press('Control+z')
  await page.waitForTimeout(300)

  await selectLine()
  await page.keyboard.press('Control+i')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+I makes the selection italic', (await differs(start)).length > 0)
  await page.keyboard.press('Control+z')
  await selectLine()
  await page.keyboard.press('Control+u')
  await page.waitForTimeout(300)
  check('word keys: Ctrl+U underlines the selection', (await differs(start)).length > 0)
  await page.keyboard.press('Control+z')
  await page.waitForTimeout(300)
  check('word keys: undo after the shortcuts brings back the original', (await differs(start)).length === 0)

  await endOfLine()
  const beforeEnter = paragraphs(await save(page))
  await page.keyboard.press('Enter')
  await page.waitForTimeout(300)
  const afterEnter = paragraphs(await save(page))
  check('word keys: Enter starts a new paragraph', afterEnter === beforeEnter + 1, `${beforeEnter} -> ${afterEnter}`)
  await page.keyboard.press('Backspace')
  await page.waitForTimeout(300)
  check('word keys: Backspace over the paragraph end joins the paragraphs again', paragraphs(await save(page)) === beforeEnter)

  // Tab in a list makes the item a level deeper instead of inserting a tab character.
  await open('01-plain.docx')
  await selectLine()
  await page.getByRole('button', { name: 'Bullet List' }).click()
  await page.waitForTimeout(300)
  const bulleted = await save(page)
  await page.locator('.opendeck-word-pages .docx-line', { hasText: 'EDITME' }).first().click()
  await page.keyboard.press('Home')
  await page.keyboard.press('Tab')
  await page.waitForTimeout(300)
  const tabbed = await save(page)
  const levels = (b) => count(part(b, 'word/document.xml'), /<w:ilvl w:val="1"\/>/g)
  const tabChars = (b) => count(part(b, 'word/document.xml'), /<w:tab\/>/g)
  check('word keys: Tab in a list makes the item a level deeper', levels(tabbed) > levels(bulleted), `level 1 items ${levels(bulleted)} -> ${levels(tabbed)}`)
  check('word keys: Tab in a list does not insert a tab character', tabChars(tabbed) === tabChars(bulleted), `tab characters ${tabChars(bulleted)} -> ${tabChars(tabbed)}`)
  await noteMenus()

  // ── Scan: no forbidden words in the toolbar or menus ───────────────────────
  // Open every popup the toolbar has, so its text is in the scan too.
  await open('01-plain.docx')
  await selectLine()
  for (const open of [
    () => page.locator('.docx-toolbar__style-trigger').click(),
    () => page.getByRole('button', { name: /Select font family/ }).click(),
    () => page.locator('.docx-toolbar__colorsplit-caret').first().click(),
    () => page.getByRole('button', { name: 'Table', exact: true }).click(),
    () => page.getByRole('button', { name: 'Insert link (Ctrl+K)' }).click(),
  ]) {
    await open()
    await page.waitForTimeout(300)
    await noteMenus()
    await page.keyboard.press('Escape')
    await page.waitForTimeout(200)
    await selectLine()
  }
  const forbidden = /comment|suggest|track|revision|compare|spell|export|pdf|upgrade|licen[cs]e|editing mode|review|file/i
  const hits = seenText.join('\n').split('\n').filter((line) => forbidden.test(line))
  check('word edit: no comments, tracking, review, export or upgrade text in the toolbar and menus', hits.length === 0, [...new Set(hits)].slice(0, 5).join(' | '))

  // ── Network and console ────────────────────────────────────────────────────
  check('word edit: no request to another origin during the editing checks', outside.length === 0, [...new Set(outside)].slice(0, 3).join(' '))
  // Shift+End selects to the end of the line's own paragraph. It must not take the paragraph's
  // end with it (typing would join two paragraphs) or, in a table, the whole cell.
  for (const [file, where, kept] of [
    ['01-plain.docx', 'EDITME', 'EDITME'],
    ['04-tables.docx', 'Inner B2', 'Inner'],
    ['23-resume.docx', 'project repository', 'Ada Lovelace'],
  ]) {
    await open(file)
    const line = page.locator('.opendeck-word-pages .docx-line', { hasText: where }).first()
    await line.click()
    await page.keyboard.press('End')
    for (let i = 0; i < 2; i++) await page.keyboard.press('ArrowLeft')
    await page.keyboard.press('Shift+End')
    await page.keyboard.type('Q')
    await page.waitForTimeout(400)
    const now = await save(page)
    check(`word keys: Shift+End and a letter in ${file} replaces only the end of the line`,
      paragraphs(now) === paragraphs(start) && (await pageText(page)).includes(kept) && Math.abs(xmlText(now).length - xmlText(start).length) < 400,
      `${paragraphs(start)} paragraphs before, ${paragraphs(now)} after`)
  }

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('word edit: no console errors except the expected ones', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))

  await context.close()
}
