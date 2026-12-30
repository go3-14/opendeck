// Editing forms, tables, text boxes, tabs, the resume and pictures in the Word viewer, through
// the mouse and the keyboard. Each change is checked in the file Ctrl+S writes, then undo must
// bring back the state from before it, and nothing else in the file may have changed.
import fs from 'node:fs'
import path from 'node:path'
import { strFromU8, unzipSync, zipSync } from 'fflate'
import { browser, check, watch, work } from '../harness.mjs'
import { damage } from '../word/damage.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, saveState, wordSamples } from '../word/open.mjs'

const docXml = (bytes) => strFromU8(unzipSync(bytes)['word/document.xml'])
/** Lines the library rewrites on any save or undo, and that mean nothing to the document. */
const NOISE = /numbering.*(gained|part added)|^\[Content_Types\]\.xml: gained .*numbering|^word\/_rels\/document\.xml\.rels: gained .*(relationships\/hyperlink|relationships\/numbering)|(rsid|paraId|textId)/

/** The bytes the open editor would write, read through the editor object (as word-edit does). */
async function current(page) {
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

/** Ctrl+S, then the file the pretend disk holds. Null when the save did not finish. */
async function saved(page) {
  await page.keyboard.press('Control+s')
  if (!(await saveState(page, 'saved'))) return null
  return onDisk(page, 'saved.docx')
}

/** The screen box of the text `word` (its start, end or middle), on the open pages. */
async function boxOf(page, word, edge = 'mid', exact = false) {
  return page.evaluate(([w, e, whole]) => {
    // Text boxes are drawn in a layer beside the pages, so the search covers the whole document.
    const run = [...document.querySelectorAll('span.layout-run')].find((s) => (whole ? s.textContent.trim() === w : s.textContent.includes(w)))
    if (!run) return null
    const b = run.getBoundingClientRect()
    const x = e === 'start' ? b.x + 1 : e === 'end' ? b.right - 1 : b.x + b.width / 2
    return { x, y: b.y, width: b.width, height: b.height }
  }, [word, edge, exact])
}

/** Clicks the text `word` (at its end, start or middle). Throws when it is not on the page. */
async function clickText(page, word, edge = 'mid', exact = false) {
  const b = await boxOf(page, word, edge, exact)
  if (!b) throw new Error(`"${word}" is not on the page`)
  await page.mouse.click(b.x, b.y + b.height / 2)
  await page.waitForTimeout(200)
}

/** True when `value` has `word` in one place that, taken out, leaves `rest`. */
function withoutOneOf(value, word, rest) {
  for (let i = value.indexOf(word); i >= 0; i = value.indexOf(word, i + 1)) {
    if (value.slice(0, i) + value.slice(i + word.length) === rest) return true
  }
  return false
}

/**
 * Text lines the diff reports, minus the ones that only say the typed words were added: each
 * new text must be an old text with one of the `typed` words taken out. Other lines are kept.
 */
function unexplained(diff, typed) {
  const words = [typed].flat()
  const text = /^word\/document\.xml: (lost|gained) 1x (\/.*?\/t) "(.*)"$/
  const lost = []
  const gained = []
  const rest = []
  for (const d of diff) {
    const m = d.match(text)
    if (!m) rest.push(d)
    else (m[1] === 'lost' ? lost : gained).push({ line: d, path: m[2], value: m[3] })
  }
  for (const g of gained) {
    const i = lost.findIndex((l) => l.path === g.path && words.some((w) => withoutOneOf(g.value, w, l.value)))
    if (i < 0) rest.push(g.line)
    else lost.splice(i, 1)
  }
  return [...rest, ...lost.map((l) => l.line)]
}

/** The modified copy of a sample: `edit` gets the parts (name -> text) and returns the new text. */
function variant(sourceName, name, edit) {
  const source = unzipSync(fs.readFileSync(path.join(wordSamples(), sourceName)))
  const parts = Object.fromEntries(Object.entries(source).map(([n, data]) => [n, n.endsWith('.xml') || n.endsWith('.rels') ? strFromU8(data) : data]))
  const out = edit(parts)
  const file = path.join(work, name)
  const packed = Object.fromEntries(Object.entries(parts).map(([n, v]) => [n, typeof v === 'string' ? new TextEncoder().encode(v) : v]))
  fs.writeFileSync(file, zipSync(packed))
  return file
}

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
  await fakeDisk(page)
  page.on('dialog', (d) => void d.accept())
  const problems = watch(page)

  /** Opens a file in Edit mode and returns the state it starts from. */
  const open = async (file) => {
    await openWord(page, file)
    await page.getByRole('button', { name: 'Edit', exact: true }).click()
    await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
    await page.waitForTimeout(400)
    return current(page)
  }
  /** Undo on the toolbar. False when there is nothing to undo. */
  const undo = async () => {
    const button = page.getByRole('button', { name: /^Undo/ })
    if (await button.isDisabled()) return false
    await button.click()
    await page.waitForTimeout(300)
    return true
  }

  /**
   * One edit, end to end: `act` changes the screen, the saved file must show `expect` and
   * differ from the start only in lines `allow` names, and undo must bring back the start.
   * If the undo fails, the file is opened again so the next checks start clean.
   */
  const step = async (label, file, base, act, { expect, allow = [], typed = null }) => {
    await act()
    await page.waitForTimeout(300)
    const bytes = await saved(page)
    const x = bytes ? docXml(bytes) : ''
    const left = bytes ? damage(base, bytes).filter((d) => !NOISE.test(d) && !allow.some((re) => re.test(d))) : ['not saved']
    const diff = typed && bytes ? unexplained(left, typed) : left
    check(`word forms: ${label} is in the saved file`, !!bytes && expect(x), bytes ? '' : 'nothing was saved')
    check(`word forms: ${label} changes nothing else`, bytes && diff.length === 0, diff.slice(0, 3).join('; '))
    const undone = await undo()
    await page.waitForTimeout(300)
    // An action can take several undo steps (one per typed run, say): undo until the start is back.
    let back = ['undo is disabled']
    if (undone) {
      for (let more = 0; more < 12; more++) {
        back = damage(base, await current(page)).filter((d) => !NOISE.test(d))
        if (!back.length || !(await undo())) break
      }
      back = damage(base, await current(page)).filter((d) => !NOISE.test(d))
    }
    check(`word forms: undo after ${label} brings back the start`, back.length === 0, back.slice(0, 3).join('; '))
    if (back.length) await open(file)
    return bytes
  }

  // ── 1. Form controls ──────────────────────────────────────────────────────
  // What each control may change in the saved XML (damage lines name the element path).
  const BOX = [/checkbox\/checked|sdtContent\/r\/t "☒"|sdtContent\/r\/t \[\]|sdtContent\/r\/sym|sdtContent\/r\/rPr|sdtContent\/r /]
  const DROP = [/dropDownList|sdtContent\/r\/t "(MK_FORM_DROP_1 Finance|Design)"|sdtContent\/r /]
  const COMBO = [/comboBox|sdtContent\/r\/t "(MK_FORM_COMBO_1 Custom entry|Zeta)"|sdtContent\/r /]
  const DATE = [/sdtPr\/date|sdtContent\/r\/t "(15 January 2026 MK_FORM_DATE_1|20 January 2026)"|sdtContent\/r /]
  const TEXT = [/sdtContent\/r\/t "MK_FORM_TEXT_1 Ada Lovelace(XY)?"|sdtContent\/r /]
  const RICH = [/sdtContent\/p\/r\/t "(bold|RRbold)"|sdtContent\/p\/r\/t |sdtContent\/p\/r\/rPr/]
  const LEGACY = [/p\/r\/t "(MK_LEGACY_TEXT_1 typed value|Ten chars!)"|ffData|textInput|\/default|\/type|\/format|fldChar|instrText|p\/r /]
  const LEGACY_BOX = [/ffData|checkBox|sizeAuto|checked|default|fldChar|instrText|p\/r /]
  const forms = sample('18-form-controls.docx')
  // Reading mode first: the controls must not change anything.
  await openWord(page, forms)
  const readStart = await current(page)
  // Reading mode disables these controls, so the clicks are forced through to them.
  for (const name of ['Checkbox', 'Department', 'Start date']) {
    await page.locator(`.opendeck-word-pages [aria-label="${name}"]`).first().click({ force: true })
    await page.keyboard.press('Escape')
  }
  await page.waitForTimeout(300)
  const readAfter = await current(page)
  check('word forms: reading mode, a click on a checkbox, drop-down or date icon changes nothing',
    readAfter && readStart && damage(readStart, readAfter).filter((d) => !NOISE.test(d)).length === 0 && !(await page.locator('[data-save-state=changed]').count()))
  check('word forms: reading mode, a click on a drop-down or date icon does not open a list or a picker', (await page.locator('[role=option], [role=gridcell]').count()) === 0)

  const base = await open(forms)
  const checkedAfterToggle = (x) => /<w14:checked w14:val="0"\/>/.test(x) && x.includes('w:char="2610"')

  await step('the modern checkbox (click on its box)', forms, base, () => clickText(page, '☒', 'mid'), {
    expect: checkedAfterToggle, allow: BOX,
  })
  await step('the modern checkbox (click on the box, then the keyboard)', forms, base, async () => {
    await clickText(page, 'MK_FORM_CHECK_1', 'start')
    await page.keyboard.press('ArrowLeft')
    await page.keyboard.press('Space')
  }, { expect: checkedAfterToggle, allow: BOX })

  await step('the drop-down (mouse)', forms, base, async () => {
    await page.getByRole('listbox', { name: 'Department' }).click()
    await page.getByRole('option', { name: 'Design', exact: true }).click()
  }, { expect: (x) => x.includes('<w:t>Design</w:t>'), allow: DROP })

  await step('the drop-down (keyboard: Alt+Down, Down, Enter)', forms, base, async () => {
    await clickText(page, 'MK_FORM_DROP_1', 'start')
    await page.keyboard.press('Alt+ArrowDown')
    await page.keyboard.press('ArrowDown')
    await page.keyboard.press('Enter')
  }, { expect: (x) => x.includes('<w:t>Design</w:t>'), allow: DROP })

  await step('the combo box (type and Apply)', forms, base, async () => {
    await page.getByRole('listbox', { name: 'Region' }).click()
    await page.locator('input[aria-label="Region"]').click()
    await page.keyboard.press('Control+a')
    await page.keyboard.type('Zeta')
    await page.getByRole('button', { name: 'Apply', exact: true }).click()
  }, { expect: (x) => x.includes('<w:t>Zeta</w:t>'), allow: COMBO })

  await step('the date picker (pick the 20th)', forms, base, async () => {
    await page.getByRole('button', { name: 'Start date' }).click()
    await page.locator('[role=gridcell]', { hasText: /^20$/ }).first().click()
  }, { expect: (x) => x.includes('20 January 2026') && x.includes('w:fullDate="2026-01-20'), allow: DATE })

  await step('the plain text control (typed at its end)', forms, base, async () => {
    await clickText(page, 'Lovelace', 'end')
    await page.keyboard.type('XY')
  }, { expect: (x) => x.includes('Ada LovelaceXY'), allow: TEXT })

  await step('the rich text control (typed in its bold word)', forms, base, async () => {
    await clickText(page, 'bold', 'start')
    await page.keyboard.type('RR')
  }, { expect: (x) => x.includes('RRbold'), allow: RICH })

  await step('the legacy text field (Options dialog)', forms, base, async () => {
    await page.mouse.dblclick((await boxOf(page, 'typed', 'mid')).x, (await boxOf(page, 'typed', 'mid')).y + 8)
    await page.locator('[role=dialog] input').first().fill('Ten chars!')
    await page.getByRole('button', { name: 'OK', exact: true }).click()
  }, { expect: (x) => x.includes('Ten chars!'), allow: LEGACY })

  await step('the legacy checkbox (first box)', forms, base, () => page.locator('.opendeck-word-pages [role=checkbox][aria-label=Check1]').click(), {
    expect: (x) => /<w:checked w:val="0"\/>/.test(x), allow: LEGACY_BOX,
  })

  await step('the legacy checkbox (second box)', forms, base, () => page.locator('.opendeck-word-pages [role=checkbox][aria-label=Check2]').click(), {
    expect: (x) => /<w:checked w:val="1"\/>/.test(x), allow: LEGACY_BOX,
  })

  // Locked controls, as the file marks them. contentLocked stops the contents from being
  // changed; sdtLocked stops the control from being removed but lets its contents change.
  const locked = variant('18-form-controls.docx', 'forms-locked.docx', (parts) => {
    parts['word/document.xml'] = parts['word/document.xml']
      .replace('<w:alias w:val="Checkbox"/>', '<w:alias w:val="Checkbox"/><w:lock w:val="contentLocked"/>')
      .replace('<w:alias w:val="Full name"/>', '<w:alias w:val="Full name"/><w:lock w:val="contentLocked"/>')
      .replace('<w:alias w:val="Department"/>', '<w:alias w:val="Department"/><w:lock w:val="sdtLocked"/>')
    return parts
  })
  const lockBase = await open(locked)
  const glyph = await boxOf(page, '☒')
  await page.mouse.click(glyph.x, glyph.y + glyph.height / 2)
  await page.waitForTimeout(300)
  // Inside the locked text (before "Lovelace"), not at its edge where Word lets text go outside.
  await clickText(page, 'Lovelace', 'start')
  await page.keyboard.type('ZZ')
  await page.waitForTimeout(300)
  // Nothing is saved when nothing changed, so the file is read from the editor instead.
  const afterLocked = await current(page)
  const lockDiff = damage(lockBase, afterLocked).filter((d) => !NOISE.test(d))
  check('word forms: a contentLocked checkbox and text control do not change when clicked or typed in', lockDiff.length === 0, lockDiff.slice(0, 3).join('; '))
  // sdtLocked lets the choice change: only removing the control is refused.
  await page.getByRole('listbox', { name: 'Department' }).click()
  await page.getByRole('option', { name: 'Design', exact: true }).click()
  await page.waitForTimeout(300)
  const choice = await current(page)
  check('word forms: an sdtLocked drop-down still takes a new choice', docXml(choice).includes('<w:t>Design</w:t>'))
  await page.keyboard.press('Control+a')
  await page.keyboard.press('Delete')
  await page.waitForTimeout(300)
  const emptied = await current(page)
  const kept = emptied ? docXml(emptied) : ''
  check('word forms: an sdtLocked drop-down cannot be deleted with the rest of the page',
    kept.includes('w:alias w:val="Department"') && kept.includes('<w:lock w:val="sdtLocked"/>'), kept.includes('Department') ? '' : 'the control is gone')
  await open(locked)

  // A form protected for filling in: today it opens read-only.
  const protectedForms = variant('18-form-controls.docx', 'forms-protected.docx', (parts) => {
    parts['word/settings.xml'] = parts['word/settings.xml'] ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>'
    parts['word/settings.xml'] = parts['word/settings.xml'].replace('</w:settings>', '<w:documentProtection w:edit="forms" w:enforcement="1"/></w:settings>')
    return parts
  })
  await openWord(page, protectedForms)
  const editButtonCount = await page.getByRole('button', { name: 'Edit', exact: true }).count()
  const protectedState = await page.evaluate(() => document.querySelector('.opendeck-word-pages')?.textContent.length ?? 0)
  check('word forms: a document protected for filling in shows its pages', protectedState > 0)
  // The library keeps the whole document read-only; it cannot fill in only the fields.
  const lockedNote = await page.getByText('Locked against editing').count()
  check('word forms: a document protected for filling in opens read-only, with no Edit button', editButtonCount === 0 && lockedNote === 1, `Edit buttons: ${editButtonCount}, note shown: ${lockedNote}`)

  // ── 3. Tables ─────────────────────────────────────────────────────────────
  const tables = sample('04-tables.docx')
  const tableBase = await open(tables)
  const rowCount = (x) => (x.match(/<w:tr[ >]/g) || []).length
  // Table structure: rows, cells, grid columns and the paragraphs and runs inside new cells.
  const STRUCT = [/order changed|\/tbl\/tr( |\/)|\/tr\/tc( |\/)|\/tc\/tcPr|\/tr\/trPr|\/tblGrid\/gridCol|\/tc\/p |\/tc\/p\/pPr|\/tc\/p\/r |\/tc\/p\/r\/rPr|\/tcPr\/|\/tc\/tbl /]

  await step('typing in the merged cell', tables, tableBase, () => clickText(page, 'columns', 'end').then(() => page.keyboard.type('TYPED')), {
    expect: (x) => x.includes('columnsTYPED'), typed: 'TYPED',
  })
  await step('typing in the nested table cell', tables, tableBase, () => clickText(page, 'MK_TABLE_NESTED_1', 'end').then(() => page.keyboard.type('IN')), {
    expect: (x) => x.includes('MK_TABLE_NESTED_1 INinner cell'), typed: 'IN',
  })
  await step('a row inserted below (row menu)', tables, tableBase, async () => {
    await clickText(page, 'C2', 'mid')
    await page.locator('.docx-table-row-handle').first().click()
    await page.getByRole('menuitem', { name: 'Insert row below' }).click()
  }, { expect: (x) => rowCount(x) === rowCount(docXml(tableBase)) + 1, allow: STRUCT })
  await step('a row deleted (row menu)', tables, tableBase, async () => {
    await clickText(page, 'C2', 'mid')
    await page.locator('.docx-table-row-handle').first().click()
    await page.getByRole('menuitem', { name: 'Delete row' }).click()
  }, { expect: (x) => rowCount(x) === rowCount(docXml(tableBase)) - 1, allow: STRUCT })
  await step('a column inserted to the right (keyboard on the column handle)', tables, tableBase, async () => {
    await clickText(page, 'C2', 'mid')
    await page.locator('.docx-table-column-handle').first().focus()
    await page.keyboard.press('Enter')
    await page.getByRole('menuitem', { name: 'Insert column right' }).click()
  }, { expect: (x) => (x.match(/<w:gridCol /g) || []).length > (docXml(tableBase).match(/<w:gridCol /g) || []).length, allow: STRUCT })
  await step('the table deleted (Table options)', tables, tableBase, async () => {
    await clickText(page, 'C2', 'mid')
    await page.getByRole('button', { name: 'Table options' }).click()
    await page.getByRole('menuitem', { name: 'Delete table' }).click()
  }, { expect: (x) => x.split('<w:tbl>').length < docXml(tableBase).split('<w:tbl>').length, allow: [/\/tbl(\/|\s)/] })

  const tabbed = await step('Tab in the last cell adds a row', tables, tableBase, async () => {
    await clickText(page, 'Y3', 'end')
    await page.keyboard.press('Tab')
  }, { expect: (x) => rowCount(x) === rowCount(docXml(tableBase)) + 1, allow: STRUCT })
  const headers = (x) => (x.match(/<w:tblHeader\/?>/g) || []).length
  check('word forms: the repeated header row is still marked after the Tab', !!tabbed && headers(docXml(tabbed)) > 0 && headers(docXml(tabbed)) === headers(docXml(tableBase)), `header rows ${headers(docXml(tableBase))} -> ${tabbed ? headers(docXml(tabbed)) : 'none'}`)

  // The row menu (row handle) and the column menu (column handle, reached by the keyboard: the
  // handle sits under the paragraph above the table, so a mouse press lands on the paragraph).
  const rowText = (x) => [...x.matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g)].map((r) => [...r[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('|'))
  const gridCols = (x) => [...x.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => m[1])
  const rowMenu = async (at, item) => {
    await clickText(page, at, 'mid')
    await page.locator('.docx-table-row-handle').first().click()
    await page.getByRole('menuitem', { name: item }).click()
  }
  const columnMenu = async (at, item) => {
    await clickText(page, at, 'mid')
    await page.locator('.docx-table-column-handle').first().focus()
    await page.keyboard.press('Enter')
    await page.getByRole('menuitem', { name: item }).click()
  }

  await step('a row inserted above (row menu)', tables, tableBase, () => rowMenu('C2', 'Insert row above'), {
    expect: (x) => rowCount(x) === rowCount(docXml(tableBase)) + 1, allow: STRUCT,
  })
  const rowOf = (x, text) => rowText(x).findIndex((r) => r.includes(text))
  // The row under C2 is the top of a vertical merge (Group X, Y1): moving the row down goes past
  // the whole merged block, so the row lands after Y1, not after Group X.
  await step('a row moved down past a vertical merge (row menu)', tables, tableBase, () => rowMenu('C2', 'Move row down'), {
    expect: (x) => rowOf(x, 'C2') > rowOf(docXml(tableBase), 'C2') && rowOf(x, 'Y1') < rowOf(x, 'C2') && rowCount(x) === rowCount(docXml(tableBase)), allow: STRUCT,
  })
  await step('a row moved up (row menu)', tables, tableBase, () => rowMenu('X1', 'Move row up'), {
    expect: (x) => rowOf(x, 'X1') === rowOf(docXml(tableBase), 'X1') - 1 && rowCount(x) === rowCount(docXml(tableBase)), allow: STRUCT,
  })
  await step('a column inserted to the left (column menu, keyboard)', tables, tableBase, () => columnMenu('C2', 'Insert column left'), {
    expect: (x) => gridCols(x).length === gridCols(docXml(tableBase)).length + 1, allow: STRUCT,
  })
  await step('a column deleted (column menu, keyboard)', tables, tableBase, () => columnMenu('Y3', 'Delete column'), {
    expect: (x) => gridCols(x).length === gridCols(docXml(tableBase)).length - 1, allow: STRUCT,
  })
  await step('a column moved left (column menu, keyboard)', tables, tableBase, () => columnMenu('D2', 'Move column left'), {
    expect: (x) => gridCols(x).length === gridCols(docXml(tableBase)).length && rowText(x).join('\n') !== rowText(docXml(tableBase)).join('\n'), allow: STRUCT,
  })

  // Select row, select column and select table change the selection only: nothing is saved.
  const noChange = async (label, act) => {
    const before = await current(page)
    await act()
    await page.waitForTimeout(300)
    const found = damage(before, await current(page)).filter((d) => !NOISE.test(d))
    check(`word forms: ${label} changes nothing`, found.length === 0, found.slice(0, 2).join('; '))
    await page.keyboard.press('Escape')
  }
  await noChange('Select row (row menu)', () => rowMenu('C2', 'Select row'))
  await noChange('Select entire table (Table options)', async () => {
    await clickText(page, 'C2', 'mid')
    await page.getByRole('button', { name: 'Table options' }).click()
    await page.getByRole('menuitem', { name: 'Select entire table' }).click()
  })

  // Merge and split use the toolbar buttons, next to Table.
  const twoCells = async () => {
    const a = await boxOf(page, 'C2', 'mid')
    const b = await boxOf(page, 'D2', 'mid')
    await page.mouse.move(a.x, a.y + a.height / 2)
    await page.mouse.down()
    await page.mouse.move(b.x, b.y + b.height / 2, { steps: 6 })
    await page.mouse.up()
    await page.waitForTimeout(300)
  }
  await step('two cells merged (Merge cells button)', tables, tableBase, async () => {
    await twoCells()
    await page.getByRole('button', { name: 'Merge cells' }).click()
  }, { expect: (x) => (x.match(/<w:gridSpan /g) || []).length > (docXml(tableBase).match(/<w:gridSpan /g) || []).length, allow: STRUCT })
  // A merged cell is split again from the dialog (2 columns, 1 row). The merge is made first, by
  // hand, so the split starts from the merged state.
  await open(tables)
  await twoCells()
  await page.getByRole('button', { name: 'Merge cells' }).click()
  await page.waitForTimeout(300)
  const mergedBase = await current(page)
  await step('a merged cell split again (Split cell dialog)', tables, mergedBase, async () => {
    await clickText(page, 'C2', 'mid')
    await page.getByRole('button', { name: 'Split cell' }).click()
    await page.getByRole('dialog').getByRole('button', { name: 'Split', exact: true }).click()
  }, { expect: (x) => (x.match(/<w:gridSpan /g) || []).length < (docXml(mergedBase).match(/<w:gridSpan /g) || []).length, allow: STRUCT })
  await open(tables)

  // Column border: a drag on the border between two columns changes their widths.
  // Scroll the table into view first: the divider is only there on the screen.
  await page.mouse.move(640, 500)
  await page.mouse.wheel(0, 400)
  await page.waitForTimeout(600)
  const edge = await page.evaluate(() => {
    const cell = [...document.querySelectorAll('.docx-table-cell')].find((c) => (c.textContent || '').startsWith('Fixed 1000'))
    if (!cell) return null
    const r = cell.getBoundingClientRect()
    return { x: r.right, y: r.y + r.height / 2 }
  })
  await step('a column border dragged to widen the first column', tables, tableBase, async () => {
    if (!edge) throw new Error('the fixed-width table is not on the page')
    await page.mouse.move(edge.x, edge.y)
    await page.waitForTimeout(150)
    await page.mouse.down()
    await page.mouse.move(edge.x + 60, edge.y, { steps: 8 })
    await page.mouse.up()
  }, { expect: (x) => gridCols(x).join(',') !== gridCols(docXml(tableBase)).join(','), allow: STRUCT })


  // ── 4. Text boxes ─────────────────────────────────────────────────────────
  const boxes = sample('05-textboxes.docx')
  const boxBase = await open(boxes)
  await step('typing in text box 1', boxes, boxBase, () => clickText(page, 'MK_TEXTBOX_1', 'end').then(() => page.keyboard.type('ONE')), {
    expect: (x) => x.includes('MK_TEXTBOX_1ONE'), typed: 'ONE',
  })
  await step('typing in text box 2', boxes, boxBase, () => clickText(page, 'MK_TEXTBOX_2', 'end').then(() => page.keyboard.type('TWO')), {
    expect: (x) => x.includes('MK_TEXTBOX_2TWO'), typed: 'TWO',
  })
  // A click outside the boxes leaves the box: typing then goes to the body text.
  await step('a click outside a text box, then typing in the body', boxes, boxBase, async () => {
    await clickText(page, 'MK_TEXTBOX_1', 'end')
    await clickText(page, 'EDITME', 'end')
    await page.keyboard.type('Q')
  }, { expect: (x) => /EDITME[^<]*Q/.test(x) && !/MK_TEXTBOX_1[^<]*Q/.test(x), typed: 'Q' })

  // ── 5. Tabs ───────────────────────────────────────────────────────────────
  const tabs = sample('06-tabs.docx')
  const tabBase = await open(tabs)
  await step('typing before a tab, and after one', tabs, tabBase, async () => {
    await clickText(page, 'Left', 'start')
    await page.keyboard.type('A')
    await clickText(page, 'MK_TABS_1', 'end')
    await page.keyboard.type('B')
  }, { expect: (x) => x.includes('ALeft') && x.includes('MK_TABS_1B'), typed: ['A', 'B'] })
  await step('the Tab key in a normal paragraph inserts a tab', tabs, tabBase, async () => {
    await clickText(page, 'leaders.', 'end')
    await page.keyboard.press('Tab')
  }, { expect: (x) => (x.match(/<w:tab\/>/g) || []).length === (docXml(tabBase).match(/<w:tab\/>/g) || []).length + 1, allow: [/\/r\/tab|\/r\/t |\/r\/t "|\/r /] })

  // ── 6. Resume ─────────────────────────────────────────────────────────────
  const resume = sample('23-resume.docx')
  const resumeBase = await open(resume)
  await page.screenshot({ path: path.join(work, 'resume-before.png') })
  check('word forms: the resume is one page at the start', (await page.locator('.docx-page').count()) === 1, `pages: ${await page.locator('.docx-page').count()}`)
  await step('the name in the heading', resume, resumeBase, () => clickText(page, 'Lovelace', 'end', true).then(() => page.keyboard.type(' King')), {
    expect: (x) => x.includes('Ada Lovelace King'), typed: ' King',
  })
  await step('a job line with a right tab', resume, resumeBase, () => clickText(page, 'Analyst, ', 'end').then(() => page.keyboard.type('lead ')), {
    expect: (x) => x.includes('Analyst, lead Analytical Engine Society'), typed: 'lead ',
  })
  // The link's own text is selected from its end with Shift+Left (Shift+End from its start
  // selects the whole cell in this layout), then typed over.
  const selectBack = async (n) => { for (let i = 0; i < n; i++) await page.keyboard.press('Shift+ArrowLeft') }
  await step('a link in the sidebar: its text changed (selected, then typed over)', resume, resumeBase, async () => {
    await clickText(page, 'github.com/example/ada', 'end')
    await selectBack('github.com/example/ada'.length)
    await page.keyboard.type('example.org/ada')
  }, { expect: (x) => /<w:hyperlink[^>]*>(?:(?!<\/w:hyperlink>)[\s\S])*example\.org\/ada/.test(x), allow: [/\/r\/t "(github\.com\/example\/ada|example\.org\/ada)"|\/r\/rPr|\/rPr\/|hyperlink\/|\/r \[|\/p\/r/] })
  await step('a link in the projects line: its text changed (selected, then typed over)', resume, resumeBase, async () => {
    await clickText(page, 'repository', 'end')
    await selectBack('repository'.length)
    await page.keyboard.type('docs')
  }, { expect: (x) => /<w:hyperlink[^>]*>(?:(?!<\/w:hyperlink>)[\s\S])*docs/.test(x), allow: [/\/r\/t "(repository|docs)"|\/r\/rPr|\/rPr\/|hyperlink\/|\/r \[|\/p\/r/] })
  await page.screenshot({ path: path.join(work, 'resume-after.png') })
  check('word forms: the resume is still one page after the edits', (await page.locator('.docx-page').count()) === 1, `pages: ${await page.locator('.docx-page').count()}`)

  // ── 7. Pictures ───────────────────────────────────────────────────────────
  const images = sample('07-images.docx')
  const imageBase = await open(images)
  await step('a picture deleted (select, Delete)', images, imageBase, async () => {
    const pic = await page.locator('.opendeck-word-pages img, .opendeck-word-pages canvas').first().boundingBox()
    if (!pic) throw new Error('no picture on the page')
    await page.mouse.click(pic.x + pic.width / 2, pic.y + pic.height / 2)
    await page.keyboard.press('Delete')
  }, {
    expect: (x) => (x.match(/<w:drawing>/g) || []).length < (docXml(imageBase).match(/<w:drawing>/g) || []).length,
    // The picture's own image part and its relationship go with it.
    allow: [/\/drawing(\s|\/)|\/r \[|word\/media\/image|rIdImg|Relationship\b|Target=media|\/r\/t "|\/p\/pPr|\/p \[|\/p\/r \[/],
  })

  // Resize by the bottom-right handle of the selected picture; the saved size must change.
  const extentOf = (x) => Number((x.match(/<wp:extent cx="(\d+)"/) || [])[1] ?? 0)
  await step('a picture resized by its corner handle', images, imageBase, async () => {
    const pic = await page.locator('.docx-drawing-image').first().boundingBox()
    await page.mouse.click(pic.x + pic.width / 2, pic.y + pic.height / 2)
    await page.waitForTimeout(300)
    const handle = await page.getByRole('button', { name: 'Resize bottom-right corner' }).first().boundingBox()
    await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
    await page.mouse.down()
    await page.mouse.move(handle.x + 60, handle.y + 40, { steps: 8 })
    await page.mouse.up()
  }, {
    expect: (x) => extentOf(x) > extentOf(docXml(imageBase)),
    allow: [/wp:extent|a:ext |xfrm|a:off |wp:effectExtent|a:xfrm|\/ext\b|\/extent\b/],
  })


  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('word forms: no console errors except the expected ones', unexpected.length === 0, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
