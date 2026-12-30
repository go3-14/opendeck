// Saving Word files. A save writes what is on screen and nothing else changes; a save that
// cannot finish leaves the file on disk as it was and says so; nothing is overwritten or
// thrown away without asking.
import fs from 'node:fs'
import path from 'node:path'
import { unzipSync, zipSync } from 'fflate'
import { base, browser, check, watch, work } from '../harness.mjs'
import { damage, xmlText } from '../word/damage.mjs'
import { EXPECTED, fakeDisk, launchFile, onDisk, openWord, saveState, stubLaunchQueue, typeInto, wordSamples } from '../word/open.mjs'

const state = (page) => page.locator('[data-save-state]').getAttribute('data-save-state')
const saveButton = (page) => page.getByRole('button', { name: 'Save', exact: true })
const disk = (page, set) => page.evaluate((s) => Object.assign(window.__disk, s), set)
const alertText = (page) => page.locator('[role=alert]').innerText({ timeout: 10000 }).catch(() => '')
const dialog = (page) => page.locator('[role=dialog], [role=alertdialog]')
const has = (bytes, text) => bytes !== null && bytes.length > 0 && xmlText(bytes).includes(text)

/** Makes the open editor's next save give back other bytes, as a fault in it would. */
const breakEditor = (page, bytes) => page.evaluate((base64) => {
  const element = document.querySelector('.opendeck-word-pages')
  let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
  const canSave = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.load === 'function'
  let editor = null
  for (; fiber && !editor; fiber = fiber.return) {
    const value = fiber.memoizedProps?.value
    editor = canSave(value) ? value : value && typeof value === 'object' ? Object.values(value).find(canSave) ?? null : null
  }
  const real = editor.save
  editor.save = async () => {
    editor.save = real
    return Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)).buffer
  }
}, Buffer.from(bytes).toString('base64'))

async function newPage() {
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, acceptDownloads: true })
  await fakeDisk(page)
  return page
}

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const original = fs.readFileSync(sample('02-styles.docx'))
  const problems = []

  /** The normal way: first save asks where, later ones do not. */
  async function saving() {
    const page = await newPage()
    problems.push(watch(page))
    await openWord(page, sample('02-styles.docx'))
    check('save: an opened document is unchanged', await state(page) === 'unchanged')
    await typeInto(page, ' FIRSTEDIT')
    check('save: typing makes it "Not saved"', await saveState(page, 'changed') && /Not saved/.test(await page.locator('header').innerText()))

    await disk(page, { pick: null })
    await saveButton(page).click()
    await page.waitForFunction(() => window.__disk.picks.length === 1)
    await page.waitForTimeout(300)
    check('save: closing the save dialog keeps the changes, without an error', await state(page) === 'changed' && await page.locator('[role=alert]').count() === 0)

    await disk(page, { pick: 'report.docx' })
    await saveButton(page).click()
    check('save: the first save finishes', await saveState(page, 'saved'), await alertText(page))
    const picks = await page.evaluate(() => window.__disk.picks)
    check('save: the dialog suggests the file name', picks.every((p) => p === '02-styles.docx'), picks.join(', '))
    const first = await onDisk(page, 'report.docx')
    check('save: the file holds the edit', has(first, 'FIRSTEDIT'))
    const changes = first ? damage(original, first) : ['nothing written']
    check('save: only the edited text changed', changes.length === 2 && changes.every((c) => /^word\/document\.xml: (lost|gained) .*EDITME/.test(c)), changes.slice(0, 4).join(' | '))
    check('save: the screen and tab take the new name', /report\.docx/.test(await page.locator('header').innerText()) && /report\.docx/.test(await page.title()))

    await typeInto(page, ' SECONDEDIT')
    await page.keyboard.press('Control+s')
    check('save: Ctrl+S saves again without asking', await saveState(page, 'saved') && (await page.evaluate(() => window.__disk.picks.length)) === 2)
    check('save: the second edit is in the same file', has(await onDisk(page, 'report.docx'), 'SECONDEDIT'))

    // Ctrl+S right after a letter: the editor has not reported the change yet.
    await page.waitForTimeout(300)
    await page.keyboard.type(' QUICKEDIT')
    await page.keyboard.press('Control+s')
    await page.waitForFunction(() => window.__disk.writes === 3, null, { timeout: 8000 }).catch(() => {})
    check('save: Ctrl+S straight after typing saves the last letters', await saveState(page, 'saved') && has(await onDisk(page, 'report.docx'), 'QUICKEDIT'))
    await page.keyboard.press('Control+s')
    await page.waitForTimeout(400)
    check('save: Ctrl+S with nothing new writes nothing', (await page.evaluate(() => window.__disk.writes)) === 3)

    // Two quick presses are one write; an edit made meanwhile stays unsaved.
    await typeInto(page, ' THIRDEDIT')
    const writes = await page.evaluate(() => window.__disk.writes)
    await disk(page, { hold: true })
    await page.keyboard.press('Control+s')
    await page.keyboard.press('Control+s')
    await page.waitForFunction(() => typeof window.__disk.release === 'function')
    check('save: a running save shows "Saving…"', await state(page) === 'saving')
    await typeInto(page, ' LATEEDIT')
    await page.evaluate(() => { window.__disk.hold = false; window.__disk.release() })
    check('save: an edit made during a save stays "Not saved"', await saveState(page, 'changed'))
    const held = await onDisk(page, 'report.docx')
    check('save: the file holds what was there when saving began', has(held, 'THIRDEDIT') && !has(held, 'LATEEDIT'))
    check('save: two quick saves write once', (await page.evaluate(() => window.__disk.writes)) === writes + 1)
    await saveButton(page).click()
    check('save: the late edit saves next time', await saveState(page, 'saved') && has(await onDisk(page, 'report.docx'), 'LATEEDIT'))

    // Done keeps the document as it is, and a reload shows what was saved.
    await page.getByRole('button', { name: 'Done', exact: true }).click()
    check('save: Done goes back to reading', await page.getByRole('button', { name: 'Edit', exact: true }).count() === 1)
    await page.waitForFunction(() => /mode=recent&id=/.test(location.search))
    await page.waitForTimeout(500)
    await page.reload()
    await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('EDITME'), null, { timeout: 30000 })
    check('save: a reload shows the saved version', /LATEEDIT/.test(await page.locator('.opendeck-word-pages').innerText()))
    await page.close()
  }

  /** A save that cannot finish leaves the file on disk alone and keeps the changes. */
  async function failing() {
    const page = await newPage()
    watch(page)
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' KEEPME')
    await saveButton(page).click()
    await saveState(page, 'saved')
    const good = await onDisk(page, 'saved.docx')
    const same = async () => { const now = await onDisk(page, 'saved.docx'); return now !== null && good !== null && good.length > 0 && Buffer.compare(now, good) === 0 }
    const dismiss = async () => { await page.locator('[role=alert] button').first().click().catch(() => {}) }

    for (const [label, set, words] of [
      ['a full disk', { fail: 'QuotaExceededError' }, /space|full/i],
      ['a write error', { fail: 'InvalidStateError' }, /could not/i],
      ['a refused permission', { deny: true }, /permission|allow/i],
    ]) {
      await typeInto(page, ' MORE')
      await disk(page, set)
      await saveButton(page).click()
      const text = await alertText(page)
      check(`save: ${label} is explained`, words.test(text), text)
      check(`save: ${label} keeps the changes and the old file`, await saveState(page, 'changed') && await same())
      await disk(page, { fail: null, deny: false })
      await dismiss()
    }

    // Bytes that would not open again, or lost a part, are never written.
    const { 'word/styles.xml': _styles, ...missing } = unzipSync(original)
    const noText = { ...unzipSync(original), 'word/document.xml': new TextEncoder().encode('<w:document') }
    for (const [label, bytes] of [
      ['half a file', original.subarray(0, original.length >> 1)],
      ['an empty file', new Uint8Array(0)],
      ['a lost part', zipSync(missing)],
      ['a broken main part', zipSync(noText)],
    ]) {
      await breakEditor(page, bytes)
      await saveButton(page).click()
      const text = await alertText(page)
      check(`save: ${label} is never written`, text !== '' && await saveState(page, 'changed') && await same(), text)
      await dismiss()
    }
    await saveButton(page).click()
    check('save: saving works again afterwards', await saveState(page, 'saved') && has(await onDisk(page, 'saved.docx'), 'MORE'))
    await page.close()
  }

  /** The file changed on disk: ask, and do what the user says. */
  async function conflict() {
    const page = await newPage()
    problems.push(watch(page))
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' MINE')
    await saveButton(page).click()
    await saveState(page, 'saved')
    const change = () => page.evaluate(() => { window.__disk.files['saved.docx'] = { bytes: new TextEncoder().encode('someone else'), modified: Date.now() + 60000 } })
    const theirs = async () => (await onDisk(page, 'saved.docx')).toString() === 'someone else'

    await change()
    await typeInto(page, ' AGAIN')
    await saveButton(page).click()
    await dialog(page).waitFor({ timeout: 10000 }).catch(() => {})
    check('save: a file changed on disk asks first', await dialog(page).count() === 1 && /changed/i.test(await dialog(page).innerText()) && await theirs())
    await dialog(page).getByRole('button', { name: 'Cancel' }).click()
    check('save: Cancel leaves that file alone', await saveState(page, 'changed') && await theirs())

    await disk(page, { pick: 'copy.docx' })
    await saveButton(page).click()
    await dialog(page).getByRole('button', { name: 'Save a copy' }).click()
    check('save: "Save a copy" writes elsewhere', await saveState(page, 'saved') && has(await onDisk(page, 'copy.docx'), 'AGAIN') && await theirs())

    await page.evaluate(() => { window.__disk.files['copy.docx'] = { bytes: new TextEncoder().encode('someone else'), modified: Date.now() + 90000 } })
    await typeInto(page, ' ONCEMORE')
    await saveButton(page).click()
    await dialog(page).getByRole('button', { name: 'Replace' }).click()
    check('save: "Replace" writes over it', await saveState(page, 'saved') && has(await onDisk(page, 'copy.docx'), 'ONCEMORE'))
    await page.close()
  }

  /** Browsers without a save dialog (Firefox) get a download each time. */
  async function downloading() {
    const page = await newPage()
    problems.push(watch(page))
    await page.addInitScript(() => { delete window.showSaveFilePicker })
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' DOWNLOADED')
    const waiting = page.waitForEvent('download', { timeout: 15000 }).catch(() => null)
    await saveButton(page).click()
    const download = await waiting
    const file = path.join(work, 'downloaded.docx')
    await download?.saveAs(file)
    check('save: without a save dialog the document is downloaded', download?.suggestedFilename() === '02-styles.docx' && has(fs.readFileSync(file), 'DOWNLOADED'))
    check('save: the header says it was a copy', await saveState(page, 'saved') && /copy to your downloads/i.test(await page.locator('header').innerText()))
    await page.close()
  }

  /** Opening another file with unsaved changes. */
  async function leaving() {
    const page = await newPage()
    watch(page)
    const open = (file) => page.setInputFiles('input[type=file][accept*=".pptx"]', file)
    const text = () => page.locator('.opendeck-word-pages').innerText()
    await openWord(page, sample('02-styles.docx'))
    await typeInto(page, ' UNSAVED')
    await open(sample('01-plain.docx'))
    await dialog(page).waitFor({ timeout: 10000 }).catch(() => {})
    check('leave: opening another file asks about unsaved changes', await dialog(page).count() === 1)
    await dialog(page).getByRole('button', { name: 'Cancel' }).click()
    await page.waitForTimeout(500)
    check('leave: Cancel stays with the document and its changes', /UNSAVED/.test(await text()) && await state(page) === 'changed')

    const junk = path.join(work, 'leave-junk.docx')
    fs.writeFileSync(junk, 'not a document')
    await open(junk)
    await dialog(page).getByRole('button', { name: 'Don’t save' }).click()
    const message = await alertText(page)
    check('leave: if the other file does not open, the changes are still there', /Could not open/.test(message) && /UNSAVED/.test(await text()) && await state(page) === 'changed', message)

    await open(sample('01-plain.docx'))
    await dialog(page).getByRole('button', { name: 'Save', exact: true }).click()
    await page.waitForFunction(() => document.title.startsWith('01-plain.docx'), null, { timeout: 15000 }).catch(() => {})
    check('leave: Save writes the changes, then opens the other file', has(await onDisk(page, 'saved.docx'), 'UNSAVED') && /01-plain/.test(await page.title()))

    await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('EDITME'))
    // Opening a file in the moment before the editor reports the last letter.
    await typeInto(page, ' A')
    await page.keyboard.press('Control+s')
    await saveState(page, 'saved')
    await page.keyboard.type('B')
    await open(sample('02-styles.docx'))
    await dialog(page).waitFor({ timeout: 5000 }).catch(() => {})
    check('leave: a letter typed just before is asked about too', await dialog(page).count() === 1)
    await dialog(page).getByRole('button', { name: 'Don’t save' }).click()
    await page.waitForFunction(() => document.title.startsWith('02-styles.docx'), null, { timeout: 15000 }).catch(() => {})
    await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('EDITME'))
    await open(sample('01-plain.docx'))
    await page.waitForFunction(() => document.title.startsWith('01-plain.docx'), null, { timeout: 15000 }).catch(() => {})
    check('leave: without changes nothing is asked', /01-plain/.test(await page.title()))
    await page.close()
  }

  /** Opens a file the way the installed app does: the operating system hands over a handle to it. */
  async function opened(page, name, bytes, options) {
    await page.goto(base)
    await page.waitForSelector('input[type=file]', { state: 'attached' })
    await launchFile(page, name, bytes, options)
    await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('EDITME')
      || document.querySelector('[role=alert]'), null, { timeout: 60000 })
  }

  /** A file opened by its handle saves back to that file, without the save dialog. */
  async function launched() {
    const page = await newPage()
    problems.push(watch(page))
    await stubLaunchQueue(page)
    await opened(page, '02-styles.docx', original)
    check('launch: the file opens', /EDITME/.test(await page.locator('.opendeck-word-pages').innerText()))
    await typeInto(page, ' LAUNCHED')
    await page.keyboard.press('Control+s')
    check('launch: the first save finishes', await saveState(page, 'saved'), await alertText(page))
    const asked = await page.evaluate(() => window.__disk.picks.length)
    check('launch: the first save asks for no file', asked === 0 && await dialog(page).count() === 0, `${asked} dialogs`)
    const saved = await onDisk(page, '02-styles.docx')
    const changes = saved ? damage(original, saved) : ['nothing written']
    check('launch: the file holds the edit and only the edited text changed', has(saved, 'LAUNCHED') && changes.length === 2 && changes.every((c) => /^word\/document\.xml: (lost|gained) .*EDITME/.test(c)), changes.slice(0, 4).join(' | '))

    await page.evaluate(() => { window.__disk.files['02-styles.docx'] = { bytes: new TextEncoder().encode('someone else'), modified: Date.now() + 60000 } })
    await typeInto(page, ' SECOND')
    await saveButton(page).click()
    await dialog(page).waitFor({ timeout: 10000 }).catch(() => {})
    check('launch: a file changed since it was opened asks first', await dialog(page).count() === 1 && /changed/i.test(await dialog(page).innerText()))
    await dialog(page).getByRole('button', { name: 'Cancel' }).click()
    check('launch: Cancel keeps the changes and leaves the file alone', await saveState(page, 'changed') && (await onDisk(page, '02-styles.docx')).toString() === 'someone else')

    // Save as moves the document: later saves go to the new file only.
    await disk(page, { pick: 'moved.docx' })
    await page.getByRole('button', { name: 'More actions' }).click()
    await page.getByRole('menuitem', { name: 'Save as…' }).click()
    check('launch: Save as writes to the new file', await saveState(page, 'saved') && has(await onDisk(page, 'moved.docx'), 'SECOND'))
    await typeInto(page, ' AFTERMOVE')
    await page.keyboard.press('Control+s')
    await saveState(page, 'saved')
    check('launch: later saves go to the new file', has(await onDisk(page, 'moved.docx'), 'AFTERMOVE') && (await onDisk(page, '02-styles.docx')).toString() === 'someone else')
    await page.close()
  }

  /** Permission to write is asked for first. Granted, the save goes ahead; refused, the changes stay and Save as still works. */
  async function permission() {
    const granted = await newPage()
    problems.push(watch(granted))
    await stubLaunchQueue(granted)
    await opened(granted, '02-styles.docx', original, { permission: { query: 'prompt', request: 'granted' } })
    await typeInto(granted, ' ASKED')
    await granted.keyboard.press('Control+s')
    check('permission: asked for, then granted, the save goes ahead', await saveState(granted, 'saved') && has(await onDisk(granted, '02-styles.docx'), 'ASKED'), await alertText(granted))
    await granted.close()

    const refused = await newPage()
    problems.push(watch(refused))
    await stubLaunchQueue(refused)
    await opened(refused, '02-styles.docx', original, { permission: { query: 'prompt', request: 'denied' } })
    await typeInto(refused, ' NOPERM')
    await refused.keyboard.press('Control+s')
    const text = await alertText(refused)
    check('permission: a refusal is explained', /permission/i.test(text), text)
    check('permission: a refusal keeps the changes and the file', await saveState(refused, 'changed') && !has(await onDisk(refused, '02-styles.docx'), 'NOPERM'))
    await refused.getByRole('button', { name: 'More actions' }).click()
    await disk(refused, { pick: 'after-refusal.docx' })
    await refused.getByRole('menuitem', { name: 'Save as…' }).click()
    check('permission: Save as still writes the changes', await saveState(refused, 'saved') && has(await onDisk(refused, 'after-refusal.docx'), 'NOPERM'))
    await refused.close()
  }

  /** A template is never written over: it opens, and its first save asks where, as for a new document. */
  async function template() {
    const page = await newPage()
    problems.push(watch(page))
    await stubLaunchQueue(page)
    const bytes = fs.readFileSync(sample('20-template.dotx'))
    await opened(page, '20-template.dotx', bytes)
    await typeInto(page, ' FROMTEMPLATE')
    await disk(page, { pick: 'from-template.docx' })
    await page.keyboard.press('Control+s')
    await saveState(page, 'saved')
    const picks = await page.evaluate(() => window.__disk.picks)
    check('template: the save dialog opens, suggesting a document name', picks.length === 1 && picks[0] === '20-template.docx', picks.join(', '))
    check('template: the edit goes to the new file', has(await onDisk(page, 'from-template.docx'), 'FROMTEMPLATE'))
    check('template: the template itself is never written over', Buffer.compare(await onDisk(page, '20-template.dotx'), bytes) === 0)
    await page.close()
  }

  await Promise.all([saving, failing, conflict, downloading, leaving, launched, permission, template].map((part) =>
    part().catch((err) => check(`save: ${part.name} ran to the end`, false, err.message.split('\n')[0]))))
  const unexpected = problems.flat().filter((p) => !EXPECTED.test(p))
  check('save: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
}
