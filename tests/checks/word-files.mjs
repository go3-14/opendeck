// Files made and read by the Word screen: a new blank document (start screen and More menu,
// paper size by language, typing at once, styles, lists, saving), templates saved as
// documents, macro projects kept through an edit, and documents that ask not to be edited.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { asDocument, savedName } from '../../src/word/template.ts'
import { blankWord, paperFor } from '../../src/lib/newWord.ts'
import { base, browser, check, menuItem, openMenu, watch, work } from '../harness.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

const PAGE = '.docx-page'
const COUNTER = 'button[aria-label^="Go to page"]'
const NEW = 'New Word document'

/** The bytes the open editor would write (the same lookup as the damage check). */
async function editorSave(page) {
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

/** Runs an editor command (see EditorCommand in the library's types) on the open document. */
async function execute(page, command) {
  return page.evaluate(async (cmd) => {
    const element = document.querySelector('.opendeck-word-pages')
    let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
    const canExec = (v) => v && typeof v === 'object' && typeof v.exec === 'function' && typeof v.save === 'function'
    for (; fiber; fiber = fiber.return) {
      const value = fiber.memoizedProps?.value
      const found = canExec(value) ? value : value && typeof value === 'object' ? Object.values(value).find(canExec) : null
      const exec = found ?? null
      if (exec) { const r = exec.exec(cmd); return { ok: r?.ok ?? null, changed: r?.changed ?? null } }
      for (let hook = fiber.memoizedState; hook && typeof hook === 'object'; hook = hook.next) {
        if (canExec(hook.memoizedState)) { const r = hook.memoizedState.exec(cmd); return { ok: r?.ok ?? null, changed: r?.changed ?? null } }
      }
    }
    return null
  }, command)
}

/** The parts of a package, read as bytes, by name. */
async function parts(bytes) {
  const zip = await JSZip.loadAsync(bytes)
  const out = {}
  for (const name of Object.keys(zip.files)) if (!zip.files[name].dir) out[name] = await zip.file(name).async('uint8array')
  return out
}
const text = (u8) => Buffer.from(u8).toString('utf8')
const same = (a, b) => a && b && Buffer.compare(Buffer.from(a), Buffer.from(b)) === 0

/** A copy of a sample with its settings.xml changed by `edit`. */
async function withSettings(source, target, edit) {
  const zip = await JSZip.loadAsync(fs.readFileSync(source))
  zip.file('word/settings.xml', edit(await zip.file('word/settings.xml').async('string')))
  fs.writeFileSync(target, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
  return target
}
/** Puts a protection element into settings, where Word keeps it (before defaultTabStop). */
const protect = (element) => (xml) => xml
  .replace(/<w:documentProtection[^>]*\/>/, '')
  .replace('<w:defaultTabStop', `${element}<w:defaultTabStop`)
/** Adds writeProtection first, as Word writes it. */
const writeProtect = (element) => (xml) => xml.replace(/(<w:settings[^>]*>)/, `$1${element}`)

const paperRatio = (box) => box.height / box.width
const LETTER = 11 / 8.5
const A4 = 297 / 210

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)

  // ── The blank document's parts (no browser) ─────────────────────────────────
  const blank = await parts(await blankWord('en-US'))
  const blankStyles = text(blank['word/styles.xml'])
  const needed = ['Normal', 'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Title', 'Subtitle', 'Quote', 'NoSpacing', 'ListParagraph',
    'TableNormal', 'TableGrid', 'Hyperlink', 'Header', 'Footer']
  const missing = needed.filter((id) => !blankStyles.includes(`w:styleId="${id}"`))
  check('blank: the styles a new Word document has are there', !missing.length, missing.join(' '))
  check('blank: Heading 1 is named "heading 1" and sits at outline level 1', /w:name w:val="heading 1"/.test(blankStyles) && /w:styleId="Heading1"[\s\S]*?w:outlineLvl w:val="0"/.test(blankStyles))
  check('blank: body text is 11 pt with 8 pt after and 1.08 line spacing',
    /<w:sz w:val="22"\/>/.test(blankStyles) && /<w:spacing w:after="160" w:line="259" w:lineRule="auto"\/>/.test(blankStyles)
    && /<a:minorFont><a:latin typeface="Calibri"/.test(text(blank['word/theme/theme1.xml'])))
  const blankBody = text(blank['word/document.xml'])
  check('blank: margins are 2.54 cm', /w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/.test(blankBody))
  check('blank: settings ask for Word 2013 and later (compatibility mode 15)',
    /w:name="compatibilityMode" w:uri="http:\/\/schemas.microsoft.com\/office\/word" w:val="15"/.test(text(blank['word/settings.xml'])))
  const names = Object.values(blank).map((u8) => text(u8)).join('\n')
  check('blank: no author or last editor is written', !/<dc:creator>[^<]|<cp:lastModifiedBy>[^<]|<Company>[^<]/.test(names))
  check('blank: Letter for the US, A4 for Germany',
    paperFor('en-US').width === 12240 && paperFor('en-US').height === 15840 && paperFor('de-DE').width === 11906 && paperFor('de-DE').height === 16838)
  const french = await parts(await blankWord('fr-CA'))
  check('blank: the page size in the file follows the language', /w:pgSz w:w="12240" w:h="15840"/.test(text(french['word/document.xml'])))

  const page = await browser.newPage({ viewport: { width: 1280, height: 860 } })
  const problems = watch(page)
  const hasButton = (label) => page.getByRole('button', { name: label, exact: true }).count().then((n) => n > 0)
  const pagesText = () => page.locator('.opendeck-word-pages').innerText().catch(() => '')

  // ── Start screen ────────────────────────────────────────────────────────────
  await page.goto(base)
  await page.waitForSelector('h1:has-text("Open a file")')
  const beside = await page.evaluate(() => {
    const buttons = [...document.querySelectorAll('button')]
    const find = (label) => buttons.find((b) => b.textContent.trim() === label)
    const choose = find('Choose file')
    const fresh = find('New Word document')
    return Boolean(choose && fresh && choose.parentElement === fresh.parentElement)
  })
  check('start: "New Word document" sits beside "Choose file"', beside)
  await page.getByRole('button', { name: 'Choose file', exact: true }).focus()
  await page.keyboard.press('Tab')
  const onNew = await page.evaluate(() => document.activeElement?.textContent.trim() === 'New Word document')
  check('start: Tab from "Choose file" reaches "New Word document"', onNew)
  await page.keyboard.press('Enter')
  await page.waitForSelector(PAGE)
  check('start: Enter on the keyboard opens a blank document', await page.title() === 'Document.docx – Opendeck', await page.title())

  // ── The new document ────────────────────────────────────────────────────────
  check('new: one page', await page.locator(PAGE).count() === 1, `${await page.locator(PAGE).count()} pages`)
  await page.waitForFunction((sel) => /\/ 1\b/.test(document.querySelector(sel)?.textContent || ''), COUNTER, { timeout: 30000 }).catch(() => {})
  check('new: the page counter reads 1 / 1', /1 \/ 1/.test(await page.locator(COUNTER).innerText()), await page.locator(COUNTER).innerText())
  check('new: opens for editing at once (Done is shown, Edit is not)', await hasButton('Done') && !(await hasButton('Edit')))
  check('new: the file is not locked', (await page.getByText('Locked against editing').count()) === 0)
  await page.keyboard.type('Typed at once')
  await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('Typed at once'), null, { timeout: 10000 }).catch(() => {})
  check('new: typing works without a click', (await pagesText()).includes('Typed at once'), (await pagesText()).slice(0, 80))
  check('new: typing marks the document not saved', await page.locator('[data-save-state="changed"]').count() === 1)

  // A list made in the new document must save well: the editor writes its numbering part.
  await page.keyboard.press('Enter')
  const list = await execute(page, { type: 'toggleList', kind: 'bullet' })
  await page.keyboard.type('a bullet')
  await page.keyboard.press('Enter')
  await page.keyboard.type('a second line')
  const saved = await editorSave(page)
  check('new: the editor saves the blank document', Boolean(saved) && saved.length > 1000)
  const got = saved && await parts(saved)
  const body = got ? text(got['word/document.xml']) : ''
  check('new: the list command changed the document', list?.ok === true && list?.changed === true, JSON.stringify(list))
  check('new: the list is saved with its numbering part', Boolean(got?.['word/numbering.xml']) && /<w:numPr>/.test(body)
    && text(got['[Content_Types].xml']).includes('wordprocessingml.numbering+xml'))
  check('new: the saved text is all there', body.includes('Typed at once') && body.includes('a second line'))
  if (saved) {
    const reopened = path.join(work, 'new-saved.docx')
    fs.writeFileSync(reopened, saved)
    await openWord(page, reopened)
    check('new: the saved copy opens again with its text', (await pagesText()).includes('a second line'))
  }

  // ── Paper size by language ─────────────────────────────────────────────────
  const sizeFor = async (locale) => {
    const ctx = await browser.newContext({ locale, viewport: { width: 1280, height: 860 } })
    const p = await ctx.newPage()
    await p.goto(base)
    await p.getByRole('button', { name: NEW, exact: true }).click()
    await p.waitForSelector(PAGE)
    // The page is drawn again once its fonts are in, so read it when it has a size.
    const size = await p.waitForFunction((selector) => {
      const r = document.querySelector(selector)?.getBoundingClientRect()
      return r && r.height > 0 && r.width > 0 ? { height: r.height, width: r.width } : null
    }, PAGE)
    const box = await size.jsonValue()
    await ctx.close()
    return paperRatio(box)
  }
  const letter = ['en-US', 'en-CA', 'es-MX', 'fr-CA']
  const a4 = ['de-DE', 'en-GB', 'fr-FR']
  const ratios = {}
  for (const locale of [...letter, ...a4]) ratios[locale] = await sizeFor(locale)
  const wrongLetter = letter.filter((l) => Math.abs(ratios[l] - LETTER) > 0.02)
  const wrongA4 = a4.filter((l) => Math.abs(ratios[l] - A4) > 0.02)
  check('paper: Letter for en-US, en-CA, es-MX and fr-CA', !wrongLetter.length, wrongLetter.map((l) => `${l} ${ratios[l].toFixed(3)}`).join(' '))
  check('paper: A4 for de-DE, en-GB and fr-FR', !wrongA4.length, wrongA4.map((l) => `${l} ${ratios[l].toFixed(3)}`).join(' '))

  // ── More menu: the same action, from an open document ───────────────────────
  await openWord(page, sample('01-plain.docx'))
  await openMenu(page)
  const items = await page.locator('[role=menu][data-open] [role^=menuitem]').allInnerTexts()
  const at = items.findIndex((t) => t.includes('Open another file'))
  check('menu: "New Word document" comes right after "Open another file…"', at >= 0 && items[at + 1]?.trim() === NEW, items.join(' | '))
  await menuItem(page, NEW).click()
  await page.waitForSelector(`${PAGE}`)
  await page.waitForFunction(() => document.title === 'Document.docx – Opendeck', null, { timeout: 15000 }).catch(() => {})
  check('menu: an unchanged document is replaced by a blank one', await page.title() === 'Document.docx – Opendeck' && (await pagesText()).indexOf('EDITME') === -1)
  check('menu: the blank document opens for editing', await hasButton('Done'))

  // Unsaved changes: the blank document waits until the leave question is answered.
  await openWord(page, sample('02-styles.docx'))
  await typeInto(page, 'UNSAVED WORK')
  await openMenu(page)
  await menuItem(page, NEW).click()
  await page.waitForTimeout(800)
  check('menu: unsaved changes stay on screen until the question is answered', (await pagesText()).includes('UNSAVED WORK') && await page.title() !== 'Document.docx – Opendeck')

  // ── Templates ───────────────────────────────────────────────────────────────
  check('template: savedName makes .docx and .docm names',
    savedName('report.dotx') === 'report.docx' && savedName('REPORT.DOTM') === 'REPORT.docm' && savedName('notes.docx') === 'notes.docx' && savedName('a.dot') === 'a.dot',
    [savedName('report.dotx'), savedName('REPORT.DOTM')].join(' '))
  const template = fs.readFileSync(sample('20-template.dotx'))
  const macroTemplate = fs.readFileSync(sample('21-template-macros.dotm'))
  const plain = fs.readFileSync(sample('01-plain.docx'))
  const asBuf = (b) => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)
  const converted = await asDocument(asBuf(template))
  const before = await parts(template)
  const after = await parts(converted)
  const changedParts = Object.keys(before).filter((n) => !same(before[n], after[n]))
  const types = text(after['[Content_Types].xml'])
  check('template: a .dotx becomes a document, other parts unchanged',
    changedParts.join() === '[Content_Types].xml' && types.includes('wordprocessingml.document.main+xml') && !types.includes('wordprocessingml.template.main+xml'),
    changedParts.join(','))
  const macroConverted = await parts(await asDocument(asBuf(macroTemplate)))
  check('template: a macro template becomes a macro document',
    text(macroConverted['[Content_Types].xml']).includes('application/vnd.ms-word.document.macroEnabled.main+xml'))
  const plainBuf = asBuf(plain)
  check('template: a document comes back as the same bytes', (await asDocument(plainBuf)) === plainBuf)
  const tplCopy = path.join(work, 'converted.docx')
  fs.writeFileSync(tplCopy, Buffer.from(converted))
  await openWord(page, tplCopy)
  check('template: the converted copy opens as a document', (await page.locator(PAGE).count()) === 1)

  // Through the Save button: the dialog suggests a document, and a document is written.
  const saver = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  await fakeDisk(saver)
  for (const [file, suggested, type] of [
    ['20-template.dotx', '20-template.docx', 'wordprocessingml.document.main+xml'],
    ['21-template-macros.dotm', '21-template-macros.docm', 'ms-word.document.macroEnabled.main+xml'],
  ]) {
    await openWord(saver, sample(file))
    await saver.evaluate((name) => { window.__disk.pick = name }, suggested)
    await typeInto(saver, ' FROMTEMPLATE')
    await saver.keyboard.press('Control+s')
    const ok = await saveState(saver, 'saved')
    const saved = ok ? await parts(await onDisk(saver, suggested)) : null
    const was = await parts(fs.readFileSync(sample(file)))
    check(`template: saving ${file} suggests ${suggested}`, (await saver.evaluate(() => window.__disk.picks.at(-1))) === suggested)
    check(`template: saving ${file} writes a document with the edit`, saved !== null && text(saved['[Content_Types].xml']).includes(type)
      && !/template[.\w]*main\+xml/i.test(text(saved['[Content_Types].xml'])) && text(saved['word/document.xml']).includes('FROMTEMPLATE'))
    check(`template: saving ${file} keeps every part`, saved !== null && Object.keys(was).every((n) => n in saved)
      && (!was['word/vbaProject.bin'] || same(was['word/vbaProject.bin'], saved['word/vbaProject.bin'])))
  }
  await saver.close()

  // ── Macro projects keep their macros through an edit ────────────────────────
  for (const file of ['16-macros.docm', '21-template-macros.dotm']) {
    const source = fs.readFileSync(sample(file))
    await openWord(page, sample(file))
    await typeInto(page, ` edited ${file}`)
    const out = await editorSave(page)
    const was = await parts(source)
    const now = out && await parts(out)
    const vba = 'word/vbaProject.bin'
    const relsName = 'word/_rels/document.xml.rels'
    const vbaType = (u8) => text(u8['[Content_Types].xml']).match(/<(?:Override|Default)\b[^>]*(?:vbaProject|Extension="bin")[^>]*\/>/)?.[0]
    check(`macros: ${file} keeps the project bytes after an edit`, Boolean(now) && same(was[vba], now?.[vba]), `${was[vba]?.length} vs ${now?.[vba]?.length}`)
    check(`macros: ${file} keeps the project relationship`, now && text(now[relsName]).includes('vbaProject.bin') && text(was[relsName]).includes('vbaProject.bin'))
    check(`macros: ${file} keeps the macro content type`, now && vbaType(now) && vbaType(now) === vbaType(was), `${vbaType(was)} vs ${now && vbaType(now)}`)
    check(`macros: ${file} keeps its main type`, now && text(now['[Content_Types].xml']).includes(file.endsWith('.docm') ? 'macroEnabled.main+xml' : 'macroEnabledTemplate.main+xml'))
  }

  // ── Locked files ────────────────────────────────────────────────────────────
  const locks = [
    ['readOnly enforced', protect('<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'), true],
    ['readOnly not enforced', protect('<w:documentProtection w:edit="readOnly" w:enforcement="0"/>'), false],
    ['forms enforced', protect('<w:documentProtection w:edit="forms" w:enforcement="1"/>'), true],
    ['comments enforced', protect('<w:documentProtection w:edit="comments" w:enforcement="1"/>'), true],
    ['trackedChanges enforced', protect('<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>'), true],
    ['write protection recommended', writeProtect('<w:writeProtection w:recommended="1"/>'), false],
  ]
  for (const [label, edit, locked] of locks) {
    const file = await withSettings(sample('01-plain.docx'), path.join(work, `lock-${label.replace(/\W+/g, '-')}.docx`), edit)
    await openWord(page, file)
    const isLocked = (await page.getByText('Locked against editing').count()) > 0
    const hasEdit = await hasButton('Edit')
    const readable = (await pagesText()).includes('EDITME')
    check(`locked: ${label} is ${locked ? 'locked' : 'editable'}`, isLocked === locked && hasEdit === !locked && readable,
      `locked text ${isLocked}, Edit ${hasEdit}, readable ${readable}`)
  }

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('files: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
