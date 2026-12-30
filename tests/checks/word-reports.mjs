// Editing long reports: headers and footers, footnotes, contents tables, fields, sections and
// the 200-page report. Each change is read from the file Ctrl+S writes; nothing else in the
// file may change, and undo must bring the original back.
import fs from 'node:fs'
import path from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import { browser, check, menuItem, openMenu, watch, work } from '../harness.mjs'
import { damage } from '../word/damage.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, saveState, wordSamples } from '../word/open.mjs'

const PAGES = '.opendeck-word-pages'
const COUNTER = 'button[aria-label^="Go to page"]'
const UPDATE = 'Update table of contents'
const part = (bytes, name) => { const f = unzipSync(bytes)[name]; return f ? strFromU8(f) : '' }
const body = (bytes) => part(bytes, 'word/document.xml')
const count = (text, re) => (text.match(re) || []).length
const list = (all) => all.slice(0, 4).join(' | ')
const lineOf = (page, text) => page.locator(`${PAGES} .docx-line`, { hasText: text }).first()

const laidOut = (page) => page.waitForFunction((s) => /\/ \d/.test(document.querySelector(s)?.textContent || ''), COUNTER, { timeout: 90000 })
const pageTotal = async (page) => { await laidOut(page); return Number((await page.locator(COUNTER).innerText()).split('/')[1]) }

async function goToPage(page, n) {
  await page.keyboard.press('Control+g')
  await page.getByRole('textbox', { name: /page/i }).fill(String(n))
  await page.keyboard.press('Enter')
  await page.waitForFunction(([s, want]) => (document.querySelector(s)?.textContent || '').startsWith(`${want} /`), [COUNTER, n], { timeout: 30000 })
}

async function save(page) {
  await page.keyboard.press('Control+s')
  if (!await saveState(page, 'saved', 30000)) throw new Error(`not saved: ${await page.locator('[role=alert]').allInnerTexts()}`)
  return onDisk(page, 'saved.docx')
}

async function undoAll(page) {
  const undo = page.getByRole('button', { name: /^Undo/ })
  for (let i = 0; i < 60 && await undo.isEnabled(); i++) { await undo.click(); await page.waitForTimeout(120) }
}

export default async function run() {
  const dir = wordSamples()
  const original = (name) => fs.readFileSync(path.join(dir, name))
  const problems = []

  /** Opens a sample; `edit` false stays in reading mode. */
  async function open(name, edit = true) {
    const page = await browser.newPage({ viewport: { width: 1400, height: 1000 } })
    await fakeDisk(page)
    problems.push(watch(page))
    await openWord(page, path.join(dir, name))
    await laidOut(page)
    if (edit) {
      await page.getByRole('button', { name: 'Edit', exact: true }).click()
      await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
    }
    return page
  }
  const undone = async (page, name, label) => {
    await undoAll(page)
    const left = damage(original(name), await save(page))
    check(`reports: undo after ${label} brings back the original`, !left.length, list(left))
  }

  async function headers() {
    const name = '08-headers-footers.docx'
    const reading = await open(name, false)
    await lineOf(reading, 'MK_HEADER_FIRST_1').dblclick()
    await reading.keyboard.type('NOTHING')
    await reading.waitForTimeout(300)
    check('reports: in reading mode a header cannot be typed in', !(await reading.locator(PAGES).innerText()).includes('NOTHING')
      && await reading.locator('[data-save-state]').getAttribute('data-save-state') === 'unchanged')
    await reading.close()

    const page = await open(name)
    for (const [n, marker, typed] of [[1, 'MK_HEADER_FIRST_1', ' ONFIRST'], [2, 'MK_HEADER_EVEN_1', ' ONEVEN'], [3, 'MK_HEADER_1 ', ' ONODD']]) {
      await goToPage(page, n)
      await lineOf(page, marker).dblclick()
      await page.keyboard.press('End')
      await page.keyboard.type(typed)
      await page.waitForTimeout(200)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(200)
    }
    const saved = await save(page)
    const holding = (word) => Object.keys(unzipSync(saved)).filter((f) => part(saved, f).includes(word))
    const homes = ['ONFIRST', 'ONEVEN', 'ONODD'].map(holding)
    check('reports: first, even and odd page headers are each saved in their own part',
      homes.every((h) => h.length === 1 && /^word\/header\d\.xml$/.test(h[0])) && new Set(homes.flat()).size === 3, JSON.stringify(homes))
    const other = damage(original(name), saved).filter((d) => !/^word\/header\d\.xml: (lost|gained) .*MK_HEADER/.test(d))
    check('reports: typing in headers changes nothing else, page number fields included', !other.length, list(other))
    await undone(page, name, 'typing in headers')
    await page.close()
  }

  async function notes() {
    const name = '09-footnotes-endnotes.docx'
    const page = await open(name)
    // The mark follows "A third footnote sits at the end of this sentence."
    await lineOf(page, 'A third footnote').click()
    await page.keyboard.press('Home')
    await page.keyboard.type('BEFORE ')
    let saved = await save(page)
    check('reports: typing before a footnote mark moves it along', /BEFORE [\s\S]*?this sentence\.[\s\S]*?<w:footnoteReference[^>]*w:id="3"/.test(body(saved)))
    let other = damage(original(name), saved).filter((d) => !/^word\/document\.xml: .*A third footnote/.test(d) && !/^word\/document\.xml: .*BEFORE/.test(d))
    check('reports: and changes nothing else', !other.length, list(other))
    await undone(page, name, 'typing before a footnote mark')

    await lineOf(page, 'MK_FOOTNOTE_1').click()
    await page.keyboard.press('End')
    await page.keyboard.type(' NOTETEXT')
    saved = await save(page)
    other = damage(original(name), saved).filter((d) => !/^word\/footnotes\.xml: (lost|gained) .*(MK_FOOTNOTE_1|citation|NOTETEXT)/.test(d))
    check('reports: text typed in a footnote is saved there and nowhere else', part(saved, 'word/footnotes.xml').includes('NOTETEXT') && !other.length, list(other))
    await undone(page, name, 'typing in a footnote')
    await page.close()

    const remove = await open(name)
    // Puts the caret just after the first mark: the mark is one character in the paragraph.
    await lineOf(remove, 'First footnote reference').click()
    const placed = await remove.evaluate(() => {
      const element = document.querySelector('.opendeck-word-pages')
      let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
      const isEditor = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.getParagraphText === 'function'
      let editor = null
      for (; fiber && !editor; fiber = fiber.return) {
        const v = fiber.memoizedProps?.value
        editor = isEditor(v) ? v : v && typeof v === 'object' ? Object.values(v).find(isEditor) ?? null : null
      }
      const { paragraphId } = editor.surface.state().selection.head
      const at = editor.getParagraphText(paragraphId).text.indexOf('follows here.') + 'follows here.'.length
      editor.surface.setSelection({ anchor: { paragraphId, offset: at }, head: { paragraphId, offset: at + 1 } })
      return at
    })
    await remove.keyboard.press('Delete')
    await remove.waitForTimeout(400)
    saved = await save(remove)
    const marks = [...body(saved).matchAll(/<w:footnoteReference[^>]*w:id="(\d+)"/g)].map((m) => m[1])
    check('reports: deleting a footnote mark removes that note and keeps the others', placed > 20 && marks.length === 2
      && body(saved).includes('First footnote reference follows here.') && part(saved, 'word/footnotes.xml').includes('MK_FOOTNOTE_3'), marks.join(','))
    await undone(remove, name, 'deleting a footnote')
    await remove.close()
  }

  /** Heading text -> page number, as the contents table in a file has it. */
  const contents = (bytes) => new Map((body(bytes).match(/<w:p[ >][\s\S]*?<\/w:p>/g) || [])
    .filter((p) => /w:pStyle w:val="TOC\d"/.test(p))
    .map((p) => p.replace(/<w:tab\/>/g, '\t').replace(/<w:instrText[\s\S]*?<\/w:instrText>/g, '').replace(/<[^>]+>/g, '').match(/^(.*?)\t(\d+)\s*$/))
    .filter(Boolean).map((m) => [m[1].trim(), Number(m[2])]))

  async function contentsTable() {
    const name = '10-toc.docx'
    const reading = await open(name, false)
    await openMenu(reading)
    check('reports: reading mode does not offer to update the contents', await menuItem(reading, UPDATE).count() === 0)
    await reading.keyboard.press('Escape')
    await reading.waitForTimeout(300)
    await lineOf(reading, 'Conclusion').click()
    check('reports: a click on a contents entry goes to the heading', await reading.waitForFunction((s) => /^2 \//.test(document.querySelector(s)?.textContent || ''), COUNTER, { timeout: 8000 }).then(() => true, () => false),
      await reading.locator(COUNTER).innerText())
    await reading.close()

    const plain = await open('01-plain.docx')
    await openMenu(plain)
    check('reports: a document without a contents table does not offer it', await menuItem(plain, UPDATE).count() === 0)
    await plain.close()

    const page = await open(name)
    await page.getByRole('navigation', { name: 'Outline' }).getByText('Results', { exact: true }).click()
    await page.waitForTimeout(500)
    await page.locator(`${PAGES} .docx-line`, { hasText: /^Results$/ }).last().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' RENAMED')
    await page.waitForTimeout(300)
    await openMenu(page)
    await menuItem(page, UPDATE).click()
    await page.waitForTimeout(1000)
    const saved = await save(page)
    const now = contents(saved)
    check('reports: updating the contents takes over a renamed heading', now.has('Results RENAMED') && now.size === 8, [...now].join(' | '))
    check('reports: and its page numbers fit the document', [...now.values()].every((n) => n >= 1 && n <= 2), [...now.values()].join(','))
    await undone(page, name, 'updating the contents')
    await page.close()
  }

  async function fields() {
    const name = '11-fields.docx'
    const page = await open(name)
    for (const text of ['MK_FIELD_DATE_1', 'second caption', 'MK_FIELD_MERGE_1', 'Page field in body']) {
      await lineOf(page, text).click()
      await page.keyboard.press('End')
      await page.keyboard.type(' TYPED')
    }
    const saved = await save(page)
    const codes = (bytes) => [...body(bytes).matchAll(/<w:instrText[^>]*>([^<]+)</g)].map((m) => m[1]).join('|')
    check('reports: typing beside fields keeps every field', count(body(saved), /TYPED/g) === 4 && codes(saved) === codes(original(name)))
    check('reports: a date field does not change by itself', body(saved).includes('January 15, 2026') && body(saved).includes('09:00'))
    // Each typed text replaces the text it was added to: that pair, or a new run, is allowed.
    const changes = damage(original(name), saved)
    const typedTexts = changes.filter((d) => d.includes('TYPED')).join('\n')
    const other = changes.filter((d) => !d.includes('TYPED') && !/: gained \d+x \/document\/body\/p\/r(\/t)? \[(xml:space=preserve)?\]$/.test(d) && !typedTexts.includes(/: lost .*"([^"]+)"$/.exec(d)?.[1] ?? '\0'))
    check('reports: and changes nothing else', !other.length, list(other))
    await undone(page, name, 'typing beside fields')
    await page.close()
  }

  async function sections() {
    const name = '19-sections.docx'
    const page = await open(name)
    // Name and attributes of each setting, in any attribute order.
    const setup = (bytes) => [...body(bytes).matchAll(/<w:(pgSz|pgMar|cols)\b([^>]*?)\/?>/g)]
      .map(([, tag, attributes]) => `${tag} ${(attributes.match(/[\w:]+="[^"]*"/g) || []).sort().join(' ')}`).join('\n')
    for (const n of [1, 2, 3, 4]) {
      await lineOf(page, `MK_SECTION_${n}`).scrollIntoViewIfNeeded().catch(() => {})
      await goToPage(page, n)
      await lineOf(page, `MK_SECTION_${n}`).click()
      await page.keyboard.press('Home')
      await page.keyboard.type(`INSECTION${n} `)
    }
    let saved = await save(page)
    check('reports: text typed in each section is saved', [1, 2, 3, 4].every((n) => body(saved).includes(`INSECTION${n}`)))
    check('reports: every section keeps its paper, margins and columns', setup(saved) === setup(original(name)), `${setup(original(name))}\n  now\n${setup(saved)}`)
    await undone(page, name, 'typing in sections')

    // From the start of the landscape section back into the one before it.
    await goToPage(page, 2)
    await lineOf(page, 'MK_SECTION_2').click()
    await page.keyboard.press('Home')
    for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowLeft')
    await page.keyboard.press('Delete')
    await page.waitForTimeout(400)
    saved = await save(page)
    check('reports: deleting across a section break keeps the text and the two-column section',
      [1, 2, 3, 4].every((n) => body(saved).includes(`MK_SECTION_${n}`)) && /<w:cols[^>]*w:num="2"/.test(body(saved)), setup(saved))
    await undone(page, name, 'deleting across a section break')

    // Page breaks, by button and by key.
    const plain = await open('01-plain.docx')
    const before = await pageTotal(plain)
    await lineOf(plain, 'EDITME').click()
    await plain.keyboard.press('End')
    await plain.getByRole('button', { name: 'Page break' }).click()
    await plain.keyboard.press('Control+Enter')
    await plain.waitForTimeout(500)
    saved = await save(plain)
    check('reports: the button and Ctrl+Enter each add a page', await pageTotal(plain) === before + 2 && count(body(saved), /<w:br w:type="page"\/>/g) === 2)
    await undone(plain, '01-plain.docx', 'page breaks')
    await plain.close()
    await page.close()
  }

  async function longReport() {
    const name = '25-long-report.docx'
    const page = await open(name)
    const total = await pageTotal(page)
    await goToPage(page, 150)
    // The first full line of text on page 150.
    const target = page.locator(`${PAGES} .docx-page`).filter({ hasText: /Page 14\d of/ }).locator('.docx-line').filter({ hasText: /\w+ \w+ \w+ \w+ \w+/ }).nth(2)
    await target.click()
    await page.keyboard.press('Home')
    await page.keyboard.type('ONPAGE150 ')
    const t = Date.now()
    const saved = await save(page)
    const took = Date.now() - t
    check('reports: the 200-page report saves in under 5 seconds', took < 5000, `${took} ms`)
    const changes = damage(original(name), saved)
    check('reports: typing on page 150 changes only that paragraph', body(saved).includes('ONPAGE150') && changes.length === 2 && changes.some((c) => c.includes('ONPAGE150')), list(changes))
    const file = path.join(work, 'long-again.docx')
    fs.writeFileSync(file, saved)

    // Updating its contents: each number must be the page its heading is really on.
    await openMenu(page)
    await menuItem(page, UPDATE).click()
    await page.waitForTimeout(500)
    await page.waitForFunction((s) => /\/ \d/.test(document.querySelector(s)?.textContent || ''), COUNTER, { timeout: 60000 })
    const written = contents(await save(page))
    const real = await page.evaluate(() => {
      const element = document.querySelector('.opendeck-word-pages')
      let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
      const isEditor = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.getParagraphText === 'function'
      let editor = null
      for (; fiber && !editor; fiber = fiber.return) {
        const v = fiber.memoizedProps?.value
        editor = isEditor(v) ? v : v && typeof v === 'object' ? Object.values(v).find(isEditor) ?? null : null
      }
      const found = []
      for (const sheet of editor.surface.layout().pages) for (const f of sheet.fragments) {
        if (f.kind !== 'paragraph' || f.fragmentIndex !== 0 || !/^Heading[12]$/.test(f.styleId || '')) continue
        found.push([editor.getParagraphText(f.paragraphId).text.trim(), sheet.pageFieldSource?.pageNumber])
      }
      return found
    })
    const wrong = real.filter(([text, n]) => written.get(text) !== n)
    check(`reports: all ${real.length} contents numbers are the pages the headings are on`, real.length >= 100 && !wrong.length, wrong.slice(0, 4).map(([text, n]) => `${text}: ${written.get(text)}, really ${n}`).join(' | '))
    await undoAll(page)
    const left = damage(original(name), await save(page))
    check('reports: undo after all this brings back the original report', !left.length, list(left))
    await page.close()

    const again = await browser.newPage({ viewport: { width: 1400, height: 1000 } })
    problems.push(watch(again))
    await openWord(again, file)
    check('reports: the saved report opens again with as many pages', Math.abs(await pageTotal(again) - total) <= 1)
    await again.close()
  }

  await Promise.all([headers, notes, contentsTable, fields, sections, longReport].map((test) =>
    test().catch((err) => check(`reports: ${test.name} ran to the end`, false, err.message.split('\n')[0]))))
  const unexpected = problems.flat().filter((p) => !EXPECTED.test(p))
  check('reports: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
}
