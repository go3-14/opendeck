// Broken and unusual pointers between the parts of a Word file, and the table buttons that
// stood on top of the text above a table. Each case comes from a real file.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { browser, check, watch, work } from '../harness.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const DOC_RELS = 'word/_rels/document.xml.rels'
const VBA_RELS = 'word/_rels/vbaProject.bin.rels'

/** A sample with some parts changed: name -> (text or undefined) => new text. */
async function variant(sample, name, changes) {
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(wordSamples(), sample)))
  for (const [part, change] of Object.entries(changes)) zip.file(part, change(await zip.file(part)?.async('string')))
  const file = path.join(work, name)
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
  return file
}
const pointer = (type, target) => (xml) => xml.replace('</Relationships>', `<Relationship Id="rId905" Type="${type}" Target="${target}"/></Relationships>`)
const pages = (page) => page.locator('.opendeck-word-pages').evaluate((el) => el.textContent)

/** Edits the file, saves it with Ctrl+S and returns the parts written, or null. */
async function editAndSave(page, file, name) {
  await openWord(page, file)
  await page.evaluate((n) => { window.__disk.pick = n }, name)
  await typeInto(page, ' LINKEDIT')
  await page.keyboard.press('Control+s')
  if (!await saveState(page, 'saved')) return null
  const bytes = await onDisk(page, name)
  fs.writeFileSync(path.join(work, `saved-${name}`), bytes)
  return JSZip.loadAsync(bytes)
}

export default async function () {
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } })
  const problems = watch(page)
  await fakeDisk(page)
  const samples = fs.readdirSync(wordSamples())
  const plain = samples.find((f) => /^01-.*\.docx$/.test(f))

  // ── Pointers to parts that are not in the file, as WPS Office leaves them ──
  for (const [label, name, changes, rels] of [
    ['of the package', 'dead-package.docx', { '_rels/.rels': pointer('http://schemas.microsoft.com/office/2006/relationships/ui/userCustomization', 'userCustomization/customUI.xml') }, '_rels/.rels'],
    ['of the document', 'dead-document.docx', { [DOC_RELS]: pointer(`${REL}/image`, 'media/gone.png') }, DOC_RELS],
  ]) {
    const file = await variant(plain, name, changes)
    const saved = await editAndSave(page, file, name).catch(() => null)
    check(`dead link ${label}: the document can be edited and saved`, saved !== null)
    const was = await JSZip.loadAsync(fs.readFileSync(file))
    check(`dead link ${label}: every part is kept`, saved !== null && Object.keys(was.files).every((n) => was.files[n].dir || saved.file(n)))
    const xml = saved ? await saved.file(rels).async('string') : ''
    check(`dead link ${label}: only the dead pointer is gone`, xml !== '' && !xml.includes('rId905')
      && (xml.match(/<Relationship\s/g) ?? []).length === (await was.file(rels).async('string')).match(/<Relationship\s/g).length - 1, xml.slice(0, 300))
  }

  // ── A missing picture the text still uses: kept, and the user is told ──────
  const used = await variant(plain, 'dead-used.docx', {
    [DOC_RELS]: pointer(`${REL}/image`, 'media/gone.png'),
    'word/document.xml': (xml) => xml.replace(/<w:body>/, `<w:body><w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="900000"/><wp:docPr id="977" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="977" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId905" xmlns:r="${REL}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`),
  })
  await openWord(page, used)
  await page.getByRole('button', { name: 'Edit', exact: true }).click()
  await page.locator('.docx-line', { hasText: 'EDITME' }).first().click()
  await page.keyboard.type('Z')
  const alert = page.getByRole('alert').filter({ hasText: 'cannot be edited here' })
  check('missing picture: the user is told why typing does nothing', await alert.waitFor({ timeout: 5000 }).then(() => true, () => false))
  check('missing picture: nothing counts as changed', await page.locator('[data-save-state="unchanged"]').count() === 1)

  // ── A macro project with its data part, as Word writes it ──────────────────
  const macros = await variant('16-macros.docm', 'word-macros.docm', {
    'word/vbaData.xml': () => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>',
    [VBA_RELS]: () => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>',
    '[Content_Types].xml': (xml) => xml.replace('</Types>', '<Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>'),
  })
  const was = await JSZip.loadAsync(fs.readFileSync(macros))
  const kept = await editAndSave(page, macros, 'word-macros.docm').catch(() => null)
  check('macros: a document with macros from Word can be saved after an edit', kept !== null)
  for (const part of [VBA_RELS, 'word/vbaProject.bin']) {
    const now = await kept?.file(part)?.async('base64')
    check(`macros: ${part} is saved unchanged`, now !== undefined && now === await was.file(part).async('base64'))
  }
  // The editor writes every XML part anew, with the same content.
  check('macros: the macro data part is kept', (await kept?.file('word/vbaData.xml')?.async('string'))?.includes('vbaSuppData') === true)
  check('macros: the type of the macro data is kept', (await kept?.file('[Content_Types].xml').async('string'))?.includes('vnd.ms-word.vbaData+xml') === true)
  if (kept) {
    const again = await editAndSave(page, path.join(work, 'saved-word-macros.docm'), 'again.docm').catch(() => null)
    check('macros: the saved copy can be edited and saved again', again !== null && Boolean(again.file(VBA_RELS)))
  }

  // ── The line above a table ─────────────────────────────────────────────────
  const cell = (t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`
  const table = await variant(plain, 'above-table.docx', {
    'word/document.xml': (xml) => xml.replace(/<w:body>/, `<w:body><w:p><w:pPr><w:spacing w:before="600" w:after="0"/></w:pPr><w:r><w:t>Attendees list</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell('CellOne')}${cell('CellTwo')}</w:tr><w:tr>${cell('CellThree')}${cell('CellFour')}</w:tr></w:tbl><w:p/>`),
  })
  await openWord(page, table)
  await page.getByRole('button', { name: 'Edit', exact: true }).click()
  const box = async (text) => {
    const at = page.locator('.docx-line', { hasText: text }).first()
    // The pages are painted again when editing starts, so a line can be replaced under us.
    for (let i = 0; i < 20; i++) {
      const r = await at.boundingBox({ timeout: 5000 }).catch(() => null)
      if (r) return r
      await page.waitForTimeout(100)
    }
    throw new Error(`no line "${text}"`)
  }
  const handle = page.locator('.docx-table-column-handle').first()
  const line = await box('Attendees list')
  await page.mouse.move(line.x + 40, line.y - 60)
  await page.mouse.move(line.x + 40, line.y + line.height / 2, { steps: 6 })
  await page.waitForTimeout(400)
  await page.mouse.click(line.x + 40, line.y + line.height / 2)
  await page.keyboard.type('QQ')
  await page.waitForTimeout(500)
  const after = await pages(page)
  check('above a table: a click on the line types into it', after.replace('QQ', '').includes('Attendees list') && after.includes('QQ'), after.slice(0, 120))
  check('above a table: the table keeps its cells', ['CellOne', 'CellTwo', 'CellThree', 'CellFour'].every((t) => after.includes(t)), after.slice(0, 200))
  const first = await box('CellOne')
  await page.mouse.move(first.x + 10, first.y + first.height / 2, { steps: 4 })
  await handle.waitFor({ timeout: 3000 }).catch(() => {})
  check('table: its buttons still show from inside the table', await handle.isVisible())
  const grip = await handle.boundingBox()
  if (grip) {
    await page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2, { steps: 6 })
    await page.waitForTimeout(300)
    check('table: the pointer can reach them', await handle.isVisible())
    await page.mouse.click(grip.x + grip.width / 2, grip.y + grip.height / 2)
    const menu = page.locator('.docx-table-menu').first()
    check('table: a click on them opens the column menu', await menu.waitFor({ timeout: 3000 }).then(() => true, () => false))
  }

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('links: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
