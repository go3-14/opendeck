// The notice above a Word document names what is kept in the file but not shown: each kind
// that is present says so, a plain document says nothing, and Dismiss removes it.
import fs from 'node:fs'
import path from 'node:path'
import { pathToFileURL } from 'node:url'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { check, browser, watch, work, root, finish } from '../harness.mjs'
import { openWord, wordSamples } from '../word/open.mjs'

const NOTICE = 'Not shown here:'

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } })
  const problems = watch(page)
  const notice = () => page.locator('[role=status]', { hasText: NOTICE })
  // The scan runs after the pages are drawn; wait a moment so an absent notice means absent.
  const settleNotice = () => page.waitForTimeout(1200)
  const noticeText = async () => {
    await settleNotice()
    return (await notice().count()) ? (await notice().innerText()).trim() : ''
  }

  // Each kind of content the editor does not show is named.
  const expect = [
    ['24-unusual.docx', 'an embedded document'],
    ['14-comments.docx', 'comments'],
    ['16-macros.docm', 'macros (they never run here)'],
    ['15-tracked-changes.docx', 'tracked deletions'],
  ]
  for (const [file, words] of expect) {
    await openWord(page, sample(file))
    const text = await noticeText()
    check(`word notice: ${file} names ${words}`, text.includes(`${NOTICE} ${words}`), text)
  }
  // Plain documents and supported charts show no notice.
  for (const file of ['01-plain.docx', '02-styles.docx', '13-chart.docx']) {
    await openWord(page, sample(file))
    const text = await noticeText()
    check(`word notice: ${file} shows no notice`, !text, text)
  }

  // Dismiss removes the notice.
  await openWord(page, sample('14-comments.docx'))
  await notice().waitFor({ timeout: 5000 })
  await notice().getByRole('button', { name: 'Dismiss' }).click()
  await settleNotice()
  check('word notice: Dismiss removes the notice', (await notice().count()) === 0)

  // Literal words in the text are not tags. A hidden run with val="0" is shown.
  const plain = strFromU8(unzipSync(new Uint8Array(fs.readFileSync(sample('01-plain.docx'))))['word/document.xml'])
  const variant = (name, bodyXml) => {
    const parts = unzipSync(new Uint8Array(fs.readFileSync(sample('01-plain.docx'))))
    parts['word/document.xml'] = strToU8(plain.replace('<w:body>', `<w:body>${bodyXml}`))
    const file = path.join(work, name)
    fs.writeFileSync(file, zipSync(parts))
    return file
  }
  const literal = variant('literal.docx', '<w:p><w:r><w:t xml:space="preserve">Literal: w:altChunk and &lt;w:vanish/&gt; and w:del words.</w:t></w:r></w:p>')
  await openWord(page, literal)
  const literalText = await noticeText()
  check('word notice: literal words in the text show no notice', !literalText, literalText)

  const zeroHidden = variant('hidden-zero.docx', '<w:p><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t xml:space="preserve">Shown run VAL_ZERO</w:t></w:r></w:p>')
  await openWord(page, zeroHidden)
  const zeroText = await noticeText()
  check('word notice: hidden text with val="0" shows no notice', !zeroText, zeroText)
  const onHidden = variant('hidden-on.docx', '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">Hidden run VAL_ON</w:t></w:r></w:p>')
  await openWord(page, onHidden)
  check('word notice: hidden text names hidden text', (await noticeText()).includes(`${NOTICE} hidden text.`))

  // Timing: the scan on the long report must stay quick. Node runs the same module; the
  // DOMParser stub is needed only because unzip.js also loads xml.js, which uses it at import.
  globalThis.DOMParser ??= class {}
  const { scanWord } = await import(pathToFileURL(path.join(root, 'src', 'word', 'scan.ts')).href)
  const longBytes = fs.readFileSync(sample('25-long-report.docx'))
  const buffer = longBytes.buffer.slice(longBytes.byteOffset, longBytes.byteOffset + longBytes.byteLength)
  const started = performance.now()
  const longFound = await scanWord(buffer)
  const ms = performance.now() - started
  console.log(`      scanWord(25-long-report.docx): ${ms.toFixed(1)} ms, found: ${JSON.stringify(longFound)}`)
  check('word notice: scanWord on the long report takes under 150 ms', ms < 150, `${ms.toFixed(1)} ms`)

  check('word notice: no console errors', !problems.filter((p) => !/No font file|hyphenation/.test(p)).length, problems.slice(0, 3).join(' | '))
  await page.close()
}
