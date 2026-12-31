// Opening Word files: they are told apart from presentations by their contents, not their
// name, open in the Word screen, and load the editor only then. Every sample opens.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, fixture, openDeck, origin, pdfFixture, watch, work } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

const EDITOR_FILE = /\/assets\/(WordView|LiberationSans|Carlito)/

export default async function run() {
  const dir = wordSamples()
  const sample = (name) => path.join(dir, name)
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
  const problems = watch(page)
  const requests = []
  page.on('request', (r) => requests.push(r.url()))
  const alertText = () => page.locator('[role=alert]').innerText()

  // Presentations and PDFs never load the editor.
  await openDeck(page, fixture)
  await openDeck(page, pdfFixture)
  const early = requests.filter((u) => EDITOR_FILE.test(u))
  check('word: slides and PDFs do not load the editor', !early.length, early.join(' '))

  // Every kind of Word file opens.
  const files = fs.readdirSync(dir).filter((f) => /\.do[ct][xm]$/.test(f)).sort()
  const failed = []
  for (const file of files) {
    await openWord(page, sample(file))
    const text = await page.locator('.opendeck-word-pages').innerText().catch(() => '')
    if (await page.locator('[role=alert]').count() || !text.includes('EDITME')) failed.push(file)
  }
  check(`word: all ${files.length} samples open`, files.length >= 26 && !failed.length, failed.join(', '))
  const outside = requests.filter((u) => !u.startsWith(origin) && !/^(data|blob):/.test(u))
  check('word: nothing is fetched from another site', !outside.length, outside.slice(0, 3).join(' '))
  check('word: the tab is named after the file', await page.title() === '26-charts.docx – Opendeck', await page.title())

  // The contents decide, not the name.
  const renamed = path.join(work, 'really-word.pptx')
  fs.copyFileSync(sample('01-plain.docx'), renamed)
  await openWord(page, renamed)
  check('word: a Word file named .pptx opens as Word', await page.locator('.opendeck-word-pages').count() === 1)
  const deck = path.join(work, 'really-slides.docx')
  fs.copyFileSync(fixture, deck)
  await openDeck(page, deck)
  check('word: a presentation named .docx opens as slides', await page.locator('[aria-label="Slide 1"]').count() > 0)

  // Files that are not Word documents say so.
  const ole = path.join(work, 'old.docx')
  fs.writeFileSync(ole, Buffer.concat([Buffer.from('d0cf11e0a1b11ae1', 'hex'), Buffer.alloc(2048)]))
  await openDeck(page, ole)
  check('word: a password-protected or old file explains itself', /password.*old Office format/.test(await alertText()), await alertText())
  const junk = path.join(work, 'junk.docx')
  fs.writeFileSync(junk, 'not a zip file at all')
  await openDeck(page, junk)
  check('word: a damaged file shows an error', /Could not open the file/.test(await alertText()), await alertText())

  const unexpected = problems.filter((p) => !EXPECTED.test(p) && !/Failed to open the file/.test(p))
  check('word: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
