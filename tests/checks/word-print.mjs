// Printing Word files: every page, laid out as on screen, as real text on a sheet of the
// right size, in the document's own colours.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, watch, work } from '../harness.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

/**
 * Prints to a PDF file (the browser then reports "afterprint", as closing the dialog does)
 * and returns the sheet sizes (points) and text of each page.
 */
async function printed(page, name) {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const bytes = await page.pdf({ preferCSSPageSize: true, printBackground: true })
  fs.writeFileSync(path.join(work, `${name}.pdf`), bytes)
  const task = getDocument({ data: new Uint8Array(bytes), verbosity: 0 })
  const pdf = await task.promise
  const sheets = []
  for (let n = 1; n <= pdf.numPages; n++) {
    const sheet = await pdf.getPage(n)
    const { width, height } = sheet.getViewport({ scale: 1 })
    const { items } = await sheet.getTextContent()
    sheets.push({ size: `${Math.round(width)}x${Math.round(height)}`, text: items.map((i) => i.str).join(' ') })
  }
  await task.destroy()
  return sheets
}

/** Presses Ctrl+P and waits until the page would open the print dialog. */
async function pressPrint(page) {
  await page.evaluate(() => { window.__printed = 0; window.print = () => { window.__printed++ } })
  await page.keyboard.press('Control+p')
  await page.waitForFunction(() => window.__printed === 1, null, { timeout: 60000 })
}

const pagesOnScreen = (page) => page.locator('.opendeck-word-pages .docx-page').count()

export default async function run() {
  const dir = wordSamples()
  const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, colorScheme: 'dark' })
  const problems = watch(page)

  for (const file of ['04-tables.docx', '07-images.docx', '19-sections.docx', '26-charts.docx']) {
    await openWord(page, path.join(dir, file))
    await page.waitForTimeout(500)
    const expected = await pagesOnScreen(page)
    await pressPrint(page)
    if (file === '07-images.docx') {
      const blank = await page.evaluate(() => [...document.querySelectorAll('.word-print img')].filter((i) => !i.naturalWidth).length)
      const count = await page.locator('.word-print img').count()
      check('word print: pictures are loaded', count > 0 && blank === 0, `${count} pictures, ${blank} blank`)
    }
    if (file === '26-charts.docx') {
      const drawn = await page.locator('.word-print canvas[role=img]').evaluateAll((all) => all.map((c) => {
        const { data } = c.getContext('2d').getImageData(0, 0, c.width, c.height)
        let ink = 0
        for (let i = 0; i < data.length; i += 4) if (data[i] < 200) ink++
        return ink
      }))
      check('word print: charts are drawn on paper', drawn.length === 4 && drawn.every((ink) => ink > 500), JSON.stringify(drawn))
    }
    if (file === '04-tables.docx') {
      // The page runs in dark mode: ordinary text must still be black on paper.
      await page.emulateMedia({ media: 'print' })
      const color = await page.evaluate(() => {
        const line = [...document.querySelectorAll('.word-print .docx-line span')].find((e) => e.textContent.includes('EDITME'))
        return line && getComputedStyle(line).color
      })
      await page.emulateMedia({ media: null })
      check('word print: dark mode does not reach the paper', color === 'rgb(0, 0, 0)', color)
    }
    const sheets = await printed(page, file)
    check(`word print: ${file} prints as many pages as on screen`, expected > 0 && sheets.length === expected, `${sheets.length} of ${expected}`)
    check(`word print: ${file} prints its text as text`, sheets.some((s) => s.text.replace(/\s/g, '').includes('EDITME')))
    check(`word print: ${file} leaves nothing behind`, await page.locator('.word-print > *').count() === 0)
  }

  // A long document: all of it, not just the pages near the one in view.
  await openWord(page, path.join(dir, '25-long-report.docx'))
  await page.waitForFunction(() => document.querySelectorAll('.opendeck-word-pages .docx-page').length > 150, null, { timeout: 60000 })
  await page.waitForTimeout(2000)
  const total = await pagesOnScreen(page)
  const start = Date.now()
  await pressPrint(page)
  const seconds = (Date.now() - start) / 1000
  const sheets = await printed(page, 'long')
  check('word print: a long report prints every page', sheets.length === total, `${sheets.length} of ${total}, prepared in ${seconds.toFixed(1)} s`)
  const empty = sheets.flatMap((s, i) => (s.text.trim() ? [] : [i + 1]))
  check('word print: no page of the long report is empty', !empty.length, empty.join(', '))

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('word print: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await page.close()
}
