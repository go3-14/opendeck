// What must never be lost: the recovery copy when the page itself fails, and the file on
// disk when a save goes wrong.
import fs from 'node:fs'
import path from 'node:path'
import { base, browser, check } from '../harness.mjs'
import { xmlText } from '../word/damage.mjs'
import { breakEditor, fakeDisk, onDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

/** The names of the recovery copies in the page's storage. */
const copies = (page) => page.evaluate(() => new Promise((resolve, reject) => {
  const req = indexedDB.open('opendeck-recovery', 1)
  req.onupgradeneeded = () => req.result.createObjectStore('copies', { keyPath: 'id' })
  req.onerror = () => reject(req.error)
  req.onsuccess = () => {
    const all = req.result.transaction('copies').objectStore('copies').getAll()
    all.onsuccess = () => { req.result.close(); resolve(all.result.map((c) => c.name)) }
  }
}))

async function waitForCopy(page, wanted, timeout = 12000) {
  const end = Date.now() + timeout
  while (Date.now() < end) {
    if ((await copies(page)).length === wanted) return true
    await page.waitForTimeout(200)
  }
  return false
}

/** Makes React fail while it draws the Word screen, as a bug in the screen or the editor would. */
const breakScreen = (page) => page.evaluate(() => {
  const el = document.querySelector('.opendeck-word-pages')
  let fiber = el[Object.keys(el).find((k) => k.startsWith('__reactFiber$'))]
  while (fiber && !fiber.memoizedProps?.doc?.setError) fiber = fiber.return
  // React cannot draw an object as text, so the next render throws.
  fiber.memoizedProps.doc.setError({ not: 'text' })
})

export default async function run() {
  const dir = wordSamples()
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } })
  await fakeDisk(page)
  page.on('dialog', (d) => void d.accept())
  await openWord(page, path.join(dir, '01-plain.docx'))
  await typeInto(page, ' KEPTWORDS')
  check('safety: a copy of unsaved changes is kept', await waitForCopy(page, 1))
  await breakScreen(page)
  await page.waitForFunction(() => !document.querySelector('.opendeck-word-pages'), null, { timeout: 5000 })
  await page.waitForTimeout(800)
  check('safety: the copy survives an error that takes the screen down', (await copies(page)).length === 1)
  await page.goto(base)
  const ask = page.getByRole('dialog', { name: /Recover/ })
  await ask.getByRole('button', { name: 'Recover' }).click({ timeout: 8000 }).catch(() => {})
  const back = await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('KEPTWORDS'), null, { timeout: 15000 }).then(() => true, () => false)
  check('safety: the changes come back after that error', back)

  // Choosing not to save still removes the copy.
  if (back) {
    await page.setInputFiles('input[type=file][accept*=".pptx"]', path.join(dir, '03-lists.docx'))
    await page.getByRole('button', { name: 'Don’t save' }).click({ timeout: 8000 })
    check('safety: choosing not to save removes the copy', await waitForCopy(page, 0))
  }
  await page.close()
  await savingOver(dir)
}

/** The first save goes over the file the document came from, which the dialog empties. */
async function savingOver(dir) {
  const page = await browser.newPage({ viewport: { width: 1300, height: 900 } })
  await fakeDisk(page)
  page.on('dialog', (d) => void d.accept())
  const file = path.join(dir, '01-plain.docx')
  const original = fs.readFileSync(file)
  await openWord(page, file)
  await page.evaluate((base64) => {
    window.__disk.pick = '01-plain.docx'
    window.__disk.files['01-plain.docx'] = { bytes: Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)), modified: 1 }
  }, original.toString('base64'))
  const untouched = async () => Buffer.compare(await onDisk(page, '01-plain.docx'), original) === 0
  const alert = page.locator('[role=alert]')
  await typeInto(page, ' OVERWRITE')

  await breakEditor(page, original.subarray(0, 900))
  await page.keyboard.press('Control+s')
  await alert.waitFor({ timeout: 8000 })
  check('safety: a first save that fails its check leaves the original file alone', await untouched())

  // A document that took so long that the browser no longer opens its dialog.
  await page.evaluate(() => { window.__disk.pickFail = 'SecurityError' })
  await page.keyboard.press('Control+s')
  await page.waitForFunction(() => /again/i.test(document.querySelector('[role=alert]')?.textContent ?? ''), null, { timeout: 8000 }).catch(() => {})
  check('safety: a dialog the browser refuses is explained', /Save again/.test(await alert.innerText()) && await untouched(), await alert.innerText())
  await page.keyboard.press('Control+s')
  const saved = await saveState(page, 'saved')
  check('safety: the next save then writes the document', saved && xmlText(await onDisk(page, '01-plain.docx')).includes('OVERWRITE'))
  await page.close()
}
