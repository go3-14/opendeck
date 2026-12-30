// What must never be lost: the recovery copy when the page itself fails, and the file on
// disk when a save goes wrong.
import path from 'node:path'
import { base, browser, check } from '../harness.mjs'
import { fakeDisk, openWord, typeInto, wordSamples } from '../word/open.mjs'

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
}
