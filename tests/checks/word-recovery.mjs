// Recovery: changes that were not saved survive a reload or a crash, are offered on the
// next start, and are gone once they were saved or given up.
import path from 'node:path'
import { base, browser, check, watch } from '../harness.mjs'
import { EXPECTED, fakeDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

/** The recovery copies stored on the device. */
const copies = (page) => page.evaluate(() => new Promise((resolve) => {
  const open = indexedDB.open('opendeck-recovery')
  open.onerror = () => resolve([])
  open.onsuccess = () => {
    const db = open.result
    if (!db.objectStoreNames.contains('copies')) { db.close(); resolve([]); return }
    const all = db.transaction('copies').objectStore('copies').getAll()
    all.onsuccess = () => { db.close(); resolve(all.result.map((c) => ({ id: c.id, name: c.name, size: c.bytes.byteLength, savedAt: c.savedAt }))) }
  }
}))
const waitCopies = async (page, count, ms = 12000) => {
  for (const end = Date.now() + ms; Date.now() < end; await page.waitForTimeout(200)) if ((await copies(page)).length === count) return true
  return false
}
const prompt = (page) => page.locator('[role=dialog], [role=alertdialog]', { hasText: /Recover unsaved changes/ })
const words = (page) => page.locator('.opendeck-word-pages').innerText()

export default async function run() {
  const dir = wordSamples()
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
  const page = await context.newPage()
  await fakeDisk(page)
  page.on('dialog', (d) => void d.accept()) // the browser's own "Leave site?" question
  const problems = watch(page)

  await openWord(page, path.join(dir, '02-styles.docx'))
  await page.waitForTimeout(6500)
  check('recovery: no copy is kept without changes', (await copies(page)).length === 0)
  await typeInto(page, ' RESCUEME')
  check('recovery: a copy is kept a few seconds after a change', await waitCopies(page, 1))
  const [kept] = await copies(page)
  check('recovery: it has the name and the document', kept?.name === '02-styles.docx' && kept.size > 1000, JSON.stringify(kept))

  // Another tab must not offer a document that is still open in this one.
  const other = await context.newPage()
  await other.goto(base)
  await other.waitForTimeout(1500)
  check('recovery: a document still open in another tab is not offered', await prompt(other).count() === 0)
  await other.close()

  // The page goes away without saving; the next start offers the changes.
  await page.goto(base)
  await prompt(page).waitFor({ timeout: 10000 }).catch(() => {})
  check('recovery: the next start offers the changes, by name', await prompt(page).count() === 1 && /02-styles\.docx/.test(await prompt(page).innerText()))
  await page.waitForTimeout(300)
  check('recovery: the keyboard starts on Recover, not Delete', await page.evaluate(() => document.activeElement?.textContent.trim()) === 'Recover')
  await page.keyboard.press('Enter')
  await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('RESCUEME'), null, { timeout: 20000 }).catch(() => {})
  check('recovery: Recover opens the document with the changes', /RESCUEME/.test(await words(page).catch(() => '')))
  check('recovery: it counts as not saved', await saveState(page, 'changed'))
  check('recovery: the copy stays until it is saved', (await copies(page)).length === 1)

  // Saving ends it.
  await page.getByRole('button', { name: 'Save', exact: true }).click()
  check('recovery: a recovered document can be saved', await saveState(page, 'saved'))
  check('recovery: saving removes the copy', await waitCopies(page, 0, 4000))

  // Delete on the next start.
  await typeInto(page, ' THROWAWAY')
  await waitCopies(page, 1)
  await page.goto(base)
  await prompt(page).getByRole('button', { name: 'Delete' }).click()
  check('recovery: Delete removes the copy', await waitCopies(page, 0, 4000) && await prompt(page).count() === 0)

  // "Don't save" when opening another file.
  await openWord(page, path.join(dir, '02-styles.docx'))
  await typeInto(page, ' GIVENUP')
  await waitCopies(page, 1)
  await page.setInputFiles('input[type=file][accept*=".pptx"]', path.join(dir, '01-plain.docx'))
  await page.locator('[role=dialog], [role=alertdialog]').getByRole('button', { name: 'Don’t save' }).click()
  await page.waitForFunction(() => document.title.startsWith('01-plain.docx'), null, { timeout: 15000 }).catch(() => {})
  check('recovery: "Don’t save" removes the copy', await waitCopies(page, 0, 4000))

  // Copies older than 30 days are dropped without asking.
  await page.evaluate(() => new Promise((resolve) => {
    const open = indexedDB.open('opendeck-recovery')
    open.onsuccess = () => {
      const tx = open.result.transaction('copies', 'readwrite')
      tx.objectStore('copies').put({ id: 'old', name: 'old.docx', bytes: new ArrayBuffer(8), savedAt: Date.now() - 31 * 86400000 })
      tx.oncomplete = () => { open.result.close(); resolve() }
    }
  }))
  await page.goto(base)
  await page.waitForTimeout(1500)
  check('recovery: copies older than 30 days are deleted', (await copies(page)).length === 0 && await prompt(page).count() === 0)

  const unexpected = problems.filter((p) => !EXPECTED.test(p))
  check('recovery: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  await context.close()
}
