// Recent files: an opened file is remembered and listed on the start screen, a reload
// reopens it at the slide last viewed, and one entry can be removed on its own.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import {
  base, browser, check, closeMenu, fixture, menuItem, openDeck, openFixture, openMenu, pdfFixture, showSlide, watch, work,
} from '../harness.mjs'

const counter = async (page) => (await page.locator('header').innerText()).match(/(\d+) \/ (\d+)/)?.[0]
const LIST = 'section[aria-label="Recent files"] li'
/** Longer than the viewer waits before it saves the slide being viewed (500 ms). */
const SAVED = 1200

/** Waits until the viewer has saved the open file to Recents and pointed the URL at it. */
const waitForRecentUrl = (page) =>
  page.waitForFunction(() => /[?&]mode=recent&id=/.test(location.search), null, { timeout: 30000 })

/** Every Recents entry and the keys of the stored bytes, read straight from IndexedDB. */
const storedRecents = (page) =>
  page.evaluate(() => new Promise((resolve, reject) => {
    const req = indexedDB.open('pptx_recent')
    req.onerror = () => reject(req.error)
    req.onsuccess = () => {
      const db = req.result
      const tx = db.transaction(['meta', 'bytes'])
      const meta = tx.objectStore('meta').getAll()
      const keys = tx.objectStore('bytes').getAllKeys()
      tx.oncomplete = () => {
        db.close()
        resolve({ meta: meta.result.map((e) => ({ id: e.id, name: e.name })), keys: keys.result })
      }
    }
  }))

/** Stores a file in the download handoff database, as the service worker does. */
const storeHandoff = (page, key, filename, bytes) =>
  page.evaluate(([k, name, b64]) => new Promise((resolve, reject) => {
    const req = indexedDB.open('pptx_viewer', 1)
    req.onupgradeneeded = () => req.result.createObjectStore('pptx_store')
    req.onerror = () => reject(req.error)
    req.onsuccess = () => {
      const db = req.result
      const data = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
      const tx = db.transaction('pptx_store', 'readwrite')
      tx.objectStore('pptx_store').put({ filename: name, bytes: data.buffer, timestamp: Date.now() }, k)
      tx.oncomplete = () => { db.close(); resolve() }
      tx.onerror = () => reject(tx.error)
    }
  }), [key, filename, bytes.toString('base64')])

export default async function recent() {
  try {
    const { page, problems } = await openFixture()
    // The file is saved to Recents in the background; the More menu lists it once it is stored.
    await openMenu(page)
    await menuItem(page, 'rich.pptx').waitFor({ timeout: 30000 })
    await closeMenu(page)

    // Once saved, the URL points at the Recents entry, so a reload reopens the file at the same slide.
    const pointed = await waitForRecentUrl(page).then(() => true, () => false)
    check('resume: the URL points at the Recents entry once the file is saved', pointed, page.url())
    await showSlide(page, 3)
    await page.waitForTimeout(SAVED)
    await page.reload()
    await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 }).catch(() => undefined)
    check('resume: a reload reopens the same file at the same slide', (await counter(page)) === '3 / 8', String(await counter(page)))

    // Reopening from Recents returns to the slide last viewed.
    await showSlide(page, 5)
    await page.waitForTimeout(SAVED)
    await page.goto(base)
    await page.waitForSelector(LIST)
    check('recent files listed on the start screen', (await page.locator(LIST).count()) >= 1)
    await page.locator(LIST, { hasText: 'rich.pptx' }).getByRole('button', { name: /^rich\.pptx/ }).click()
    await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 }).catch(() => undefined)
    check('resume: a file opened from Recents shows the slide last viewed', (await counter(page)) === '5 / 8', String(await counter(page)))

    // Remove one entry: a second file is opened so there is one to keep.
    await openDeck(page, pdfFixture)
    await waitForRecentUrl(page)
    await page.goto(base)
    await page.waitForFunction((sel) => document.querySelectorAll(sel).length === 2, LIST, { timeout: 30000 })
    const before = await storedRecents(page)
    const removedId = before.meta.find((e) => e.name === 'rich.pptx')?.id
    const keptId = before.meta.find((e) => e.name === 'test.pdf')?.id

    // The remove button is reached with Tab and pressed with Enter; its label names the file.
    const label = 'Remove rich.pptx from Recent'
    let reached = false
    for (let i = 0; i < 20 && !reached; i++) {
      await page.keyboard.press('Tab')
      reached = await page.evaluate((l) => document.activeElement?.getAttribute('aria-label') === l, label)
    }
    check('remove recent: the button is reachable by keyboard and its label names the file', reached)
    if (reached) await page.keyboard.press('Enter')
    else await page.getByRole('button', { name: label }).click().catch(() => undefined)
    await page.waitForFunction((sel) => document.querySelectorAll(sel).length === 1, LIST, { timeout: 5000 }).catch(() => undefined)
    const names = await page.locator(LIST).allInnerTexts()
    check('remove recent: the other entries stay', names.length === 1 && names[0].includes('test.pdf'), names.join(' | '))
    const after = await storedRecents(page)
    check('remove recent: the stored bytes are deleted',
      !!removedId && !after.keys.includes(removedId) && !after.meta.some((e) => e.id === removedId) && after.keys.includes(keptId),
      JSON.stringify(after))
    await page.reload()
    await page.waitForSelector(LIST)
    const reloaded = await page.locator(LIST).allInnerTexts()
    check('remove recent: the removed file stays gone after a reload', !reloaded.some((t) => t.includes('rich.pptx')), reloaded.join(' | '))

    check('recent files: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('recent files checks ran', false, String(err))
  }

  // An intercepted download survives a reload (the handoff itself can be read only once).
  try {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    const problems = watch(page)
    await page.goto(base)
    await storeHandoff(page, 'test-key', 'download.pptx', fs.readFileSync(fixture))
    await page.goto(`${base}?mode=intercepted&handoff=test-key`)
    await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 })
    await waitForRecentUrl(page).catch(() => undefined)
    await showSlide(page, 2)
    await page.waitForTimeout(SAVED)
    await page.reload()
    await page.waitForSelector('[aria-label="Slide 8"], [role=alert]', { timeout: 30000 })
    const title = await page.title()
    check('resume: an intercepted download survives a reload',
      (await counter(page)) === '2 / 8' && title.startsWith('download.pptx'), `${await counter(page)} ${title}`)
    check('resume (download): no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('intercepted reload checks ran', false, String(err))
  }

  // A file too large for Recents cannot survive a reload, and the message says why.
  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
    zip.file('ppt/media/padding.bin', new Uint8Array(61 * 1024 * 1024), { compression: 'STORE' })
    const large = path.join(work, 'large.pptx')
    fs.writeFileSync(large, await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }))

    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await openDeck(page, large)
    await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 60000 })
    await page.waitForFunction(() => location.search.includes('reason=too-large'), null, { timeout: 30000 }).catch(() => undefined)
    await page.reload()
    const alert = await page.waitForSelector('[role=alert]', { timeout: 30000 }).then((el) => el.innerText(), () => '')
    check('resume: a file too large for Recents explains why it cannot be reopened', /larger than 60 MB/.test(alert), alert)
    const listed = await page.locator(LIST).allInnerTexts()
    check('resume: a file too large for Recents is not listed', !listed.some((t) => t.includes('large.pptx')), listed.join(' | '))
    await page.close()
  } catch (err) {
    check('too-large reload checks ran', false, String(err))
  }
}
