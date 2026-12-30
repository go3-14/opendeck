// Helpers for the Word checks in tests/checks/word-*.mjs.
import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'
import { base, root, work } from '../harness.mjs'

/** The folder with the sample documents; they are written on first use and shared. */
export function wordSamples() {
  const dir = path.join(work, 'word')
  if (!fs.existsSync(path.join(dir, 'markers.json'))) {
    execFileSync(process.execPath, [path.join(root, 'tests', 'word', 'make-samples.mjs'), dir], { stdio: 'pipe' })
  }
  return dir
}

/** Opens a file in the viewer and waits for its first Word page, or an error. */
export async function openWord(page, file) {
  await page.goto(base)
  await page.setInputFiles('input[type=file]', file)
  await page.waitForFunction(() => document.querySelector('[role=alert]')
    || document.querySelector('main[aria-busy=false] .opendeck-word-pages')?.textContent.trim(), null, { timeout: 60000 })
}

/** Console messages the editor library writes for ordinary files. */
export const EXPECTED = /No font file for|automatic hyphenation/

/**
 * Gives the page a pretend disk (window.__disk) behind showSaveFilePicker, as a real save
 * dialog cannot be clicked from a test. Call it before the page is opened.
 *
 * files     name -> { bytes, modified }
 * pick      the name the user chooses next, or null to cancel the dialog
 * picks     the suggested names the dialog was opened with
 * fail      the DOMException name createWritable's write() rejects with, or null
 * deny      true to reject createWritable itself with NotAllowedError
 * hold      true to keep close() waiting until release() is called
 */
export const fakeDisk = (page) => page.addInitScript(() => {
  const disk = { files: {}, pick: 'saved.docx', picks: [], fail: null, deny: false, hold: false, writes: 0 }
  window.__disk = disk
  const handle = (name) => ({
    kind: 'file',
    name,
    queryPermission: async () => 'granted',
    requestPermission: async () => 'granted',
    getFile: async () => {
      const file = disk.files[name]
      if (!file) throw new DOMException('gone', 'NotFoundError')
      return new File([file.bytes], name, { lastModified: file.modified })
    },
    createWritable: async () => {
      if (disk.deny) throw new DOMException('denied', 'NotAllowedError')
      let data = null
      return {
        write: async (chunk) => {
          if (disk.fail) throw new DOMException('failed', disk.fail)
          data = new Uint8Array(await new Blob([chunk?.data ?? chunk]).arrayBuffer())
        },
        close: async () => {
          if (disk.hold) await new Promise((resolve) => { disk.release = resolve })
          disk.writes++
          disk.files[name] = { bytes: data, modified: Date.now() }
        },
        abort: async () => {},
      }
    },
  })
  window.showSaveFilePicker = async (options) => {
    disk.picks.push(options?.suggestedName ?? '')
    if (disk.pick === null) throw new DOMException('cancelled', 'AbortError')
    if (disk.pickFail) { const why = disk.pickFail; disk.pickFail = null; throw new DOMException('failed', why) }
    // The real dialog creates the chosen file, or empties the one that is there, at once.
    disk.files[disk.pick] = { bytes: new Uint8Array(0), modified: Date.now() }
    return handle(disk.pick)
  }
})

/** The bytes of a file on the pretend disk, or null. */
export async function onDisk(page, name) {
  const base64 = await page.evaluate((n) => {
    const file = window.__disk.files[n]
    if (!file) return null
    let text = ''
    for (let i = 0; i < file.bytes.length; i += 32768) text += String.fromCharCode(...file.bytes.subarray(i, i + 32768))
    return btoa(text)
  }, name)
  return base64 === null ? null : Buffer.from(base64, 'base64')
}

/** Starts editing and types at the end of the sample's EDITME paragraph. */
export async function typeInto(page, text) {
  const edit = page.getByRole('button', { name: 'Edit', exact: true })
  if (await edit.count()) await edit.click()
  await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
  const line = page.locator('.opendeck-word-pages .docx-line', { hasText: 'EDITME' }).first()
  await line.click()
  await page.keyboard.press('End')
  await page.keyboard.type(text)
  await page.waitForFunction((t) => document.querySelector('.opendeck-word-pages').textContent.replace(/\s/g, '').includes(t.replace(/\s/g, '')), text, { timeout: 10000 })
}

/** Waits for the header to say the document is in this save state. */
export const saveState = (page, state, timeout = 15000) =>
  page.waitForSelector(`[data-save-state="${state}"]`, { state: 'attached', timeout }).then(() => true, () => false)

/** Makes the open editor's next save give back other bytes, as a fault in it would. */
export const breakEditor = (page, bytes) => page.evaluate((base64) => {
  const element = document.querySelector('.opendeck-word-pages')
  let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
  const canSave = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.load === 'function'
  let editor = null
  for (; fiber && !editor; fiber = fiber.return) {
    const value = fiber.memoizedProps?.value
    editor = canSave(value) ? value : value && typeof value === 'object' ? Object.values(value).find(canSave) ?? null : null
  }
  const real = editor.save
  editor.save = async () => {
    editor.save = real
    return Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)).buffer
  }
}, Buffer.from(bytes).toString('base64'))

/**
 * Gives the page a window.launchQueue, as an installed web app has. Call it before the page
 * opens; launchFile() then hands the page a file as the operating system would.
 */
export const stubLaunchQueue = (page) => page.addInitScript(() => {
  // Chrome has its own launchQueue, a read-only property: replace it.
  Object.defineProperty(window, 'launchQueue', { configurable: true, value: { setConsumer: (consumer) => { window.__launch = consumer } } })
})

/**
 * Puts bytes on the pretend disk and hands the page a handle to that file, as opening a file
 * from the file manager does. `permission` answers the handle's permission questions:
 * { query, request } with the states to give, or null for granted.
 */
export async function launchFile(page, name, bytes, { permission = null } = {}) {
  // The app registers its consumer once its first effects have run.
  await page.waitForFunction(() => typeof window.__launch === 'function')
  await page.evaluate(async ({ name, base64, permission }) => {
    const data = Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))
    const disk = window.__disk
    // The picker only makes the handle; the pretend dialog is not counted as a dialog.
    const { pick, picks } = disk
    disk.pick = name
    const handle = await window.showSaveFilePicker({ suggestedName: name })
    disk.pick = pick
    picks.length = picks.length - 1
    // After the pretend dialog, which empties the file it is given.
    disk.files[name] = { bytes: data, modified: Date.now() - 1000 }
    if (permission) {
      handle.queryPermission = async () => permission.query
      handle.requestPermission = async () => permission.request
    }
    await window.__launch({ files: [handle] })
  }, { name, base64: Buffer.from(bytes).toString('base64'), permission })
}
