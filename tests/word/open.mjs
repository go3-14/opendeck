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
