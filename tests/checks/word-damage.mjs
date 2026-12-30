// The damage check: saving a document that was not changed must give back every part of it.
// The reading view has no Save button, so the open editor is found through React.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, watch } from '../harness.mjs'
import { damage, xmlText } from '../word/damage.mjs'
import { EXPECTED, openWord, wordSamples } from '../word/open.mjs'

/** The bytes the open editor would write. */
async function save(page) {
  const base64 = await page.evaluate(async () => {
    const element = document.querySelector('.opendeck-word-pages')
    let fiber = element[Object.keys(element).find((k) => k.startsWith('__reactFiber$'))]
    const canSave = (v) => v && typeof v === 'object' && typeof v.save === 'function' && typeof v.load === 'function'
    let editor = null
    for (; fiber && !editor; fiber = fiber.return) {
      const value = fiber.memoizedProps?.value
      if (canSave(value)) editor = value
      else if (value && typeof value === 'object') editor = Object.values(value).find(canSave) ?? null
      for (let hook = fiber.memoizedState; hook && !editor && typeof hook === 'object'; hook = hook.next) {
        if (canSave(hook.memoizedState)) editor = hook.memoizedState
        else if (canSave(hook.memoizedState?.current)) editor = hook.memoizedState.current
      }
    }
    if (!editor) return null
    const bytes = new Uint8Array(await editor.save())
    let text = ''
    for (let i = 0; i < bytes.length; i += 32768) text += String.fromCharCode(...bytes.subarray(i, i + 32768))
    return btoa(text)
  })
  return base64 && Buffer.from(base64, 'base64')
}

export default async function run() {
  const dir = wordSamples()
  const markers = JSON.parse(fs.readFileSync(path.join(dir, 'markers.json'), 'utf8'))
  const files = Object.keys(markers)
  const problems = []
  const results = new Map()

  const worker = async (page) => {
    for (let file = files.shift(); file; file = files.shift()) {
      const before = fs.readFileSync(path.join(dir, file))
      await openWord(page, path.join(dir, file))
      const after = await save(page).catch((err) => problems.push(`${file}: ${err.message}`) && null)
      if (!after) {
        results.set(file, ['not saved'])
        continue
      }
      const text = xmlText(after)
      const lost = markers[file].filter((m) => xmlText(before).includes(m) && !text.includes(m)).map((m) => `marker ${m} lost`)
      results.set(file, [...damage(before, after), ...lost])
    }
  }
  const pages = await Promise.all([1, 2, 3].map(() => browser.newPage({ viewport: { width: 1200, height: 900 } })))
  const watched = pages.map((p) => watch(p))
  await Promise.all(pages.map(worker))

  const damaged = [...results].filter(([, found]) => found.length)
  check(`word: saving leaves all ${results.size} samples whole`, results.size >= 26 && !damaged.length,
    damaged.slice(0, 5).map(([file, found]) => `${file}: ${found.slice(0, 3).join('; ')}`).join(' | '))
  const unexpected = [...problems, ...watched.flat()].filter((p) => !EXPECTED.test(p))
  check('word: no errors while saving', !unexpected.length, unexpected.slice(0, 3).join(' | '))
  // The check itself must notice damage, or a pass means nothing.
  const plain = fs.readFileSync(path.join(dir, '01-plain.docx'))
  const styled = fs.readFileSync(path.join(dir, '02-styles.docx'))
  check('word: the damage check notices a different file', damage(plain, styled).length > 0 && !damage(plain, plain).length)
  await Promise.all(pages.map((p) => p.close()))
}
