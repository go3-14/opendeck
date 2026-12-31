// The damage check through the real Save button, for every kind of sample: an edit changes
// only the edited text, the saved file opens again, and removing everything can be saved too.
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, watch, work } from '../harness.mjs'
import { damage, xmlText } from '../word/damage.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, saveState, typeInto, wordSamples } from '../word/open.mjs'

export default async function run() {
  const dir = wordSamples()
  // Saving a template makes a document of it: word-files checks those.
  const files = fs.readdirSync(dir).filter((f) => /^\d\d-.*\.doc[xm]$/.test(f)).sort()
  const total = files.length
  const failed = { edit: [], reopen: [], empty: [] }
  const problems = []

  const worker = async () => {
    const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
    await fakeDisk(page)
    page.on('dialog', (d) => void d.accept())
    problems.push(watch(page))
    for (let file = files.shift(); file; file = files.shift()) {
      const save = async () => {
        await page.keyboard.press('Control+s')
        if (await saveState(page, 'saved')) return ''
        return (await page.locator('[role=alert]').allInnerTexts()).join(' ') || 'not saved'
      }
      try {
        await openWord(page, path.join(dir, file))
        await typeInto(page, ' TYPEDHERE')
        const problem = await save()
        const saved = await onDisk(page, 'saved.docx')
        const changes = problem || !saved?.length ? [problem || 'nothing written'] : damage(fs.readFileSync(path.join(dir, file)), saved)
        const other = changes.filter((c) => !/EDITME/.test(c))
        if (other.length || !xmlText(saved).includes('TYPEDHERE')) failed.edit.push(`${file}: ${other.slice(0, 3).join('; ') || 'edit missing'}`)

        // Everything selected and deleted: pictures, charts and diagrams go, and it still saves.
        await page.keyboard.press('Control+a')
        await page.keyboard.press('Delete')
        const deleted = await saveState(page, 'changed', 5000)
        const emptied = deleted ? await save() || (/EDITME/.test(xmlText(await onDisk(page, 'saved.docx'))) ? 'the text is still there' : '') : 'nothing was deleted'
        if (emptied) failed.empty.push(`${file}: ${emptied}`)

        const again = path.join(work, `again-${file}`)
        fs.writeFileSync(again, saved)
        await openWord(page, again)
        const text = (await page.locator('.opendeck-word-pages').innerText().catch(() => '')).replace(/\s/g, '')
        if (await page.locator('[role=alert]').count() || !text.includes('TYPEDHERE')) failed.reopen.push(file)
      } catch (err) {
        failed.edit.push(`${file}: ${err.message.split('\n')[0]}`)
      }
    }
    await page.close()
  }
  await Promise.all([worker(), worker(), worker()])

  const list = (all) => all.slice(0, 6).join(' | ')
  check(`save all: an edit changes only its text in all ${total} samples`, total >= 24 && !failed.edit.length, list(failed.edit))
  check('save all: every saved file opens again', !failed.reopen.length, list(failed.reopen))
  check('save all: a document can be saved after everything in it was deleted', !failed.empty.length, list(failed.empty))
  const unexpected = problems.flat().filter((p) => !EXPECTED.test(p))
  check('save all: no console errors', !unexpected.length, unexpected.slice(0, 3).join(' | '))
}
