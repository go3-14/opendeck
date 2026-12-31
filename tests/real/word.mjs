// Checks real Word files through the built viewer. Not part of `npm test` or CI.
//
//   npm run build
//   node tests/real/word.mjs <folder> <output folder> [--jobs=4]
//
// For every file: open it; save it without editing; edit, type a marker, save and open the
// result again; compare the parts and texts with the original; and compare LibreOffice's
// pages and text before and after. Writes results.json, summary.md and, per file with
// differences, details/<file>.txt. A read-only file is not a failure.
import fs from 'node:fs'
import path from 'node:path'
import { DOMParser } from '@xmldom/xmldom'
import { unzipSync } from 'fflate'
import { base, browser, closeMenu, menuItem, openMenu, origin, watch, work } from '../harness.mjs'
import { damage } from '../word/damage.mjs'
import { EXPECTED, fakeDisk, onDisk, saveState } from '../word/open.mjs'
import { args, firstLine, limit, pdfPages, pdfText, pool, report, toPdf } from './lib.mjs'

const { files, output, jobs } = args('node tests/real/word.mjs <folder> <output folder>', 'docx|docm|dotx|dotm')
fs.mkdirSync(path.join(output, 'details'), { recursive: true })
fs.mkdirSync(path.join(output, 'saved'), { recursive: true })
const MARK = 'ZQXMARK'

// ─── The viewer ───────────────────────────────────────────────────────────────

async function newPage(contexts, result) {
  const context = await browser.newContext({ viewport: { width: 1300, height: 900 } })
  contexts.push(context)
  // Nothing a document names may be fetched.
  await context.route((url) => url.origin !== origin && /^https?:$/.test(url.protocol), (route) => {
    result.outside.push(route.request().url().slice(0, 120))
    return route.abort()
  })
  const page = await context.newPage()
  await fakeDisk(page)
  page.on('dialog', (d) => void d.accept().catch(() => {}))
  page.on('crash', () => result.errors.push('the page crashed'))
  result.consoles.push(watch(page))
  return page
}

/** Opens a file and waits for its pages. Like openWord, but a document may have no text. */
async function open(page, file) {
  await page.goto(base)
  const start = Date.now()
  await page.setInputFiles('input[type=file]', file)
  await page.waitForFunction(() => document.querySelector('[role=alert]')
    || (document.querySelector('main[aria-busy=false]') && document.querySelector('.opendeck-word-pages .docx-page')), null, { timeout: 45000 })
  const loadMs = Date.now() - start
  // The page count is final once the later pages are laid out.
  await page.waitForFunction(() => !/of …/.test(document.querySelector('[aria-label^="Go to page"]')?.ariaLabel ?? ''), null, { timeout: 20000 }).catch(() => {})
  return loadMs
}

const alerts = async (page) => (await page.locator('[role=alert]').allInnerTexts()).join(' ').trim()

/** Starts editing; false when the document only opens for reading. */
async function edit(page) {
  const button = page.getByRole('button', { name: 'Edit', exact: true })
  if (!await button.count()) return false
  await button.click({ timeout: 10000 })
  await page.getByRole('button', { name: 'Done', exact: true }).waitFor({ timeout: 10000 })
  await page.waitForTimeout(400)
  return true
}

const saveName = (file) => (/\.(docm|dotm)$/i.test(file) ? 'saved.docm' : 'saved.docx')

/** Saves (with `how`) and gives the bytes written, or throws with the app's message. */
async function save(page, name, how) {
  await page.evaluate((n) => { window.__disk.pick = n }, name)
  await how()
  if (!await saveState(page, 'saved', 20000)) throw new Error(await alerts(page) || 'no "Saved" state after 20 s')
  const bytes = await onDisk(page, name)
  if (!bytes?.length) throw new Error('nothing was written')
  return bytes
}

const saveAs = (page) => async () => {
  await openMenu(page)
  const item = menuItem(page, 'Save as')
  if (!await item.count()) { await closeMenu(page); throw new Error('no "Save as" item while editing') }
  await item.click()
}

/** Types the marker at the end of the first ordinary paragraph that takes it. */
async function typeMarker(page) {
  const typed = () => page.evaluate((m) => document.querySelector('.opendeck-word-pages').textContent.includes(m), MARK)
  const body = '.opendeck-word-pages [data-docx-active-story=body] .docx-page-content .docx-line[data-line-id^="line:/word/document"]'
  // Best first: plain text, then any text (short, or with a link), empty lines, table cells.
  const order = await page.evaluate((selector) => [...document.querySelectorAll(selector)]
    .map((line, i) => {
      const length = line.textContent.trim().length
      const kind = line.closest('.docx-table-cell') ? 3 : length > 2 && !line.querySelector('a') ? 0 : length ? 1 : 2
      return { i, kind }
    })
    .sort((a, b) => a.kind - b.kind || a.i - b.i), body)
  for (const { i, kind } of order.slice(0, 8)) {
    try {
      // A real click: an empty line has no width, so Playwright's own click would wait for it.
      const line = page.locator(body).nth(i)
      await line.evaluate((e) => e.scrollIntoView({ block: 'center' }))
      const box = await line.evaluate((e) => e.getBoundingClientRect().toJSON())
      // Near the start: the middle of a line above a table can be under the table's column handle.
      await page.mouse.click(box.x + 3, box.y + box.height / 2)
      await page.keyboard.press('End')
      await page.keyboard.type(` ${MARK}`)
      await page.waitForTimeout(500)
      if (await typed()) return kind === 3 ? 'a table cell' : 'a paragraph'
    } catch { /* this line cannot be clicked: try the next */ }
  }
  return null
}

// ─── Comparing ────────────────────────────────────────────────────────────────

const STORY = /^word\/(document|footnotes|endnotes|comments|header\d*|footer\d*)\.xml$/

const decode = (data) => new TextDecoder(data[0] === 0xff ? 'utf-16le' : data[0] === 0xfe ? 'utf-16be' : 'utf-8').decode(data)

/** The text of every paragraph of the parts a reader sees, without the marker. */
function texts(bytes) {
  const out = {}
  for (const [name, data] of Object.entries(unzipSync(bytes))) {
    if (!STORY.test(name)) continue
    const doc = new DOMParser({ onError: () => {} }).parseFromString(decode(data), 'text/xml')
    out[name] = [...doc.getElementsByTagName('w:p')].map((p) => {
      let text = ''
      const walk = (el) => {
        for (let n = el.firstChild; n; n = n.nextSibling) {
          if (n.nodeType !== 1 || n.localName === 'p' || n.localName === 'pPr' || n.localName === 'rPr') continue
          if (['t', 'delText', 'instrText'].includes(n.localName)) text += n.textContent
          else if (n.localName === 'tab') text += '\t'
          else if (n.localName === 'br' || n.localName === 'cr') text += '\n'
          else walk(n)
        }
      }
      walk(p)
      return text.replaceAll(` ${MARK}`, '').replaceAll(MARK, '')
    })
  }
  return out
}

/** Paragraphs that differ, part by part. */
function textChanges(before, after) {
  const a = texts(before)
  const b = texts(after)
  const found = []
  for (const name of new Set([...Object.keys(a), ...Object.keys(b)])) {
    const x = a[name] ?? []
    const y = b[name] ?? []
    if (x.join('\u0000') === y.join('\u0000')) continue
    if (x.join('') === '' && y.join('') === '') continue
    let i = 0
    while (i < x.length && x[i] === y[i]) i++
    found.push(`${name}: ${x.length} -> ${y.length} paragraphs; first difference at ${i}: ${JSON.stringify((x[i] ?? '').slice(0, 80))} -> ${JSON.stringify((y[i] ?? '').slice(0, 80))}`)
  }
  return found
}

/** Damage lines counted by kind and element, such as "lost word/document.xml bookmarkStart". */
function group(lines) {
  const counts = {}
  for (const line of lines) {
    const m = /^(.*?): (lost|gained) (\d+)x (\S+) (["[])/.exec(line)
    const key = m ? `${m[2]} ${m[1].replace(/\d+(?=\.xml)/, 'N')} ${m[4].split('/').pop()}${m[5] === '"' ? ' (text)' : ''}` : line.replace(/\(.*/s, '').trim()
    counts[key] = (counts[key] ?? 0) + (m ? Number(m[3]) : 1)
  }
  return Object.fromEntries(Object.entries(counts).sort((a, b) => b[1] - a[1]))
}

// Spaces, line breaks and hyphens are left out: the marker moves where lines break.
const letters = (text) => [...text.replaceAll(MARK, '').replace(/[\s\u00ad-]/g, '')]

/** How many characters are in one text and not the other. */
function textDifference(a, b) {
  const left = new Map()
  for (const c of letters(a)) left.set(c, (left.get(c) ?? 0) + 1)
  for (const c of letters(b)) left.set(c, (left.get(c) ?? 0) - 1)
  return [...left.values()].reduce((sum, n) => sum + Math.abs(n), 0)
}

// ─── One file ─────────────────────────────────────────────────────────────────

async function inViewer(file, result, contexts, saved) {
  const stage = (s) => { result.stage = s }
  stage('open')
  let page = await newPage(contexts, result)
  result.loadMs = await open(page, file)
  result.openAlert = await alerts(page)
  if (!await page.locator('.opendeck-word-pages .docx-page').count()) return
  result.opened = true
  result.pages = Number(/of (\d+)/.exec(await page.locator('[aria-label^="Go to page"]').getAttribute('aria-label', { timeout: 3000 }).catch(() => ''))?.[1]) || null
  await page.waitForTimeout(600)
  result.notice = await page.locator('[data-word-region=notice] p').innerText({ timeout: 500 }).catch(() => '')

  stage('save without editing')
  if (!await edit(page)) {
    result.readOnly = true
    return
  }
  result.stateAfterEdit = await page.locator('[data-save-state]').getAttribute('data-save-state')
  try {
    saved.plain = await save(page, saveName(file), saveAs(page))
  } catch (err) {
    result.plainSaveError = firstLine(err)
  }

  stage('edit and save')
  page = await newPage(contexts, result)
  await open(page, file)
  await edit(page)
  result.typedIn = await typeMarker(page)
  if (!result.typedIn) return
  try {
    saved.edited = await save(page, saveName(file), () => page.keyboard.press('Control+s'))
  } catch (err) {
    result.editSaveError = firstLine(err)
    return
  }

  stage('reopen')
  const again = path.join(saved.dir, `again${path.extname(saveName(file))}`)
  fs.writeFileSync(again, saved.edited)
  page = await newPage(contexts, result)
  await open(page, again)
  result.reopenAlert = await alerts(page)
  result.reopened = await page.waitForFunction((m) => document.querySelector('.opendeck-word-pages')?.textContent.includes(m), MARK, { timeout: 8000 }).then(() => true, () => false)
}

function compare(original, result, saved, detail) {
  for (const [key, bytes] of [['plain', saved.plain], ['edited', saved.edited]]) {
    if (!bytes) continue
    try {
      const lines = damage(original, bytes)
      detail.push(`## ${key}: parts`, ...lines.slice(0, 400))
      result[`${key}Damage`] = group(lines)
      result[`${key}Parts`] = lines.filter((l) => /: (part missing|part added|not well-formed|bytes changed)/.test(l))
      result[`${key}Text`] = textChanges(original, bytes)
      detail.push(`## ${key}: text`, ...result[`${key}Text`])
      if (key === 'edited') result.markerSaved = Object.values(unzipSync(bytes)).some((d) => decode(d).includes(MARK))
    } catch (err) {
      result.errors.push(`comparing the ${key} save: ${firstLine(err)}`)
    }
  }
}

async function office(file, result, saved) {
  const convert = async (input) => {
    const pdf = await toPdf(input, saved.dir)
    return { pages: pdfPages(pdf), text: pdfText(pdf) }
  }
  try {
    result.office = { original: null }
    const before = await convert(file)
    result.office.original = before.pages
    for (const key of ['plain', 'edited']) {
      if (!saved[key]) continue
      const copy = path.join(saved.dir, `${key}${path.extname(saveName(file))}`)
      fs.writeFileSync(copy, saved[key])
      try {
        const after = await convert(copy)
        result.office[key] = after.pages
        result.office[`${key}CharsDiffer`] = textDifference(before.text, after.text)
      } catch (err) {
        result.office[`${key}Error`] = firstLine(err)
      }
    }
  } catch (err) {
    result.office.error = firstLine(err)
  }
}

function judge(result) {
  const bad = []
  const odd = []
  if (result.timeout) bad.push([0, 'timed out', `${result.timeout} during "${result.stage}"`])
  else if (result.failure) bad.push([0, 'check failed', `${result.stage}: ${result.failure}`])
  else if (!result.opened) bad.push([1, 'did not open', result.openAlert || 'no pages'])
  if (result.errors.length) bad.push([0, 'error', result.errors[0]])
  if (result.plainSaveError) bad.push([1, 'save failed', `unedited: ${result.plainSaveError}`])
  if (result.editSaveError) bad.push([1, 'save failed', `edited: ${result.editSaveError}`])
  if (result.opened && !result.readOnly && !result.timeout && !result.failure && !result.typedIn) bad.push([3, 'could not type', 'no paragraph took the marker'])
  if (result.reopened === false) bad.push([1, 'reopen failed', result.reopenAlert || 'marker not found after reopening'])
  if (result.markerSaved === false) bad.push([1, 'edit lost', 'the marker is not in the saved file'])
  for (const key of ['plain', 'edited']) {
    const broken = result[`${key}Parts`]?.filter((l) => !/bytes changed/.test(l) || key === 'plain') ?? []
    if (broken.length) bad.push([1, 'parts changed', `${key}: ${broken.slice(0, 3).join('; ')}`])
    if (result[`${key}Text`]?.length) bad.push([1, 'text changed', `${key}: ${result[`${key}Text`][0]}`])
    const o = result.office
    if (o?.[`${key}Error`]) bad.push([1, 'LibreOffice', `${key} save: ${o[`${key}Error`]}`])
    if (o?.[key] && o[key] !== o.original) bad.push([2, 'layout differs', `LibreOffice pages ${o.original} -> ${o[key]} (${key})`])
    if (o?.[`${key}CharsDiffer`]) bad.push([2, 'text differs', `LibreOffice: ${o[`${key}CharsDiffer`]} characters differ (${key})`])
  }
  // Saving a template makes a document of it, so its main content type changes.
  const elements = Object.entries(result.plainDamage ?? {}).filter(([k]) => !(/\.dot[xm]$/i.test(result.file) && k.endsWith('[Content_Types].xml Override')))
  if (elements.length) odd.push([3, 'XML differs', `unedited save: ${elements.slice(0, 4).map(([k, n]) => `${n}x ${k}`).join('; ')}`])
  if (result.outside.length) bad.push([1, 'outside request', result.outside[0]])
  if (result.consoleProblems.length) odd.push([3, 'console', result.consoleProblems[0]])
  if (result.openAlert && result.opened) odd.push([2, 'alert', result.openAlert])
  const all = [...bad, ...odd].sort((a, b) => a[0] - b[0])
  result.rank = all[0]?.[0] ?? (result.readOnly ? 4 : 5)
  result.status = all[0]?.[1] ?? (result.readOnly ? 'read-only' : 'ok')
  result.reasons = all.map((r) => `${r[1]}: ${r[2]}`)
}

const results = []
await pool(files, jobs, async (file) => {
  const name = path.basename(file)
  const result = { file: name, errors: [], outside: [], consoles: [], opened: false }
  const contexts = []
  const saved = { dir: fs.mkdtempSync(path.join(work, 'real-')) }
  const detail = []
  try {
    try {
      await limit(inViewer(file, result, contexts, saved))
    } catch (err) {
      if (/^time limit/.test(err.message)) result.timeout = err.message
      else result.failure = firstLine(err)
    }
    for (const context of contexts) await context.close().catch(() => {})
    result.consoleProblems = [...new Set(result.consoles.flat().filter((p) => !EXPECTED.test(p)).map((p) => p.slice(0, 300)))]
    delete result.consoles
    for (const key of ['plain', 'edited']) if (saved[key]) fs.writeFileSync(path.join(output, 'saved', `${name}.${key}${path.extname(saveName(file))}`), saved[key])
    if (saved.plain || saved.edited) compare(fs.readFileSync(file), result, saved, detail)
    if (result.opened) await office(file, result, saved)
  } catch (err) {
    result.errors.push(`check script: ${firstLine(err)}`)
  }
  result.consoleProblems ??= []
  judge(result)
  if (result.reasons.length) {
    fs.writeFileSync(path.join(output, 'details', `${name}.txt`), [...result.reasons, ...result.consoleProblems, ...detail].join('\n'))
  }
  fs.rmSync(saved.dir, { recursive: true, force: true })
  results.push(result)
  report(output, 'Word files', results)
  console.log(`${results.length}/${files.length}  ${name}: ${result.status}`)
})
await browser.close()
process.exit(0)
