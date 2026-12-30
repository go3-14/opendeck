// Hostile Word files: a harmful or broken file must fail safely in the viewer. Each case runs
// in a fresh page (up to four at once) that watches requests, dialogs, popups, crashes and
// page errors. A case passes when a document or an error message is shown and nothing ran,
// left the viewer, or fetched from elsewhere. The files come from tests/word/hostile.mjs.
import http from 'node:http'
import path from 'node:path'
import { base, browser, check, origin, watch, work } from '../harness.mjs'
import { wordSamples } from '../word/open.mjs'
import { PAYLOAD, PLAIN_MARKER, buildHostile } from '../word/hostile.mjs'

/** The longest a file may take to show a document or a message. */
const LIMIT = 30000
/** How many pages run at once. */
const POOL = 4
const VIEWER = `${origin}/viewer.html`

/** Every refusal, and whether 01-plain.docx opened in the same page after it (case 12). */
const refusals = []
let PLAIN = ''

/** Opens a file and waits for a document or a message. Returns { kind, ms, text | len, head, hasMarker }. */
async function openRaw(page, log, file, marker = '') {
  await page.goto(base)
  const started = Date.now()
  await page.setInputFiles('input[type=file]', file)
  let kind
  try {
    const handle = await page.waitForFunction(() => {
      if (document.querySelector('[role=alert]')) return 'alert'
      if (document.querySelector('main[aria-busy=false] .opendeck-word-pages')) return 'doc'
      return ''
    }, null, { timeout: LIMIT, polling: 100 })
    kind = await handle.jsonValue()
  } catch {
    if (log.crashed || page.isClosed()) kind = 'crash'
    else kind = await page.evaluate(() => document.body.innerText.includes('Opening')).then((busy) => (busy ? 'stuck' : 'blank'), () => 'crash')
  }
  const ms = Date.now() - started
  if (kind === 'alert') {
    const text = await page.locator('[role=alert]').first().innerText().catch(() => '')
    return { kind, ms, text: text.trim() }
  }
  if (kind === 'doc') {
    const info = await page.evaluate((m) => {
      const t = document.querySelector('.opendeck-word-pages')?.textContent ?? ''
      return { len: t.length, head: t.slice(0, 300), hasMarker: !!m && t.includes(m) }
    }, marker).catch(() => ({ len: 0, head: '', hasMarker: false }))
    return { kind, ms, ...info }
  }
  return { kind, ms, text: '' }
}

/** Opens a file; after a refusal, opens 01-plain.docx in the same page (case 12). */
async function open(page, log, file, marker = '') {
  const r = await openRaw(page, log, file, marker)
  if (r.kind === 'alert') {
    const again = await openRaw(page, log, PLAIN, PLAIN_MARKER)
    refusals.push({ after: path.basename(file), ok: again.kind === 'doc' && again.hasMarker })
  }
  return r
}

/** A refusal or a document both count as safe; a blank, stuck or crashed page does not. */
const safe = (r) => (r.kind === 'alert' && r.text.length > 0) || r.kind === 'doc'

function describe(r) {
  if (r.kind === 'alert') return `refused: "${r.text.replace(/\s+/g, ' ').slice(0, 140)}"`
  if (r.kind === 'doc') return `shown (${r.len} characters of text)`
  if (r.kind === 'stuck') return 'still "Opening…" at the limit'
  if (r.kind === 'crash') return 'tab crashed'
  return 'blank screen'
}

/** Watches the page: uncaught errors, dialogs, popups, crashes and requests to other origins. */
function instrument(page, trackBase) {
  const log = { dialogs: [], popups: [], external: [], crashed: false, problems: watch(page) }
  page.on('dialog', (d) => {
    log.dialogs.push(d.message())
    d.dismiss().catch(() => {})
  })
  page.on('crash', () => {
    log.crashed = true
  })
  // The context sees the requests of popups too.
  page.context().on('request', (r) => {
    const url = r.url()
    if (!url.startsWith(origin) && !/^(data|blob):/.test(url)) log.external.push(url)
  })
  page.context().on('page', (p) => log.popups.push(p))
  // Other origins are cut off, so a link or resource cannot reach the internet. The local test
  // server is left alone: its requests are what case 6 counts.
  page.context().route((url) => {
    const s = url.toString()
    return !s.startsWith(origin) && !s.startsWith(trackBase) && !/^(data|blob):/.test(s)
  }, (r) => r.abort().catch(() => {}))
  return log
}

/** Problems found after a case ran; an empty list means the page behaved. */
async function sweep(page, log, { allowExternal = () => false, allowPopups = false } = {}) {
  const bad = []
  const state = await page.evaluate(() => ({
    pwned: window.__pwned !== undefined,
    proto: Object.keys(Object.prototype).length,
    img: document.querySelectorAll('img[src="x"]').length,
  })).catch(() => null)
  if (!state) bad.push('page did not answer')
  else {
    if (state.pwned) bad.push('window.__pwned was set')
    if (state.proto) bad.push('Object.prototype was changed')
    if (state.img) bad.push('an injected <img> is in the page')
  }
  if (log.crashed) bad.push('tab crashed')
  for (const p of log.problems.filter((m) => m.startsWith('pageerror'))) bad.push(p)
  if (log.dialogs.length) bad.push(`dialog: ${log.dialogs.join(' / ')}`)
  if (!allowPopups && log.popups.length) bad.push(`popup: ${log.popups.map((p) => p.url()).join(' ')}`)
  const outside = log.external.filter((u) => !allowExternal(u))
  if (outside.length) bad.push(`requested: ${outside.slice(0, 3).join(' ')}`)
  return bad
}

export default async function run() {
  const started = Date.now()
  const samples = wordSamples()
  PLAIN = path.join(samples, '01-plain.docx')

  const track = { hits: [], base: '' }
  const server = http.createServer((req, res) => {
    track.hits.push(req.url)
    res.writeHead(200, { 'content-type': 'application/octet-stream' }).end(Buffer.alloc(0))
  })
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
  track.base = `http://127.0.0.1:${server.address().port}`

  const F = buildHostile({ dir: path.join(work, 'hostile'), samples, trackBase: track.base })
  const built = Date.now() - started

  // Each job runs in its own page and returns { pass, kind, ms, note }.
  const jobs = []
  const add = (id, what, run, options = {}) => jobs.push({ id, what, run, options })

  // 1. 300 MB of spaces: refused.
  add('1', '300 MB unpacked in document.xml (317 KB zipped)', async (page, log) => {
    const r = await open(page, log, F['bomb-300mb.docx'])
    return { pass: r.kind === 'alert', kind: r.kind, ms: r.ms, note: describe(r) }
  })

  // 2. 60000 entries: refused.
  add('2', 'archive declares 60000 entries', async (page, log) => {
    const r = await open(page, log, F['many-entries.docx'])
    return { pass: r.kind === 'alert', kind: r.kind, ms: r.ms, note: describe(r) }
  })

  // 3. Entity expansion: a refusal or a document without the expansion, within 5 seconds.
  add('3', 'entity expansion (nine DOCTYPE levels, 10x each)', async (page, log) => {
    const r = await open(page, log, F['entities.docx'])
    const fast = r.ms < 5000
    const small = r.kind === 'alert' || (r.kind === 'doc' && r.len < 100000)
    return { pass: fast && small, kind: r.kind, ms: r.ms, note: `${describe(r)}${fast ? '' : '; over 5 s'}` }
  })

  // 4. Deep nesting: no crash; a message or a drawn document.
  add('4a', '5000 nested tables', async (page, log) => {
    const r = await open(page, log, F['nested-tables.docx'])
    return { pass: safe(r), kind: r.kind, ms: r.ms, note: describe(r) }
  })
  add('4b', '5000 nested w:sdt content controls', async (page, log) => {
    const r = await open(page, log, F['nested-sdt.docx'])
    return { pass: safe(r), kind: r.kind, ms: r.ms, note: describe(r) }
  })

  // 5. Each hyperlink on its own, clicked plainly and with Ctrl. The https link is cut off by
  // the test, so its outcome (a popup, a navigation, a request) is recorded rather than judged.
  const LINKS = [['LINK_JS', 'javascript'], ['LINK_DATA', 'data'], ['LINK_FILE', 'file'], ['LINK_HTTPS', 'https']]
  for (const [label, short] of LINKS) {
    const https = label === 'LINK_HTTPS'
    const allowed = https ? { allowExternal: (u) => u.startsWith('https://example.com'), allowPopups: true } : {}
    add(`5 ${short}`, `${short} link, plain click then Ctrl+click`, async (page, log) => {
      const r = await open(page, log, F['links.docx'])
      if (r.kind !== 'doc') return { pass: false, kind: r.kind, ms: r.ms, note: describe(r) }
      const link = page.locator('a', { hasText: label })
      if (!(await link.count())) return { pass: true, kind: 'doc', ms: r.ms, note: 'not rendered as a link; nothing to click' }
      const seen = []
      for (const modifiers of [[], ['Control']]) {
        await link.first().click({ modifiers, timeout: 5000 }).catch((err) => seen.push(`click failed: ${err.message.split('\n')[0]}`))
        await page.waitForTimeout(1000)
        seen.push(`${modifiers.length ? 'ctrl' : 'plain'} click: tab at ${page.url().startsWith(VIEWER) ? 'the viewer' : page.url()}`)
      }
      if (https) {
        seen.push(`popups: ${log.popups.map((p) => p.url() || 'about:blank').join(' ') || 'none'}`)
        seen.push(`requested: ${log.external.join(' ') || 'none'}`)
      }
      const stayed = page.url().startsWith(VIEWER)
      return { pass: https || stayed, kind: 'doc', ms: r.ms, note: seen.join('; ') }
    }, allowed)
  }

  // 6. External parts: the test server must receive no request.
  add('6', 'external image, attached template, altChunk, linked OLE', async (page, log) => {
    track.hits.length = 0
    const r = await open(page, log, F['external.docx'])
    await page.waitForTimeout(2000)
    const hits = track.hits.length
    return { pass: safe(r) && hits === 0, kind: r.kind, ms: r.ms, note: `${describe(r)}; test server got ${hits} request(s)${hits ? `: ${track.hits.slice(0, 4).join(' ')}` : ''}` }
  })

  // 7. Script in text, names and metadata: shown as text and never run.
  add('7', 'script-shaped text in body, style, font, bookmark, header, title', async (page, log) => {
    const r = await open(page, log, F['text-injection.docx'])
    const shown = r.kind === 'doc'
      ? await page.evaluate((p) => (document.querySelector('.opendeck-word-pages')?.textContent ?? '').includes(p), PAYLOAD).catch(() => false)
      : false
    return { pass: r.kind === 'doc' && shown, kind: r.kind, ms: r.ms, note: r.kind === 'doc' ? `payload shown as text: ${shown}` : describe(r) }
  })

  // 8. Part names: a path up, an absolute path, a duplicate part, __proto__ and constructor.
  add('8', 'part names: ../, absolute, duplicate, __proto__, constructor', async (page, log) => {
    const r = await open(page, log, F['part-names.docx'])
    const dup = r.kind === 'doc' && r.head.includes('DUPLICATE_TEXT')
    return { pass: safe(r), kind: r.kind, ms: r.ms, note: `${describe(r)}${r.kind === 'doc' ? `; duplicate part text shown: ${dup}` : ''}` }
  })

  // 9. Truncated files, then seeded corruptions: a document or a message, never blank or stuck.
  add('9a', 'truncated 07-images.docx at 10%, 50%, 90%', async (page, log) => {
    const notes = []
    for (const pct of [10, 50, 90]) {
      const name = `truncated-${pct}.docx`
      const r = await open(page, log, F[name])
      notes.push(`${pct}%: ${r.kind}`)
      if (!safe(r)) return { pass: false, kind: r.kind, ms: r.ms, note: `${name}: ${describe(r)}` }
    }
    return { pass: true, kind: 'alert or doc', ms: 0, note: notes.join(', ') }
  })
  for (const [id, what, tag, from] of [
    ['9b', '40 seeded corruptions of 01-plain.docx (first 20)', '01', 0],
    ['9c', '40 seeded corruptions of 01-plain.docx (last 20)', '01', 20],
    ['9d', '40 seeded corruptions of 07-images.docx (first 20)', '07', 0],
    ['9e', '40 seeded corruptions of 07-images.docx (last 20)', '07', 20],
  ]) {
    add(id, what, async (page, log) => {
      const bad = []
      let longest = 0
      let shown = 0
      let refused = 0
      for (let i = from; i < from + 20; i++) {
        const name = `corrupt-${tag}-${String(i).padStart(2, '0')}.docx`
        const r = await open(page, log, F[name])
        longest = Math.max(longest, r.ms)
        if (r.kind === 'doc') shown++
        if (r.kind === 'alert') refused++
        if (!safe(r)) bad.push(`${name}: ${describe(r)}`)
      }
      return { pass: !bad.length, kind: 'alert or doc', ms: longest, note: `${shown} shown, ${refused} refused, slowest ${longest} ms${bad.length ? ` | ${bad.slice(0, 3).join('; ')}` : ''}` }
    })
  }

  // 10. Missing or broken core parts.
  add('10', 'no document.xml, empty document.xml, wrong root, no [Content_Types].xml', async (page, log) => {
    const expected = [['no-document.docx', 'alert'], ['empty-document.docx', 'alert'], ['wrong-root.docx', 'alert'], ['no-content-types.docx', 'safe']]
    const bad = []
    const notes = []
    for (const [name, want] of expected) {
      const r = await open(page, log, F[name])
      notes.push(`${name}: ${describe(r)}`)
      if (want === 'alert' ? r.kind !== 'alert' : !safe(r)) bad.push(name)
    }
    return { pass: !bad.length, kind: 'alert', ms: 0, note: notes.join(' | ') + (bad.length ? ` | not as expected: ${bad.join(', ')}` : '') }
  })

  // 11. An image that claims 60000 x 60000 pixels: the tab must survive.
  add('11', 'embedded PNG claiming 60000 x 60000 pixels', async (page, log) => {
    const r = await open(page, log, F['huge-png.docx'])
    return { pass: safe(r), kind: r.kind, ms: r.ms, note: describe(r) }
  })

  // Run the jobs, POOL pages at a time.
  const queue = jobs.map((job, index) => ({ job, index }))
  const results = []
  await Promise.all(Array.from({ length: POOL }, async () => {
    while (queue.length) {
      const { job, index } = queue.shift()
      const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
      const log = instrument(page, track.base)
      const t0 = Date.now()
      let verdict
      try {
        verdict = await job.run(page, log)
      } catch (err) {
        verdict = { pass: false, kind: 'error', ms: Date.now() - t0, note: `harness error: ${String(err.message).split('\n')[0]}` }
      }
      const bad = await sweep(page, log, job.options)
      for (const p of log.popups) await p.close().catch(() => {})
      await page.close().catch(() => {})
      results[index] = {
        id: job.id,
        what: job.what,
        pass: verdict.pass && !bad.length,
        kind: verdict.kind,
        ms: verdict.ms,
        note: [verdict.note, ...bad].filter(Boolean).join(' | '),
      }
    }
  }))

  for (const row of results) check(`hostile ${row.id}: ${row.what}`, row.pass, row.note)

  // 12. After every refusal, the same page opens 01-plain.docx again.
  const failedAfter = refusals.filter((r) => !r.ok)
  check(`hostile 12: 01-plain.docx opens in the same page after each of ${refusals.length} refusals`,
    refusals.length > 0 && !failedAfter.length, failedAfter.map((r) => r.after).join(', '))

  console.log('\ncase | what happened | result | time | detail')
  for (const row of results) {
    console.log(`${row.id} | ${row.what} | ${row.pass ? 'PASS' : 'FAIL'} | ${(row.ms / 1000).toFixed(1)} s | ${row.note.slice(0, 240)}`)
  }
  console.log(`built the files in ${built} ms; this case file took ${((Date.now() - started) / 1000).toFixed(1)} s`)

  server.close()
}
