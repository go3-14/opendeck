// Shared by the real-file checks (word.mjs, slides.mjs): arguments, several files at once
// with a time limit each, LibreOffice conversion and the report files.
// The files checked are untrusted: they are only ever read, and LibreOffice gets a copy,
// a fresh profile with macros and link updates off and, on Linux, no network.
import { execFileSync, spawn } from 'node:child_process'
import fs from 'node:fs'
import path from 'node:path'

export const TIME_LIMIT = 60_000

export function args(usage, extensions) {
  const plain = process.argv.slice(2).filter((a) => !a.startsWith('--'))
  const jobs = Number(process.argv.find((a) => a.startsWith('--jobs='))?.slice(7)) || 4
  if (plain.length !== 2) {
    console.error(`usage: ${usage} [--jobs=n]`)
    process.exit(2)
  }
  const [input, output] = plain.map((p) => path.resolve(p))
  const wanted = new RegExp(`\\.(${extensions})$`, 'i')
  const files = fs.readdirSync(input).filter((f) => wanted.test(f)).sort().map((f) => path.join(input, f))
  fs.mkdirSync(output, { recursive: true })
  return { files, output, jobs }
}

/** Runs `work(file)` for every file, `jobs` at a time. An error in one never stops the others. */
export async function pool(files, jobs, work) {
  const queue = [...files]
  await Promise.all(Array.from({ length: Math.min(jobs, queue.length) }, async () => {
    for (let file = queue.shift(); file; file = queue.shift()) await work(file)
  }))
}

/** Rejects with "time limit" when `promise` takes longer than `ms`. */
export function limit(promise, ms = TIME_LIMIT) {
  let timer
  const late = new Promise((_, reject) => { timer = setTimeout(() => reject(new Error(`time limit of ${ms / 1000} s`)), ms) })
  promise.catch(() => {})
  return Promise.race([promise, late]).finally(() => clearTimeout(timer))
}

export const firstLine = (err) => String(err?.message ?? err).split('\n')[0]

// ─── LibreOffice ──────────────────────────────────────────────────────────────

let offline = []
try {
  execFileSync('unshare', ['-rn', 'true'], { stdio: 'ignore' })
  offline = ['unshare', '-rn']
} catch { /* not available: LibreOffice still has link updates off */ }

const item = (where, name, value) => `<item oor:path="${where}"><prop oor:name="${name}" oor:op="fuse"><value>${value}</value></prop></item>`
const SAFE_PROFILE = `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
${item('/org.openoffice.Office.Common/Security/Scripting', 'MacroSecurityLevel', 3)}
${item('/org.openoffice.Office.Common/Security/Scripting', 'DisableMacrosExecution', true)}
${item('/org.openoffice.Office.Writer/Content/Update', 'Link', 0)}
</oor:items>`

let turn = Promise.resolve()
let runs = 0

/**
 * Converts a copy of `file` to PDF, one LibreOffice at a time. `scratch` is a folder of ours;
 * `filter` is the part after "pdf:" in --convert-to and `infilter` the import filter, when
 * LibreOffice should not guess. Returns the PDF's path, or throws.
 */
export function toPdf(file, scratch, filter = '', infilter = '') {
  const run = turn.then(async () => {
    const dir = path.join(scratch, `lo-${++runs}`)
    fs.mkdirSync(path.join(dir, 'profile', 'user'), { recursive: true })
    fs.writeFileSync(path.join(dir, 'profile', 'user', 'registrymodifications.xcu'), SAFE_PROFILE)
    const copy = path.join(dir, `in${path.extname(file).toLowerCase()}`)
    fs.copyFileSync(file, copy)
    const command = [...offline, 'soffice', `-env:UserInstallation=file://${dir}/profile`, '--headless', '--norestore',
      ...(infilter ? [`--infilter=${infilter}`] : []),
      '--convert-to', filter ? `pdf:${filter}` : 'pdf', '--outdir', dir, copy]
    await new Promise((resolve, reject) => {
      const child = spawn(command[0], command.slice(1), { stdio: 'ignore', detached: true, cwd: dir })
      const timer = setTimeout(() => {
        try { process.kill(-child.pid, 'SIGKILL') } catch { /* already gone */ }
        reject(new Error('LibreOffice took more than 60 s'))
      }, TIME_LIMIT)
      child.on('error', reject)
      child.on('exit', () => { clearTimeout(timer); resolve() })
    })
    const pdf = path.join(dir, 'in.pdf')
    if (!fs.existsSync(pdf)) throw new Error('LibreOffice could not convert it')
    return pdf
  })
  turn = run.catch(() => {})
  return run
}

export const pdfPages = (pdf) => Number(/^Pages:\s+(\d+)/m.exec(execFileSync('pdfinfo', [pdf], { encoding: 'utf8' }))?.[1])
export const pdfText = (pdf) => execFileSync('pdftotext', [pdf, '-'], { encoding: 'utf8', maxBuffer: 1 << 28 })

// ─── Report ───────────────────────────────────────────────────────────────────

/**
 * Writes results.json and summary.md, worst first. Every result has `file`, `rank`
 * (0 is worst), `status` and `reasons` (a list of short texts).
 */
export function report(output, title, results) {
  const sorted = [...results].sort((a, b) => a.rank - b.rank || (b.score ?? 0) - (a.score ?? 0) || a.file.localeCompare(b.file))
  fs.writeFileSync(path.join(output, 'results.json'), JSON.stringify(sorted, null, 2))
  const counts = {}
  for (const r of sorted) counts[r.status] = (counts[r.status] ?? 0) + 1
  const cell = (t) => String(t).replace(/\|/g, '\\|').replace(/\s+/g, ' ').slice(0, 240)
  fs.writeFileSync(path.join(output, 'summary.md'), [
    `# ${title}`, '',
    `${sorted.length} files: ${Object.entries(counts).map(([k, n]) => `${n} ${k}`).join(', ')}.`, '',
    '| File | Status | Reason |', '|---|---|---|',
    ...sorted.map((r) => `| ${cell(r.file)} | ${r.status} | ${cell(r.reasons[0] ?? '')} |`), '',
  ].join('\n'))
}
