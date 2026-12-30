// tests/visual.mjs
// Visual regression test: renders every slide of a few decks in real Chrome and
// compares the canvas pixels with stored reference images.
//
//   npm run build
//   npm run test:visual                    compare with tests/baseline/<platform>/
//   npm run test:visual -- --update        (re)write the reference images
//   npm run test:visual -- --allow-missing don't fail when a reference is missing
//                                          (new images go to tests/output/new/ instead)
//   npm run test:visual -- --word-only     only the Word pages (with --update: only their references)
//
// Fonts differ between operating systems, so references are kept per platform
// (tests/baseline/win32, linux, darwin). A slide fails when more than 1% of its
// pixels differ; a diff image is written to tests/output/diff/ for inspection.
//
// Word pages (word-*.png) are pictures of one .docx page element. They are taken on linux
// only, in a Chrome that sees just the fonts Opendeck bundles (see wordFontConfig), so the
// result does not depend on what the computer has installed.

import { execFileSync } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import pixelmatch from 'pixelmatch'
import { PNG } from 'pngjs'
import { launchChrome } from '../scripts/chrome.mjs'
import { serve, settle } from '../scripts/lib.mjs'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const dist = path.join(root, 'dist')
if (!fs.existsSync(path.join(dist, 'viewer.html'))) {
  console.error('dist/ is missing: run "npm run build" first.')
  process.exit(2)
}

const update = process.argv.includes('--update')
const allowMissing = process.argv.includes('--allow-missing')
const wordOnly = process.argv.includes('--word-only')
const MAX_DIFF = 0.01 // fraction of pixels allowed to differ

const baselineDir = path.join(root, 'tests', 'baseline', process.platform)
const outDir = path.join(root, 'tests', 'output')
fs.rmSync(outDir, { recursive: true, force: true })

// ─── Decks under test ─────────────────────────────────────────────────────────

const work = fs.mkdtempSync(path.join(os.tmpdir(), 'opendeck-visual-'))
const fixture = path.join(work, 'rich.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), fixture], { stdio: 'pipe' })
// Chinese and Japanese wrapping (issue #11): a separate one-slide deck, so the 8-slide fixture is unchanged.
const cjkFixture = path.join(work, 'cjk.pptx')
execFileSync(process.execPath, [path.join(root, 'tests', 'make-fixtures.mjs'), cjkFixture, '--cjk'], { stdio: 'pipe' })
const decks = [
  ['fixture', fixture],
  ['cjk', cjkFixture],
  ['demo', path.join(root, 'store', 'sample', 'Quarterly Business Review.pptx')],
]

// ─── Run ──────────────────────────────────────────────────────────────────────

const server = await serve(dist)
const browser = await launchChrome()
const page = await browser.newPage({ viewport: { width: 1400, height: 900 }, deviceScaleFactor: 1 })

const decode = (buf) => PNG.sync.read(buf)
let failed = 0
let missing = 0
let passed = 0

/** Compares one picture with its reference (or writes it, with --update). Same rules as the slides. */
function judge(id, actual) {
  const ref = path.join(baselineDir, `${id}.png`)
  if (update) {
    fs.mkdirSync(baselineDir, { recursive: true })
    fs.writeFileSync(ref, actual)
    console.log(`wrote  ${id}`)
    return
  }
  if (!fs.existsSync(ref)) {
    missing++
    fs.mkdirSync(path.join(outDir, 'new'), { recursive: true })
    fs.writeFileSync(path.join(outDir, 'new', `${id}.png`), actual)
    console.log(`${allowMissing ? 'NEW ' : 'FAIL'}  ${id}  (no reference image)`)
    if (!allowMissing) failed++
    return
  }
  const a = decode(actual)
  const b = decode(fs.readFileSync(ref))
  if (a.width !== b.width || a.height !== b.height) {
    console.log(`FAIL  ${id}  (size ${a.width}x${a.height}, expected ${b.width}x${b.height})`)
    failed++
    return
  }
  const diff = new PNG({ width: a.width, height: a.height })
  const bad = pixelmatch(a.data, b.data, diff.data, a.width, a.height, { threshold: 0.1 })
  const ratio = bad / (a.width * a.height)
  if (ratio > MAX_DIFF) {
    fs.mkdirSync(path.join(outDir, 'diff'), { recursive: true })
    fs.writeFileSync(path.join(outDir, 'diff', `${id}.png`), PNG.sync.write(diff))
    fs.writeFileSync(path.join(outDir, 'diff', `${id}-actual.png`), actual)
    console.log(`FAIL  ${id}  (${(ratio * 100).toFixed(2)}% of pixels differ)`)
    failed++
  } else {
    passed++
    console.log(`PASS  ${id}  (${(ratio * 100).toFixed(2)}%)`)
  }
}

// ─── Word pages ───────────────────────────────────────────────────────────────

/** The Word samples pictured: [sample, 'first' page or 'all' pages]. */
const WORD_PAGES = [
  ['02-styles', 'first'],
  ['04-tables', 'first'],
  ['05-textboxes', 'first'],
  ['06-tabs', 'first'],
  ['08-headers-footers', 'first'],
  ['09-footnotes-endnotes', 'first'],
  ['10-toc', 'first'],
  ['18-form-controls', 'first'],
  ['19-sections', 'all'],
  ['23-resume', 'first'],
  ['26-charts', 'first'],
]

/**
 * A fontconfig file that lists only the fonts Opendeck bundles, plus the names the samples
 * use (Verdana, Georgia, Arial, ...) mapped to the bundled font with the same metrics. Without
 * it, a name the computer has installed (Verdana, Consolas) would be drawn in that font.
 */
function wordFontConfig(fontsDir, cacheDir) {
  const alias = (from, to) => `  <alias binding="same"><family>${from}</family><prefer><family>${to}</family></prefer></alias>`
  return [
    '<?xml version="1.0"?>',
    '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">',
    '<fontconfig>',
    `  <dir>${fontsDir}</dir>`,
    `  <cachedir>${cacheDir}</cachedir>`,
    alias('Arial', 'Liberation Sans'),
    alias('Helvetica', 'Liberation Sans'),
    alias('Verdana', 'Liberation Sans'),
    alias('Times New Roman', 'Liberation Serif'),
    alias('Georgia', 'Liberation Serif'),
    alias('Courier New', 'Liberation Mono'),
    alias('Consolas', 'Liberation Mono'),
    alias('Calibri', 'Carlito'),
    alias('Cambria', 'Caladea'),
    '</fontconfig>',
    '',
  ].join('\n')
}

for (const [name, file] of wordOnly ? [] : decks) {
  await page.goto(`${server.url}/viewer.html?mode=manual`)
  await page.setInputFiles('input[type=file]', file)
  await page.waitForSelector('[aria-label="Slide 1"]', { timeout: 60000 })
  const count = await page.locator('aside button[aria-label^="Slide"]').count()

  for (let n = 1; n <= count; n++) {
    await page.click(`[aria-label="Slide ${n}"]`)
    await settle(page)
    await page.waitForTimeout(150)
    const dataUrl = await page.evaluate(() => document.querySelector('main canvas').toDataURL('image/png'))
    const actual = Buffer.from(dataUrl.split(',')[1], 'base64')
    const id = `${name}-${String(n).padStart(2, '0')}`
    const ref = path.join(baselineDir, `${id}.png`)

    if (update) {
      fs.mkdirSync(baselineDir, { recursive: true })
      fs.writeFileSync(ref, actual)
      console.log(`wrote  ${id}`)
      continue
    }
    if (!fs.existsSync(ref)) {
      missing++
      fs.mkdirSync(path.join(outDir, 'new'), { recursive: true })
      fs.writeFileSync(path.join(outDir, 'new', `${id}.png`), actual)
      console.log(`${allowMissing ? 'NEW ' : 'FAIL'}  ${id}  (no reference image)`)
      if (!allowMissing) failed++
      continue
    }

    const a = decode(actual)
    const b = decode(fs.readFileSync(ref))
    if (a.width !== b.width || a.height !== b.height) {
      console.log(`FAIL  ${id}  (size ${a.width}x${a.height}, expected ${b.width}x${b.height})`)
      failed++
      continue
    }
    const diff = new PNG({ width: a.width, height: a.height })
    const bad = pixelmatch(a.data, b.data, diff.data, a.width, a.height, { threshold: 0.1 })
    const ratio = bad / (a.width * a.height)
    if (ratio > MAX_DIFF) {
      fs.mkdirSync(path.join(outDir, 'diff'), { recursive: true })
      fs.writeFileSync(path.join(outDir, 'diff', `${id}.png`), PNG.sync.write(diff))
      fs.writeFileSync(path.join(outDir, 'diff', `${id}-actual.png`), actual)
      console.log(`FAIL  ${id}  (${(ratio * 100).toFixed(2)}% of pixels differ)`)
      failed++
    } else {
      passed++
      console.log(`PASS  ${id}  (${(ratio * 100).toFixed(2)}%)`)
    }
  }
}

if (process.platform !== 'linux') {
  console.log('\nSKIP  Word pages: their references are kept for linux only')
} else {
  const wordDir = path.join(work, 'word')
  execFileSync(process.execPath, [path.join(root, 'tests', 'word', 'make-samples.mjs'), wordDir], { stdio: 'pipe' })
  const fontsConf = path.join(work, 'fonts.conf')
  fs.mkdirSync(path.join(work, 'fc-cache'), { recursive: true })
  fs.writeFileSync(fontsConf, wordFontConfig(path.join(root, 'node_modules', '@docx-editor.dev', 'fonts', 'assets'), path.join(work, 'fc-cache')))
  const wordBrowser = await launchChrome({ env: { ...process.env, FONTCONFIG_FILE: fontsConf } })
  // Tall enough for a whole Letter page (1056 px at 100%): an element screenshot cannot go past the viewport.
  const wordPage = await wordBrowser.newPage({ viewport: { width: 1400, height: 1300 }, deviceScaleFactor: 1 })
  const totalOf = () => wordPage.getAttribute('button[aria-label^="Go to page"]', 'aria-label').then((label) => Number(label.match(/ of (\d+)$/)?.[1] ?? 0))

  for (const [sample, which] of WORD_PAGES) {
    await wordPage.goto(`${server.url}/viewer.html`)
    await wordPage.setInputFiles('input[type=file]', path.join(wordDir, `${sample}.docx`))
    // The page count is shown once every page is laid out; the fonts must be in before the pictures.
    await wordPage.waitForFunction(() => /of \d+$/.test(document.querySelector('button[aria-label^="Go to page"]')?.getAttribute('aria-label') || ''), null, { timeout: 120000 })
    await wordPage.evaluate(() => document.fonts.ready)
    await wordPage.mouse.move(0, 0)
    await wordPage.waitForTimeout(800)
    const total = await totalOf()
    const count = which === 'all' ? total : 1
    await wordPage.waitForFunction((n) => document.querySelectorAll('.docx-page').length >= n, count, { timeout: 60000 })
    const zoom = (await wordPage.locator('header').innerText()).match(/\d+%/)?.[0] ?? '?'
    console.log(`      ${sample}: ${total} pages, zoom ${zoom}`)

    for (let n = 1; n <= count; n++) {
      const actual = await wordPage.locator('.docx-page').nth(n - 1).screenshot()
      judge(`word-${sample}-${String(n).padStart(2, '0')}`, actual)
    }
  }
  await wordBrowser.close()
}

await browser.close()
server.close()
fs.rmSync(work, { recursive: true, force: true })

if (update) {
  console.log(`\nreferences written to ${path.relative(root, baselineDir)}`)
} else {
  console.log(`\n${passed} passed, ${failed} failed${missing ? `, ${missing} without a reference` : ''}`)
  if (failed) {
    console.log('Differences: tests/output/diff/. If the change is intended, run: npm run test:visual -- --update')
    process.exit(1)
  }
}
