// What a new user meets: the welcome card, the three sample files on the start screen,
// and "Report a problem", which must never carry anything of the file it was used on.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { base, browser, check, menuItem, openMenu, root, watch, work } from '../harness.mjs'
import { EXPECTED, fakeDisk, onDisk, openWord, wordSamples } from '../word/open.mjs'

const UNUSUAL = 'Zyzzogeton'
const card = (page) => page.getByRole('region', { name: 'Welcome to Opendeck' })
const dialog = (page) => page.getByRole('dialog', { name: 'Report a problem' })
const box = (page) => page.getByRole('textbox', { name: 'Details for the report' })
const focused = (page) => page.evaluate(() => document.activeElement?.getAttribute('aria-label') || document.activeElement?.textContent.trim())
/** Whether any of these, or what is in them, runs off the side of the window. */
const offSide = (page, selector) => page.evaluate((sel) => [...document.querySelectorAll(sel)].some((e) => [e, ...e.querySelectorAll('*')].some((x) => {
  const box = x.getBoundingClientRect()
  return box.width > 1 && (box.right > window.innerWidth + 0.5 || box.left < -0.5)
})), selector)

async function newPage(options = {}, setup) {
  const context = await browser.newContext({ viewport: { width: 1200, height: 850 }, ...options })
  const page = await context.newPage()
  const problems = watch(page)
  if (setup) await setup(page)
  return { context, page, problems }
}
const quiet = (problems) => problems.filter((p) => !EXPECTED.test(p))

async function start(page) {
  await page.goto(base)
  await page.waitForSelector('h1:has-text("Open a file")')
}

async function welcome() {
  const { context, page, problems } = await newPage()
  await start(page)
  check('welcome: the card shows on the first visit, not as a dialog', await card(page).isVisible() && await page.getByRole('dialog').count() === 0)
  const text = await card(page).innerText()
  check('welcome: says how to open, what can be edited, and that files stay here', /drop it/.test(text) && /Word files can be edited and saved/.test(text) && /stay on this device/.test(text), text)
  check('welcome: no downloads button outside the extension', await page.getByRole('button', { name: /Open downloads automatically/ }).count() === 0)
  await page.reload()
  check('welcome: still there after a reload', await card(page).isVisible())
  await card(page).getByRole('button', { name: 'Got it' }).focus()
  await page.keyboard.press('Enter')
  check('welcome: "Got it" closes it from the keyboard', await card(page).count() === 0)
  check('welcome: focus goes to "Choose file"', await focused(page) === 'Choose file', await focused(page))
  await page.reload()
  await page.waitForSelector('h1')
  check('welcome: stays closed after a reload', await card(page).count() === 0)
  check('welcome: no console errors', problems.length === 0, problems.join(' | '))
  await context.close()

  const blocked = await newPage({}, (p) => p.addInitScript(() => {
    Object.defineProperty(window, 'localStorage', { configurable: true, get() { throw new DOMException('blocked', 'SecurityError') } })
  }))
  await start(blocked.page)
  check('welcome: without storage the card still shows', await card(blocked.page).isVisible())
  await card(blocked.page).getByRole('button', { name: 'Got it' }).click()
  check('welcome: without storage it can still be closed', await card(blocked.page).count() === 0)
  check('welcome: without storage the page has no errors', blocked.problems.length === 0, blocked.problems.join(' | '))
  await blocked.context.close()
}

/** In the extension (a pretend chrome.permissions): the button opens Settings and asks for nothing. */
async function inExtension() {
  const { context, page, problems } = await newPage({}, (p) => p.addInitScript(() => {
    window.__asked = 0
    const event = { addListener: () => {}, removeListener: () => {} }
    window.chrome = {
      runtime: { getURL: () => 'chrome-extension://test/' },
      permissions: {
        contains: async () => false, getAll: async () => ({ origins: [] }),
        request: async () => { window.__asked++; return false }, onAdded: event, onRemoved: event,
      },
      storage: { local: { get: async () => ({}), set: async () => {}, onChanged: event } },
    }
  }))
  await start(page)
  check('extension: nothing asks for access on the start screen', await page.evaluate(() => window.__asked) === 0)
  await card(page).getByRole('button', { name: 'Open downloads automatically…' }).click()
  await page.getByRole('dialog', { name: 'Settings' }).waitFor()
  check('extension: the welcome button opens Settings', true)
  check('extension: it does not ask for access by itself', await page.evaluate(() => window.__asked) === 0)
  await page.keyboard.press('Escape')
  await page.getByRole('button', { name: 'PDF sample' }).click()
  await page.waitForSelector('[aria-label="Slide 2"]', { timeout: 60000 })
  await openMenu(page)
  await menuItem(page, 'Report a problem').click()
  check('extension: the report says "extension"', (await box(page).inputValue()).includes('Running as: extension'))
  check('extension: no console errors', problems.length === 0, problems.join(' | '))
  await context.close()
}

async function samples() {
  for (const name of ['sample.docx', 'sample.pptx', 'sample.pdf']) {
    const size = fs.statSync(path.join(root, 'public', 'samples', name)).size
    check(`samples: ${name} is under 100 KB`, size < 100 * 1024, `${size} bytes`)
  }
  const { context, page, problems } = await newPage({}, fakeDisk)
  const foreign = []
  page.on('request', (r) => { if (!r.url().startsWith(new URL(base).origin) && !/^(blob|data):/.test(r.url())) foreign.push(r.url()) })

  const open = async (label) => {
    await start(page)
    check(`samples: nothing is in Recent before the ${label} sample`, await page.getByRole('region', { name: 'Recent files' }).count() === 0)
    await page.getByRole('button', { name: `${label} sample` }).focus()
    await page.keyboard.press('Enter')
  }
  /** After a reload the start screen must list nothing. */
  const notKept = async (label) => {
    await page.waitForTimeout(500)
    await start(page)
    check(`samples: the ${label} sample is not added to Recent`, await page.getByRole('region', { name: 'Recent files' }).count() === 0)
  }

  await open('PowerPoint')
  await page.waitForSelector('[aria-label="Slide 3"]', { timeout: 60000 })
  check('samples: PowerPoint has 3 slides', await page.locator('[aria-label="Slide 4"]').count() === 0)
  await page.keyboard.press('F5')
  await page.keyboard.press('End')
  const show = page.locator('.fixed.inset-0.z-50 canvas[aria-label^="Slide"]')
  await show.waitFor()
  await page.keyboard.press('Home')
  await page.keyboard.press('s')
  check('samples: PowerPoint has speaker notes', await page.getByText('These are speaker notes').first().isVisible())
  await page.keyboard.press('s')
  await page.keyboard.press('ArrowRight')
  await page.keyboard.press('ArrowRight')
  await page.waitForTimeout(800)
  const before = await show.evaluate((c) => c.toDataURL())
  await page.keyboard.press('ArrowRight')
  await page.waitForTimeout(800)
  check('samples: PowerPoint slide 3 builds on a click', before !== await show.evaluate((c) => c.toDataURL()) && /3/.test(await show.getAttribute('aria-label')))
  await page.keyboard.press('Escape')
  await notKept('PowerPoint')

  await open('PDF')
  await page.waitForSelector('[aria-label="Slide 2"]', { timeout: 60000 })
  await page.waitForFunction(() => document.querySelector('main')?.textContent.includes('Library opening hours'))
  check('samples: PDF has 2 pages with selectable text', await page.locator('[aria-label="Slide 3"]').count() === 0)
  await notKept('PDF')

  await open('Word')
  await page.waitForFunction(() => document.querySelector('.opendeck-word-pages')?.textContent.includes('Watering plan'), null, { timeout: 90000 })
  check('samples: Word shows its heading, list and table', await page.evaluate(() => {
    const text = document.querySelector('.opendeck-word-pages').textContent
    return ['Things to try', 'Press Ctrl+F', 'Cactus'].every((t) => text.includes(t))
  }))
  check('samples: Word has nothing the viewer cannot show', await page.getByText(/not shown/i).count() === 0)
  await page.getByRole('button', { name: 'Edit', exact: true }).click()
  await page.getByRole('button', { name: 'Done', exact: true }).waitFor()
  await page.locator('.opendeck-word-pages .docx-line', { hasText: 'change this sentence' }).first().click()
  await page.keyboard.press('End')
  await page.keyboard.type(' MYEDIT')
  await page.waitForSelector('[data-save-state="changed"]', { state: 'attached' })
  await page.keyboard.press('Control+s')
  await page.waitForSelector('[data-save-state="saved"]', { state: 'attached', timeout: 15000 })
  const picks = await page.evaluate(() => window.__disk.picks)
  check('samples: the first save of the Word sample asks where', picks.length === 1, JSON.stringify(picks))
  const saved = await onDisk(page, 'saved.docx')
  const xml = saved && await (await JSZip.loadAsync(saved)).file('word/document.xml').async('string')
  check('samples: the saved file holds the edit', !!xml?.includes('MYEDIT'))
  check('samples: no requests to other sites', foreign.length === 0, foreign.join(' '))
  check('samples: no console errors', quiet(problems).length === 0, quiet(problems).slice(0, 3).join(' | '))
  await context.close()

  const broken = await newPage({}, (p) => p.route('**/samples/**', (route) => route.fulfill({ status: 404, body: '' })))
  await start(broken.page)
  await broken.page.getByRole('button', { name: 'Word sample' }).click()
  await broken.page.getByRole('alert').waitFor()
  check('samples: one that cannot be loaded says so and stays on the start screen', /Could not load the sample/.test(await broken.page.getByRole('alert').innerText()) && await broken.page.locator('h1').count() === 1)
  await broken.context.close()
}

/** Opens More → Report a problem, checks the dialog, opens the form and returns both texts. */
async function report(context, page, label) {
  const github = []
  await context.route(/^https:\/\/github\.com\//, (route) => {
    github.push(route.request().url())
    return route.fulfill({ status: 200, contentType: 'text/html', body: '<title>stub</title>' })
  })
  await openMenu(page)
  await menuItem(page, 'Report a problem').click()
  await dialog(page).waitFor()
  const details = await box(page).inputValue()
  check(`report ${label}: nothing is sent while the dialog is open`, github.length === 0, github.join(' '))
  await page.keyboard.press('Escape')
  await dialog(page).waitFor({ state: 'detached' })
  await page.waitForFunction(() => document.activeElement?.getAttribute('aria-label') === 'More actions', null, { timeout: 5000 }).catch(() => {})
  check(`report ${label}: Escape closes it and focus returns to More`, await focused(page) === 'More actions', await focused(page))

  await openMenu(page)
  await menuItem(page, 'Report a problem').click()
  await box(page).fill(`${details}\nadded by me: a & b = 100% #1`)
  const [popup] = await Promise.all([page.waitForEvent('popup'), dialog(page).getByRole('button', { name: 'Open the form on GitHub' }).click()])
  await popup.waitForLoadState('domcontentloaded').catch(() => {})
  const url = new URL(popup.url())
  check(`report ${label}: the form gets the edited text`, url.searchParams.get('details') === `${details}\nadded by me: a & b = 100% #1`, popup.url())
  check(`report ${label}: only template, version and details are in the address`, [...url.searchParams.keys()].join(',') === 'template,version,details')
  check(`report ${label}: the file's name is not in the address or the request`, ![popup.url(), ...github].some((u) => decodeURIComponent(u).toLowerCase().includes(UNUSUAL.toLowerCase())), popup.url())
  check(`report ${label}: the form cannot reach back`, await popup.evaluate(() => window.opener === null))
  await popup.close()
  return details
}

async function reports() {
  const form = fs.readFileSync(path.join(root, '.github', 'ISSUE_TEMPLATE', 'bug.yml'), 'utf8')
  check('report: bug.yml has the fields version and details', /- type: input\s+id: version\b/.test(form) && /- type: textarea\s+id: details\b/.test(form))
  const { version } = JSON.parse(fs.readFileSync(path.join(root, 'public', 'manifest.json'), 'utf8'))

  const pdf = path.join(work, `${UNUSUAL} plans.pdf`)
  fs.copyFileSync(path.join(root, 'public', 'samples', 'sample.pdf'), pdf)
  const slides = await newPage()
  await start(slides.page)
  await slides.page.setInputFiles('input[type=file]', pdf)
  await slides.page.waitForSelector('[aria-label="Slide 2"]', { timeout: 60000 })
  const details = await report(slides.context, slides.page, 'for a PDF')
  const lines = details.split('\n')
  check('report for a PDF: version, where it runs, browser and file type', lines.length === 4 && lines[0] === `Opendeck version: ${version}`
    && lines[1] === 'Running as: web app' && /^Browser: Chrome \d+$/.test(lines[2]) && lines[3] === 'File type: .pdf', details)
  check('report for a PDF: no console errors', slides.problems.length === 0, slides.problems.join(' | '))
  await slides.context.close()

  // A Word file with something that is not shown: its kind is named, its words are not.
  const zip = await JSZip.loadAsync(fs.readFileSync(path.join(wordSamples(), '01-plain.docx')))
  zip.file('word/vbaProject.bin', 'not run')
  const word = path.join(work, `${UNUSUAL}.docx`)
  fs.writeFileSync(word, await zip.generateAsync({ type: 'nodebuffer' }))
  const doc = await newPage()
  await openWord(doc.page, word)
  const text = await report(doc.context, doc.page, 'for Word')
  check('report for Word: file type and what is not shown', text.includes('File type: .docx') && /In the Word file but not shown: .*macros/.test(text), text)
  check('report for Word: none of its text', !text.includes('EDITME'))
  check('report for Word: no console errors', quiet(doc.problems).length === 0, quiet(doc.problems).slice(0, 3).join(' | '))
  await doc.context.close()
}

/** 400 px wide, both themes: nothing runs off the side, and the whole start screen can be reached. */
async function narrow() {
  for (const theme of ['light', 'dark']) {
    const { context, page } = await newPage({ viewport: { width: 400, height: 560 }, colorScheme: theme })
    await start(page)
    check(`narrow ${theme}: nothing on the start screen runs off the side`, !(await offSide(page, '#root')))
    const top = await page.locator('h1').boundingBox()
    check(`narrow ${theme}: the heading is not cut off at the top`, top.y >= 0, `${top.y}`)
    await page.getByRole('button', { name: 'PDF sample' }).click()
    await page.waitForSelector('button[aria-label="More actions"]')
    await openMenu(page)
    await menuItem(page, 'Report a problem').click()
    await dialog(page).waitFor()
    await page.waitForTimeout(300)
    check(`narrow ${theme}: the report dialog fits`, !(await offSide(page, '[role=dialog]')))
    await context.close()
  }
}

export default async function run() {
  for (const part of [welcome, inExtension, samples, reports, narrow]) {
    try {
      await part()
    } catch (err) {
      check(`first minute, ${part.name} checks ran`, false, String(err))
    }
  }
}
