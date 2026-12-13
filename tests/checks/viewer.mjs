// Normal view: moving between slides and zooming (mouse wheel, keys, header), what is
// reset when another file is opened, and opening a PDF link (?mode=url).
import fs from 'node:fs'
import { SHOW, base, browser, check, fixture, openFixture, origin, pdfFixture, showSlide, watch } from '../harness.mjs'

const counter = async (page) => (await page.locator('header').innerText()).match(/(\d+) \/ (\d+)/)?.[0]
const zoomText = async (page) => (await page.locator('header').innerText()).match(/(\d+)%/)?.[1]

/** Answers every request for a path ending in .pdf with the PDF fixture, after `delay` ms. */
async function servePdf(page, delay = 0) {
  const bytes = fs.readFileSync(pdfFixture)
  await page.route((url) => url.pathname.endsWith('.pdf'), async (route) => {
    if (delay) await new Promise((r) => setTimeout(r, delay))
    await route.fulfill({ status: 200, contentType: 'application/pdf', body: bytes }).catch(() => undefined)
  })
}

/** Opens the viewer at ?mode=url&src=<src>; resolves when page 1 (or an error) shows. */
async function openLink(page, src) {
  await page.goto(`${base}?mode=url&src=${src}`)
  await page.waitForSelector('[aria-label="Slide 1"], [role=alert]', { timeout: 30000 })
}

export default async function viewer() {
  try {
    const { page, problems } = await openFixture()

    // Mouse wheel: changes slides in the viewer (Ctrl+wheel still zooms)
    await showSlide(page, 6)
    await page.mouse.move(700, 500)
    await page.mouse.wheel(0, 120)
    await page.waitForTimeout(150)
    check('wheel down moves to the next slide', (await counter(page)) === '7 / 8', String(await counter(page)))
    await page.waitForTimeout(450)
    await page.mouse.wheel(0, -120)
    await page.waitForTimeout(150)
    check('wheel up moves to the previous slide', (await counter(page)) === '6 / 8', String(await counter(page)))
    await page.waitForTimeout(450)
    const zoomBefore = await zoomText(page)
    await page.keyboard.down('Control')
    await page.mouse.wheel(0, -120)
    await page.keyboard.up('Control')
    await page.waitForTimeout(200)
    check('Ctrl+wheel zooms instead of changing slides', (await zoomText(page)) !== zoomBefore && (await counter(page)) === '6 / 8')
    await page.keyboard.press('0') // back to fit

    // The tab is named after the open file.
    const title = await page.title()
    check('tab title: the file name, then Opendeck', title.startsWith('rich.pptx') && title.endsWith('Opendeck'), title)

    // F5 starts the slideshow even while typing in the search box (and does not reload).
    await showSlide(page, 1)
    await page.keyboard.press('Control+f')
    await page.focus('[role=search] input')
    await page.evaluate(() => { window.__sameDocument = true })
    await page.keyboard.press('F5')
    const showing = await page.waitForSelector(SHOW, { timeout: 5000 }).then(() => true, () => false)
    check('F5 in the search box starts the slideshow', showing && (await page.evaluate(() => window.__sameDocument === true)))
    if (showing) {
      await page.keyboard.press('Escape')
      await page.waitForSelector(SHOW, { state: 'detached' })
    }

    // Opening another file starts fresh: no leftover search jumping to a match, no zoom.
    await page.click('[role=search] button:has-text("Close")').catch(() => undefined)
    await page.keyboard.press('Control+f')
    await page.fill('[role=search] input', 'note')
    await page.waitForSelector('[role=search] li')
    await page.click('[role=search] button:has-text("Close")')
    const fit = await zoomText(page)
    await page.click('button[aria-label="Zoom in"]')
    await page.evaluate(() => { document.querySelector('aside').dataset.previous = 'yes' })
    await page.setInputFiles('input[type=file]', fixture)
    await page.waitForSelector('aside:not([data-previous]) [aria-label="Slide 8"]', { timeout: 30000 })
    await page.waitForTimeout(300)
    check('a new file opens at slide 1 after a closed search', (await counter(page)) === '1 / 8', String(await counter(page)))
    check('a new file opens fitted to the window', (await zoomText(page)) === fit, `${await zoomText(page)}% (fit is ${fit}%)`)
    await page.keyboard.press('Control+f')
    check('a new file starts with an empty search', (await page.inputValue('[role=search] input')) === '')

    check('viewer: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('viewer checks ran', false, String(err))
  }

  try {
    // A slow open that started first does not replace a file opened after it.
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await servePdf(page, 2500)
    await page.goto(`${base}?mode=url&src=${origin}/slow/report.pdf`)
    await page.waitForSelector('[role=status]:has-text("Downloading")')
    await page.setInputFiles('input[type=file]', fixture)
    await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 })
    await page.waitForTimeout(4000) // the PDF has arrived and been read by now
    const shown = { slides: await page.locator('aside button[aria-label^=Slide]').count(), header: await page.locator('header').innerText() }
    check('stale open: the file opened last stays shown', shown.slides === 8 && shown.header.includes('rich.pptx'), JSON.stringify(shown))
    await page.close()
  } catch (err) {
    check('stale open checks ran', false, String(err))
  }

  try {
    // PDF links (?mode=url): only web and file links to a .pdf path are opened.
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    const problems = watch(page)
    let requests = 0
    await page.route((url) => url.pathname === '/site/page.html', (route) => { requests++; return route.fulfill({ status: 200, contentType: 'text/html', body: '<p>hi</p>' }) })
    await openLink(page, `${origin}/site/page.html`)
    const refused = (await page.locator('[role=alert]').count()) === 1 && requests === 0
    check('PDF link: a link whose path is not a .pdf shows an error and is not fetched', refused, `requests: ${requests}`)

    const dataLink = `data:application/pdf;base64,${fs.readFileSync(pdfFixture).toString('base64')}`
    await openLink(page, dataLink)
    check('PDF link: a link that is not http, https or file shows an error', (await page.locator('[role=alert]').count()) === 1)

    await servePdf(page)
    await openLink(page, `${origin}/docs/bad%E0%A4%A.pdf`)
    check('PDF link: a file name that cannot be decoded still opens', (await page.locator('[aria-label="Slide 2"]').count()) === 1 && (await page.locator('[role=alert]').count()) === 0)

    await openLink(page, `${origin}/docs/report.pdf`)
    check('PDF link: a PDF link renders', (await page.locator('[aria-label="Slide 2"]').count()) === 1 && (await page.locator('header').innerText()).includes('report.pdf'))
    await page.waitForTimeout(1500) // Recents are saved in the background
    await page.goto(base)
    await page.waitForSelector('h1')
    await page.waitForTimeout(500)
    check('PDF link: the file is not added to Recents', (await page.locator('section[aria-label="Recent files"] li').count()) === 0)
    check('PDF link: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))

    // The viewer refuses to run inside a frame.
    await page.goto(`${origin}/__blank.html`)
    await page.evaluate((src) => new Promise((resolve) => {
      const frame = document.createElement('iframe')
      frame.onload = resolve
      frame.src = src
      document.body.append(frame)
    }), base)
    await page.waitForTimeout(1000)
    const framed = await page.evaluate(() => document.querySelector('iframe').contentDocument.getElementById('root')?.childElementCount)
    check('a framed viewer renders nothing', framed === 0, `root children: ${framed}`)
    await page.close()
  } catch (err) {
    check('PDF link checks ran', false, String(err))
  }
}
