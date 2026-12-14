// Hyperlinks in slide text (issue #9): drawn in the theme's hyperlink colour and underlined;
// http, https and mailto links become real links in the text layer (new tab, no opener, no
// referrer), reachable with Tab; in the slideshow a click on a link opens it and stays on the slide.
// Every other target (javascript:, data:, file:, a link to another slide) is drawn but not clickable.
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { SHOW, browser, check, fixture, openDeck, settle, watch, work } from '../harness.mjs'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HTTPS = 'https://example.com/docs?a=1&b=2'
const MAIL = 'mailto:team@example.com'
const UNSAFE = {
  rId91: 'javascript:alert(1)',
  rId92: 'data:text/html,<script>alert(1)</script>',
  rId93: 'file:///etc/passwd',
  rId94: '  JavaScript:alert(1)',
}
// Theme hyperlink colour of the fixture deck (<a:hlink> 0563C1).
const HLINK = [0x05, 0x63, 0xc1]

const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')
const run = (t) => `<a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r>`
const linkRun = (t, rId, extra = '') =>
  `<a:r><a:rPr lang="en-US"><a:hlinkClick r:id="${rId}"${extra}/></a:rPr><a:t>${t}</a:t></a:r>`
const para = (runs) => `<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr>${runs}</a:p>`

/** The fixture deck with slide 1's body text replaced by text with links of every kind. */
async function linkDeck() {
  const zip = await JSZip.loadAsync(fs.readFileSync(fixture))
  const part = 'ppt/slides/slide1.xml'
  const xml = await zip.file(part).async('string')
  const body =
    '<p:txBody><a:bodyPr/><a:lstStyle/>' +
    para(run('Visit ') + linkRun('the example site', 'rId90') + run(' today.')) +
    para(run('Mail ') + linkRun('the team', 'rId95')) +
    para(run('Bad ') + linkRun('scriptlink', 'rId91') + run(' and ') + linkRun('datalink', 'rId92') + run(' and ') +
      linkRun('filelink', 'rId93') + run(' and ') + linkRun('caselink', 'rId94')) +
    para(run('Jump ') + linkRun('slidelink', 'rId96', ' action="ppaction://hlinksldjump"') + run(' and ') +
      linkRun('missinglink', 'rId99')) +
    '</p:txBody>'
  const replaced = xml.replace(/<p:txBody>(?:(?!<\/p:txBody>)[\s\S])*First bullet[\s\S]*?<\/p:txBody>/, body)
  if (replaced === xml) throw new Error('slide 1 body text not found')
  zip.file(part, replaced)

  const relsPart = 'ppt/slides/_rels/slide1.xml.rels'
  const extra =
    `<Relationship Id="rId90" Type="${REL}/hyperlink" Target="${esc(HTTPS)}" TargetMode="External"/>` +
    `<Relationship Id="rId95" Type="${REL}/hyperlink" Target="${esc(MAIL)}" TargetMode="External"/>` +
    Object.entries(UNSAFE).map(([id, t]) => `<Relationship Id="${id}" Type="${REL}/hyperlink" Target="${esc(t)}" TargetMode="External"/>`).join('') +
    `<Relationship Id="rId96" Type="${REL}/slide" Target="slide2.xml"/>`
  const rels = await zip.file(relsPart).async('string')
  zip.file(relsPart, rels.replace('</Relationships>', `${extra}</Relationships>`))

  const file = path.join(work, 'links.pptx')
  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer' }))
  return file
}

/** Pixels of a colour on a canvas inside the client rectangle of an element (the first matching `text`, if given). */
function colourInside(page, elementSelector, text, canvasSelector, rgb, tol = 40) {
  return page.evaluate(([es, txt, cs, want, t]) => {
    const el = [...document.querySelectorAll(es)].find((e) => txt == null || e.textContent.trim() === txt)
    const c = document.querySelector(cs)
    if (!el || !c) return -1
    const r = el.getBoundingClientRect()
    const cr = c.getBoundingClientRect()
    const k = c.width / cr.width
    const x0 = Math.max(0, Math.floor((r.left - cr.left) * k))
    const y0 = Math.max(0, Math.floor((r.top - cr.top) * k))
    const w = Math.max(1, Math.ceil(r.width * k))
    const h = Math.max(1, Math.ceil(r.height * k))
    const d = c.getContext('2d').getImageData(x0, y0, w, h).data
    let n = 0
    for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - want[0]) < t && Math.abs(d[i + 1] - want[1]) < t && Math.abs(d[i + 2] - want[2]) < t) n++
    return n
  }, [elementSelector, text, canvasSelector, rgb, tol])
}

/** Waits for a new tab opened by `action`; returns its URL, opener and referrer (stubbed, no network). */
async function newTab(page, action) {
  const context = page.context()
  const opened = context.waitForEvent('page', { timeout: 10000 })
  await action()
  const tab = await opened
  await tab.waitForLoadState('domcontentloaded').catch(() => undefined)
  const info = await tab.evaluate(() => ({ opener: window.opener !== null, referrer: document.referrer })).catch(() => ({ opener: null, referrer: null }))
  const url = tab.url()
  await tab.close()
  return { url, ...info }
}

export default async function links() {
  let file
  try {
    file = await linkDeck()
  } catch (err) {
    check('links: fixture built', false, String(err))
    return
  }

  try {
    const context = await browser.newContext({ viewport: { width: 1400, height: 900 } })
    // New tabs must not reach the network.
    await context.route('https://example.com/**', (route) => route.fulfill({ contentType: 'text/html', body: '<title>stub</title>ok' }))
    const page = await context.newPage()
    const problems = watch(page)
    await openDeck(page, file)
    await settle(page)
    await page.waitForSelector('[data-text-layer=slide] span')

    const anchors = await page.$$eval('[data-text-layer=slide] a', (as) => as.map((a) => ({
      href: a.getAttribute('href'), target: a.getAttribute('target'), rel: a.getAttribute('rel'), text: a.textContent.trim(),
    })))
    const https = anchors.find((a) => a.text === 'the example site')
    check('links: the https link is a link in the text layer', https?.href === HTTPS, JSON.stringify(anchors))
    check('links: the mailto link is a link in the text layer', anchors.some((a) => a.text === 'the team' && a.href === MAIL), JSON.stringify(anchors))
    check('links: links open in a new tab without opener or referrer',
      anchors.length > 0 && anchors.every((a) => a.target === '_blank' && /\bnoopener\b/.test(a.rel) && /\bnoreferrer\b/.test(a.rel)), JSON.stringify(anchors))
    check('links: only the http(s) and mailto links are clickable', anchors.length === 2, JSON.stringify(anchors))
    const words = await page.$$eval('[data-text-layer=slide] span', (ss) => ss.map((s) => s.textContent.trim()))
    const plain = ['scriptlink', 'datalink', 'filelink', 'caselink', 'slidelink', 'missinglink']
    check('links: other schemes and slide links stay selectable plain text', plain.every((w) => words.includes(w)), JSON.stringify(words))
    const unsafeAnchors = await page.$$eval('a[href]', (as) => as.map((a) => a.getAttribute('href')).filter((h) => /^\s*(javascript|data|file):/i.test(h)))
    check('links: no javascript:, data: or file: link anywhere on the page', unsafeAnchors.length === 0, JSON.stringify(unsafeAnchors))
    const linkWords = await page.$$eval('[data-text-layer=slide] a', (as) => as.find((a) => a.textContent.trim() === 'the example site')?.querySelectorAll('span').length ?? 0)
    check('links: the words of a link sit in one link', linkWords === 3, `${linkWords} word(s)`)

    // Styled with the theme hyperlink colour; plain text is not.
    const linkSel = '[data-text-layer=slide] a'
    const blueInLink = await colourInside(page, linkSel, 'the example site', 'main canvas', HLINK)
    check('links: link text is drawn in the theme hyperlink colour', blueInLink > 30, `${blueInLink} px`)
    const blueInUnsafe = await colourInside(page, '[data-text-layer=slide] span', 'scriptlink', 'main canvas', HLINK)
    check('links: a link that cannot be opened is still drawn as a link', blueInUnsafe > 30, `${blueInUnsafe} px`)
    const blueInPlain = await colourInside(page, '[data-text-layer=slide] span', 'Visit', 'main canvas', HLINK)
    check('links: plain text is not drawn in the hyperlink colour', blueInPlain === 0, `${blueInPlain} px`)
    // Underline: a row of hyperlink colour wider than any letter, just under the baseline.
    const underline = await page.evaluate(([sel, want]) => {
      const el = document.querySelector(sel)
      const c = document.querySelector('main canvas')
      if (!el || !c) return -1
      const r = el.getBoundingClientRect()
      const cr = c.getBoundingClientRect()
      const k = c.width / cr.width
      const x0 = Math.floor((r.left - cr.left) * k)
      const y0 = Math.floor((r.top - cr.top) * k)
      const w = Math.ceil(r.width * k)
      const h = Math.ceil(r.height * k * 1.3)
      const d = c.getContext('2d').getImageData(x0, y0, w, h).data
      let best = 0
      for (let y = 0; y < h; y++) {
        let n = 0
        for (let x = 0; x < w; x++) {
          const i = (y * w + x) * 4
          if (Math.abs(d[i] - want[0]) < 60 && Math.abs(d[i + 1] - want[1]) < 60 && Math.abs(d[i + 2] - want[2]) < 60) n++
        }
        best = Math.max(best, n / w)
      }
      return best
    }, [linkSel, HLINK])
    check('links: link text is underlined', underline > 0.8, `longest row covers ${(underline * 100).toFixed(0)}%`)

    // Clicking opens the URL in a new tab.
    const clicked = await newTab(page, () => page.click(linkSel))
    check('links: clicking the https link opens it in a new tab', clicked.url === new URL(HTTPS).href, clicked.url)
    check('links: the new tab has no opener and no referrer', clicked.opener === false && clicked.referrer === '', JSON.stringify(clicked))

    // Keyboard: Tab reaches the link, Enter opens it.
    await page.evaluate(() => (document.activeElement instanceof HTMLElement ? document.activeElement.blur() : undefined))
    let reached = false
    for (let i = 0; i < 80 && !reached; i++) {
      await page.keyboard.press('Tab')
      reached = await page.evaluate((h) => document.activeElement?.getAttribute('href') === h, HTTPS)
    }
    check('links: the link can be reached with Tab', reached)
    if (reached) {
      const ring = await page.evaluate(() => getComputedStyle(document.activeElement).outlineStyle)
      check('links: a focused link shows a focus ring', ring !== 'none', ring)
      const byKey = await newTab(page, () => page.keyboard.press('Enter'))
      check('links: Enter on a focused link opens it', byKey.url === new URL(HTTPS).href, byKey.url)
    }

    // Slideshow: a click on a link opens it and stays on the slide; elsewhere it still advances.
    await page.click('button:has-text("Present")')
    await page.waitForSelector(SHOW)
    await settle(page, SHOW)
    const showLinks = await page.$$eval('[data-text-layer=links] a', (as) => as.map((a) => ({ href: a.getAttribute('href'), tab: a.tabIndex })))
    check('links: the slideshow has the same links, out of the tab order', showLinks.length === 2 && showLinks.some((a) => a.href === HTTPS) && showLinks.every((a) => a.tab === -1), JSON.stringify(showLinks))
    const counter = () => page.locator('.fixed.inset-0.z-50 span', { hasText: / \/ 8/ }).first().innerText()
    const before = await counter()
    const inShow = await newTab(page, () => page.click('[data-text-layer=links] a'))
    await page.waitForTimeout(300)
    const after = await counter()
    check('links: clicking a link in the slideshow opens it', inShow.url === new URL(HTTPS).href, inShow.url)
    check('links: clicking a link in the slideshow does not change slide', before.startsWith('1 /') && after === before, `${before} -> ${after}`)
    await page.mouse.click(30, 450)
    await page.waitForFunction(() => [...document.querySelectorAll('.fixed.inset-0.z-50 span')].some((s) => s.textContent.startsWith('2 /')), null, { timeout: 5000 })
      .then(() => check('links: clicking elsewhere in the slideshow still advances', true))
      .catch(async () => check('links: clicking elsewhere in the slideshow still advances', false, await counter()))
    await page.keyboard.press('Escape')

    check('links: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await context.close()
  } catch (err) {
    check('links checks ran', false, String(err))
  }
}
