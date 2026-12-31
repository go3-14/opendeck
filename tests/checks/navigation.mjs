// Navigation in the normal view: typing a slide number in the header counter (click or
// Ctrl+G), PageUp/PageDown/Space, and the More menu's "Report a problem" link.
import fs from 'node:fs'
import path from 'node:path'
import { check, menuItem, openFixture, openMenu, root, settle, showSlide } from '../harness.mjs'

const counter = async (page) => (await page.locator('header').innerText()).match(/(\d+) \/ (\d+)/)?.[0]
const FIELD = 'header input[aria-label^="Slide number"]'
const blur = (page) => page.evaluate(() => document.activeElement instanceof HTMLElement && document.activeElement.blur())

/** Presses a key, waits for React, and returns the counter. */
async function press(page, key) {
  await page.keyboard.press(key)
  await page.waitForTimeout(120)
  return counter(page)
}

export default async function navigation() {
  await slideNumber()
  await pageKeys()
  await zoomedPaging()
  await reportProblem()
}

async function slideNumber() {
  try {
    const { page, problems } = await openFixture()
    const button = page.locator('header button[aria-label^="Go to slide"]')
    check('slide number: the counter is a button with an accessible name', (await button.count()) === 1 && (await button.innerText()).trim() === '1 / 8')

    // Click, type 3, Enter
    await button.click()
    await page.waitForSelector(FIELD)
    const focused = await page.evaluate((sel) => document.activeElement === document.querySelector(sel), FIELD)
    check('slide number: clicking the counter shows a focused number field', focused)
    await page.keyboard.press('Control+a')
    await page.keyboard.type('3')
    await page.keyboard.press('Enter')
    await page.waitForSelector(FIELD, { state: 'detached' })
    await settle(page)
    check('slide number: typing 3 and Enter shows slide 3', (await counter(page)) === '3 / 8', String(await counter(page)))
    check('slide number: slide 3 is the current thumbnail', (await page.getAttribute('[aria-label="Slide 3"]', 'aria-current')) === 'true')
    check('slide number: focus returns to the counter', await page.evaluate(() => document.activeElement?.getAttribute('aria-label')?.startsWith('Go to slide') ?? false))

    // Keyboard only: Enter on the focused counter opens the field.
    await page.keyboard.press('Enter')
    await page.waitForSelector(FIELD)
    await page.keyboard.type('6')
    await page.keyboard.press('Enter')
    await page.waitForTimeout(150)
    check('slide number: keyboard only (Enter on the counter, type, Enter)', (await counter(page)) === '6 / 8', String(await counter(page)))

    // Ctrl+G opens it from anywhere in the normal view, Escape cancels.
    await blur(page)
    await page.keyboard.press('Control+g')
    const opened = await page.waitForSelector(FIELD, { timeout: 3000 }).then(() => true, () => false)
    check('slide number: Ctrl+G opens the number field', opened)
    await page.keyboard.type('2')
    await page.keyboard.press('Escape')
    await page.waitForTimeout(150)
    check('slide number: Escape cancels', (await page.locator(FIELD).count()) === 0 && (await counter(page)) === '6 / 8', String(await counter(page)))

    // Out of range is clamped.
    await page.keyboard.press('Control+g')
    await page.waitForSelector(FIELD)
    await page.keyboard.type('99')
    await page.keyboard.press('Enter')
    await page.waitForTimeout(150)
    check('slide number: 99 goes to the last slide', (await counter(page)) === '8 / 8', String(await counter(page)))
    await page.keyboard.press('Control+g')
    await page.waitForSelector(FIELD)
    await page.keyboard.type('0')
    await page.keyboard.press('Enter')
    await page.waitForTimeout(150)
    check('slide number: 0 goes to the first slide', (await counter(page)) === '1 / 8', String(await counter(page)))

    check('slide number: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('slide number checks ran', false, String(err))
  }
}

async function pageKeys() {
  try {
    const { page, problems } = await openFixture()
    // Each key starts from its own slide, so a key that does nothing cannot pass by accident.
    for (const [name, key, from, to] of [
      ['PageDown goes to the next slide', 'PageDown', 3, 4],
      ['Space goes to the next slide', ' ', 4, 5],
      ['PageUp goes to the previous slide', 'PageUp', 5, 4],
      ['Shift+Space goes to the previous slide', 'Shift+ ', 4, 3],
    ]) {
      await showSlide(page, from)
      await blur(page)
      const got = await press(page, key)
      check(name, got === `${to} / 8`, `from ${from}: ${got}`)
    }

    // Space on a focused button presses that button instead.
    await page.focus('header button:has-text("Slides")')
    await page.keyboard.press(' ')
    await page.waitForTimeout(150)
    const listGone = (await page.locator('[aria-label="Slide 1"]').count()) === 0
    check('Space on a focused button presses it, without changing slides', listGone && (await counter(page)) === '3 / 8', `list hidden: ${listGone}, ${await counter(page)}`)
    await page.keyboard.press(' ')
    await page.waitForSelector('[aria-label="Slide 1"]')

    // Not while typing in the search box.
    await page.keyboard.press('Control+f')
    await page.focus('[role=search] input')
    await page.keyboard.press('PageDown')
    await page.keyboard.press(' ')
    await page.keyboard.press('Shift+ ')
    await page.waitForTimeout(150)
    const typed = await page.inputValue('[role=search] input')
    check('search box: PageDown and Space do not change slides', (await counter(page)) === '3 / 8' && typed === '  ', `${await counter(page)}, typed ${JSON.stringify(typed)}`)
    await page.keyboard.press('Escape')

    // Not in a dialog.
    await openMenu(page)
    await menuItem(page, 'Settings').click()
    await page.waitForSelector('[role=dialog]')
    await page.waitForTimeout(200)
    await page.keyboard.press('PageDown')
    await page.waitForTimeout(150)
    check('dialog: PageDown does not change slides', (await counter(page)) === '3 / 8', String(await counter(page)))
    await page.keyboard.press('Escape')
    await page.waitForSelector('[role=dialog]', { state: 'detached' })

    check('page keys: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('page keys checks ran', false, String(err))
  }
}

// A zoomed slide taller than the window scrolls a page at a time before changing slides.
async function zoomedPaging() {
  try {
    const { page, problems } = await openFixture()
    await showSlide(page, 4)
    await blur(page)
    for (let i = 0; i < 8; i++) await page.keyboard.press('+')
    await page.waitForTimeout(200)
    const scroll = () => page.evaluate(() => { const m = document.querySelector('main'); return { top: m.scrollTop, max: m.scrollHeight - m.clientHeight } })
    let s = await scroll()
    check('zoomed: the slide is taller than the window', s.max > 100, JSON.stringify(s))
    await page.evaluate(() => { document.querySelector('main').scrollTop = 0 })

    await page.keyboard.press('PageDown')
    await page.waitForTimeout(150)
    s = await scroll()
    check('zoomed: PageDown scrolls the slide first', (await counter(page)) === '4 / 8' && s.top > 0, `${await counter(page)} ${JSON.stringify(s)}`)
    for (let i = 0; i < 20 && s.top < s.max - 1; i++) {
      await page.keyboard.press('PageDown')
      await page.waitForTimeout(60)
      s = await scroll()
    }
    check('zoomed: PageDown reaches the bottom without skipping a slide', (await counter(page)) === '4 / 8', String(await counter(page)))
    await page.keyboard.press('PageDown')
    await page.waitForTimeout(200)
    s = await scroll()
    check('zoomed: PageDown at the bottom goes to the next slide, shown from the top', (await counter(page)) === '5 / 8' && s.top === 0, `${await counter(page)} ${JSON.stringify(s)}`)
    await page.keyboard.press('PageUp')
    await page.waitForTimeout(200)
    s = await scroll()
    check('zoomed: PageUp at the top goes back, shown from the bottom', (await counter(page)) === '4 / 8' && s.top >= s.max - 1, `${await counter(page)} ${JSON.stringify(s)}`)
    await page.keyboard.press('PageUp')
    await page.waitForTimeout(150)
    const s2 = await scroll()
    check('zoomed: PageUp scrolls up within the slide', (await counter(page)) === '4 / 8' && s2.top < s.top, `${await counter(page)} ${JSON.stringify(s2)}`)

    check('zoomed paging: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('zoomed paging checks ran', false, String(err))
  }
}

async function reportProblem() {
  try {
    const { page, problems } = await openFixture()
    const { version } = JSON.parse(fs.readFileSync(path.join(root, 'public', 'manifest.json'), 'utf8'))
    const form = fs.readFileSync(path.join(root, '.github', 'ISSUE_TEMPLATE', 'bug.yml'), 'utf8')
    check('report: bug.yml has an input with id: version', /- type: input\s+id: version\b/.test(form))

    // Count every request to GitHub; answer them locally so nothing leaves the machine.
    const github = []
    await page.context().route(/^https:\/\/github\.com\//, (route) => {
      github.push(route.request().url())
      return route.fulfill({ status: 200, contentType: 'text/html', body: '<title>stub</title>' })
    })
    await openMenu(page)
    const item = menuItem(page, 'Report a problem')
    check('report: the More menu has "Report a problem"', (await item.count()) === 1)
    check('report: nothing is sent before it is clicked', github.length === 0, github.join(' '))

    await item.click()
    const open = page.getByRole('dialog').getByRole('button', { name: 'Open the form on GitHub' })
    await open.waitFor({ timeout: 5000 })
    check('report: nothing is sent while the dialog is open', github.length === 0, github.join(' '))
    const details = await page.getByRole('textbox', { name: 'Details for the report' }).inputValue()
    const [popup] = await Promise.all([page.waitForEvent('popup', { timeout: 5000 }), open.click()])
    await popup.waitForLoadState('domcontentloaded').catch(() => undefined)
    const url = new URL(popup.url())
    check('report: opens the bug form with the version filled in', `${url.origin}${url.pathname}` === 'https://github.com/go3-14/opendeck/issues/new' && url.searchParams.get('template') === 'bug.yml' && url.searchParams.get('version') === version, popup.url())
    check('report: the URL holds only the template, version and the text shown', [...url.searchParams.keys()].join(',') === 'template,version,details' && !url.hash && url.searchParams.get('details') === details && !/rich/i.test(details), url.href)
    check('report: opens in a new tab, without access back to the viewer', await popup.evaluate(() => window.opener === null))
    check('report: only the form is requested', github.length === 1 && github[0] === popup.url(), github.join(' '))
    await popup.close()

    check('report: no console errors', problems.length === 0, problems.slice(0, 3).join(' | '))
    await page.close()
  } catch (err) {
    check('report checks ran', false, String(err))
  }
}
