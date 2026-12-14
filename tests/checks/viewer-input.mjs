// Viewer input: the wheel at the edge of a zoomed slide, one trackpad swipe with its
// momentum, the password dialog of a protected PDF, and closing an error message.
import crypto from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import { base, browser, check, fixture, openFixture, showSlide, watch, work } from '../harness.mjs'

const PASSWORD = 'opendeck-secret'
const counter = async (page) => (await page.locator('header').innerText()).match(/(\d+) \/ (\d+)/)?.[0]

export default async function viewerInput() {
  await zoomedEdge()
  await momentum()
  await passwordDialog()
  await dismissError()
}

// Scrolling past the bottom of a zoomed slide opens the next one at its top, and past
// the top of one opens the previous one at its bottom.
async function zoomedEdge() {
  try {
    const { page, problems } = await openFixture()
    await showSlide(page, 3)
    for (let i = 0; i < 6; i++) await page.keyboard.press('+') // 300% at most: taller than the window
    await page.waitForFunction(() => {
      const m = document.querySelector('main')
      return m.scrollHeight > m.clientHeight + 200
    })
    await page.evaluate(() => { const m = document.querySelector('main'); m.scrollTop = m.scrollHeight })
    await page.waitForTimeout(400)
    await page.mouse.move(700, 500)
    await page.mouse.wheel(0, 120)
    await page.waitForFunction(() => /4 \/ 8/.test(document.querySelector('header').innerText), null, { timeout: 3000 }).catch(() => undefined)
    await page.waitForTimeout(300)
    const down = await page.evaluate(() => document.querySelector('main').scrollTop)
    check('wheel past the bottom of a zoomed slide: the next slide', (await counter(page)) === '4 / 8', String(await counter(page)))
    check('wheel past the bottom of a zoomed slide: the next slide opens at its top', down === 0, `scrollTop ${down}`)

    await page.evaluate(() => { document.querySelector('main').scrollTop = 0 })
    await page.waitForTimeout(400)
    await page.mouse.wheel(0, -120)
    await page.waitForFunction(() => /3 \/ 8/.test(document.querySelector('header').innerText), null, { timeout: 3000 }).catch(() => undefined)
    await page.waitForTimeout(300)
    const up = await page.evaluate(() => {
      const m = document.querySelector('main')
      return m.scrollHeight - m.clientHeight - m.scrollTop
    })
    check('wheel past the top of a zoomed slide: the previous slide', (await counter(page)) === '3 / 8', String(await counter(page)))
    check('wheel past the top of a zoomed slide: the previous slide opens at its bottom', up <= 1, `${up}px above the bottom`)
    check('zoomed wheel: no console errors', problems.length === 0, problems.join(' | '))
    await page.close()
  } catch (err) {
    check('zoomed wheel checks ran', false, String(err))
  }
}

/** Sends a trackpad swipe to the slide area: wheel events every 16 ms whose deltas fade out. */
const swipe = (page, sign = 1) => page.evaluate((s) => new Promise((resolve) => {
  const main = document.querySelector('main')
  const box = main.getBoundingClientRect()
  let delta = 70
  const tick = () => {
    if (delta < 1) return resolve()
    main.dispatchEvent(new WheelEvent('wheel', {
      deltaY: s * delta, bubbles: true, cancelable: true,
      clientX: box.left + box.width / 2, clientY: box.top + box.height / 2,
    }))
    delta *= 0.95 // about 1.4 s of momentum, the way macOS sends it
    setTimeout(tick, 16)
  }
  tick()
}), sign)

// One long trackpad swipe, momentum included, moves one slide; a second swipe after
// a pause moves one more.
async function momentum() {
  try {
    const { page, problems } = await openFixture()
    await showSlide(page, 2)
    await swipe(page)
    await page.waitForTimeout(300)
    check('one long trackpad swipe moves one slide', (await counter(page)) === '3 / 8', String(await counter(page)))
    await swipe(page)
    await page.waitForTimeout(300)
    check('a second swipe after a pause moves one more slide', (await counter(page)) === '4 / 8', String(await counter(page)))
    await swipe(page, -1)
    await page.waitForTimeout(300)
    check('a swipe back moves one slide back', (await counter(page)) === '3 / 8', String(await counter(page)))
    check('trackpad swipes: no console errors', problems.length === 0, problems.join(' | '))
    await page.close()
  } catch (err) {
    check('trackpad momentum checks ran', false, String(err))
  }
}

// ---- A PDF protected with a user password (standard security handler, RC4, revision 2) ----

const PAD = Buffer.from('28bf4e5e4e758a4164004e56fffa01082e2e00b6d0683e802f0ca9fe6453697a', 'hex')
const md5 = (...parts) => crypto.createHash('md5').update(Buffer.concat(parts)).digest()
const padded = (pw) => Buffer.concat([Buffer.from(pw, 'latin1'), PAD]).subarray(0, 32)
function rc4(key, data) {
  const s = Array.from({ length: 256 }, (_, i) => i)
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + s[i] + key[i % key.length]) & 255;
    [s[i], s[j]] = [s[j], s[i]]
  }
  const out = Buffer.alloc(data.length)
  for (let n = 0, i = 0, j = 0; n < data.length; n++) {
    i = (i + 1) & 255
    j = (j + s[i]) & 255;
    [s[i], s[j]] = [s[j], s[i]]
    out[n] = data[n] ^ s[(s[i] + s[j]) & 255]
  }
  return out
}

/** Writes a one-page PDF that opens only with `user`; returns its path. */
function writeProtectedPdf(file, user, owner) {
  const id = crypto.randomBytes(16)
  const P = -4
  const O = rc4(md5(padded(owner)).subarray(0, 5), padded(user))
  const pBytes = Buffer.alloc(4)
  pBytes.writeInt32LE(P)
  const key = md5(padded(user), O, pBytes, id).subarray(0, 5)
  const U = rc4(key, PAD)
  const objectKey = (num) => md5(key, Buffer.from([num & 255, (num >> 8) & 255, (num >> 16) & 255, 0, 0])).subarray(0, 10)

  const content = Buffer.from('BT /F1 36 Tf 72 700 Td (Protected page) Tj ET', 'latin1')
  const objects = [
    Buffer.from('<< /Type /Catalog /Pages 2 0 R >>'),
    Buffer.from('<< /Type /Pages /Kids [3 0 R] /Count 1 >>'),
    Buffer.from('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>'),
    null, // the content stream, encrypted below
    Buffer.from('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'),
    Buffer.from(`<< /Filter /Standard /V 1 /R 2 /O <${O.toString('hex')}> /U <${U.toString('hex')}> /P ${P} >>`),
  ]
  const sealed = rc4(objectKey(4), content)
  objects[3] = Buffer.concat([Buffer.from(`<< /Length ${sealed.length} >>\nstream\n`), sealed, Buffer.from('\nendstream')])

  const chunks = [Buffer.from('%PDF-1.4\n')]
  let length = chunks[0].length
  const offsets = []
  objects.forEach((body, i) => {
    offsets.push(length)
    const obj = Buffer.concat([Buffer.from(`${i + 1} 0 obj\n`), body, Buffer.from('\nendobj\n')])
    chunks.push(obj)
    length += obj.length
  })
  let tail = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  for (const o of offsets) tail += `${String(o).padStart(10, '0')} 00000 n \n`
  tail += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R /Encrypt 6 0 R /ID [<${id.toString('hex')}> <${id.toString('hex')}>] >>\nstartxref\n${length}\n%%EOF\n`
  chunks.push(Buffer.from(tail, 'latin1'))
  fs.writeFileSync(file, Buffer.concat(chunks))
  return file
}

// A protected PDF asks for its password in a dialog whose field masks what is typed
// (not window.prompt, which shows it as plain text); a wrong password asks again.
async function passwordDialog() {
  const file = writeProtectedPdf(path.join(work, 'protected.pdf'), PASSWORD, 'owner-secret')
  try {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    const problems = watch(page)
    const prompts = []
    page.on('dialog', (d) => { prompts.push(d.type()); void d.dismiss() })
    await page.goto(base)
    await page.setInputFiles('input[type=file]', file)
    const field = page.locator('[role=dialog] input')
    const asked = await field.waitFor({ timeout: 15000 }).then(() => true, () => false)
    check('protected PDF: asks for the password in a dialog', asked, prompts.length ? `browser prompt instead: ${prompts.join(', ')}` : '')
    if (asked) {
      check('protected PDF: the password field masks what is typed', (await field.getAttribute('type')) === 'password', String(await field.getAttribute('type')))
      check('protected PDF: the password field has the focus', await field.evaluate((el) => el === document.activeElement))
      await page.keyboard.type('wrong-guess')
      await page.keyboard.press('Enter')
      const again = await page.waitForFunction(() => /not correct/i.test(document.querySelector('[role=dialog]')?.textContent ?? ''), null, { timeout: 10000 }).then(() => true, () => false)
      check('protected PDF: a wrong password asks again', again)
      check('protected PDF: the field is empty again after a wrong password', (await field.inputValue().catch(() => '?')) === '')
      await field.fill(PASSWORD)
      await page.keyboard.press('Enter')
      const opened = await page.waitForSelector('[aria-label="Slide 1"]', { timeout: 15000 }).then(() => true, () => false)
      check('protected PDF: opens with the right password', opened)
      check('protected PDF: the dialog closes', (await page.locator('[role=dialog]').count()) === 0)

      // Cancelling returns to the start screen without an error.
      await page.goto(base)
      await page.setInputFiles('input[type=file]', file)
      await field.waitFor({ timeout: 15000 })
      await page.keyboard.press('Escape')
      await page.waitForSelector('[role=dialog]', { state: 'detached', timeout: 5000 }).catch(() => undefined)
      await page.waitForTimeout(300)
      const start = await page.locator('h1', { hasText: 'Open a presentation' }).count()
      check('protected PDF: cancel returns to the start screen without an error', start === 1 && (await page.locator('[role=alert]').count()) === 0)

      // A deck opened while a PDF asks for its password dismisses the dialog and opens.
      await page.goto(base)
      await page.setInputFiles('input[type=file]', file)
      await field.waitFor({ timeout: 15000 })
      await page.setInputFiles('input[type=file]', fixture)
      const deck = await page.waitForSelector('[aria-label="Slide 8"]', { timeout: 30000 }).then(() => true, () => false)
      await page.waitForSelector('[role=dialog]', { state: 'detached', timeout: 5000 }).catch(() => undefined)
      check('protected PDF: a deck opened while asking replaces the dialog', deck && (await page.locator('[role=dialog]').count()) === 0)
    }
    check('protected PDF: no browser prompt', prompts.length === 0, prompts.join(', '))
    check('protected PDF: no console errors', problems.length === 0, problems.join(' | '))
    await page.close()
  } catch (err) {
    check('password dialog checks ran', false, String(err))
  }
  await secondProtectedPdf(file)
}

// Another protected PDF opened while the first asks: its own dialog shows and stays
// when the first open fails after it (held back here so it fails last), and it opens.
async function secondProtectedPdf(file) {
  try {
    const second = path.join(work, 'protected-2.pdf')
    fs.copyFileSync(file, second)
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await page.addInitScript(() => {
      // A cancelled open fails when its worker reports a DocException; hold that back.
      const listen = Worker.prototype.addEventListener
      Worker.prototype.addEventListener = function (type, handler, ...rest) {
        if (type !== 'message' || typeof handler !== 'function') return listen.call(this, type, handler, ...rest)
        return listen.call(this, type, (e) => {
          if (e.data && e.data.action === 'DocException') setTimeout(() => handler.call(this, e), 2500)
          else handler.call(this, e)
        }, ...rest)
      }
    })
    await page.goto(base)
    const field = page.locator('[role=dialog] input')
    await page.setInputFiles('input[type=file]', file)
    await field.waitFor({ timeout: 15000 })
    await page.setInputFiles('input[type=file]', second)
    await page.waitForTimeout(4000) // the first open ends meanwhile
    const asked = await field.waitFor({ timeout: 3000 }).then(() => true, () => false)
    check('protected PDF: a second protected PDF opened while asking keeps its dialog', asked)
    if (asked) {
      await field.fill(PASSWORD)
      await page.keyboard.press('Enter')
      const opened = await page.waitForSelector('[aria-label="Slide 1"]', { timeout: 15000 }).then(() => true, () => false)
      check('protected PDF: the second protected PDF opens', opened)
    }
    await page.close()
  } catch (err) {
    check('second protected PDF checks ran', false, String(err))
  }
}

// An error message has a close button, on the start screen and over an open document.
async function dismissError() {
  const bad = path.join(work, 'not-a-deck.pptx')
  fs.writeFileSync(bad, 'this is not a zip file')
  const closeError = async (page, where) => {
    const alert = page.locator('[role=alert]')
    const shown = await alert.waitFor({ timeout: 15000 }).then(() => true, () => false)
    const button = alert.getByRole('button', { name: /close|dismiss/i })
    const hasButton = shown && (await button.count()) === 1
    check(`${where}: the error message has a close button`, hasButton)
    if (!hasButton) return
    await button.click()
    check(`${where}: the close button hides the error`, (await alert.count()) === 0)
  }
  try {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    await page.goto(base)
    await page.setInputFiles('input[type=file]', bad)
    await closeError(page, 'start screen')
    await page.close()

    const { page: open } = await openFixture()
    await open.setInputFiles('input[type=file]', bad)
    await closeError(open, 'open document')
    check('open document: still shown after the error is closed', (await counter(open)) === '1 / 8', String(await counter(open)))
    await open.close()
  } catch (err) {
    check('error dismissal checks ran', false, String(err))
  }
}
