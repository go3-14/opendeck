// Optional: your own decks, given as arguments to `npm test -- path/to/decks`.
// Every deck must open and draw every slide (the first 40 are checked).
import fs from 'node:fs'
import path from 'node:path'
import { browser, check, openDeck, settle, watch } from '../harness.mjs'

export default async function decks() {
  const inputs = process.argv.slice(2).filter((a) => !a.startsWith('--'))
  const files = inputs.flatMap((p) => {
    if (!fs.existsSync(p)) return []
    if (fs.statSync(p).isFile()) return [p]
    return fs.readdirSync(p).filter((f) => /\.(pptx|ppsx|pptm|potx)$/i.test(f)).map((f) => path.join(p, f))
  })
  for (const deck of files) {
    const page = await browser.newPage({ viewport: { width: 1400, height: 900 } })
    const problems = watch(page)
    try {
      await openDeck(page, deck)
      const alert = await page.locator('[role=alert]').count()
      const slides = await page.locator('aside button[aria-label^="Slide"]').count()
      const plain = [] // slides drawn in one flat colour
      for (let n = 1; n <= Math.min(slides, 40); n++) {
        await page.click(`[aria-label="Slide ${n}"]`)
        await settle(page)
        const inked = await page.evaluate(() => {
          const c = document.querySelector('main canvas')
          const d = c.getContext('2d').getImageData(0, 0, c.width, c.height).data
          let first = null
          for (let i = 0; i < d.length; i += 4 * 97) {
            const p = `${d[i]},${d[i + 1]},${d[i + 2]}`
            if (first === null) first = p
            else if (p !== first) return true
          }
          return false
        })
        if (!inked) plain.push(n)
      }
      const ok = !alert && slides > 0 && plain.length === 0 && !problems.some((p) => p.startsWith('pageerror'))
      const detail = [plain.length ? `plain slides: ${plain.join(', ')}` : '', ...problems.slice(0, 2)].filter(Boolean).join(' | ')
      check(`${path.basename(deck)}: ${slides} slides, ${plain.length} plain, ${problems.length} console messages`, ok, detail)
    } catch (err) {
      check(`${path.basename(deck)}`, false, err.message)
    }
    await page.close()
  }
}
