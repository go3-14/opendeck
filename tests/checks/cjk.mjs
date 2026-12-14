// Chinese and Japanese text wraps inside its box (issue #11).
// The renderer is imported from the source (served by the harness at /__renderer/) and
// draws hand-built slide models, so no fixture deck is needed. Nothing here depends on a
// CJK font being installed: the checks compare positions with the box, which holds just
// as well for fallback glyphs.
import { browser, check, origin, watch } from '../harness.mjs'

const JA = 'オープンデックは、PowerPoint と PDF のファイルを端末の中だけで表示する拡張機能です。サーバーへのアップロードは一切ありません。「安全」で、速く、軽い。'
const ZH = '这个扩展程序完全在你的设备上显示演示文稿和文档，不会上传任何文件。它速度快、体积小，而且不需要注册账号。'
const LATIN = 'The quick brown fox jumps over the lazy dog, again and again, until the line is full.'
// Closing punctuation in a run of its own (another colour), so the rule must work across runs.
const RUNS = ['日本語の文章です', '。', '次の文です', '、', 'そして最後の文です', '。']
// A Latin word longer than the box inside a Japanese paragraph: it has to be split.
const LONG = 'テスト Supercalifragilisticexpialidocious です。'

// Must match the renderer's rules (src/renderer/render-canvas.js).
const NO_START = '、。，．：；！？）」』】〕〉》,.:;!?)]}'
const NO_END = '（「『【〔〈《([{'

/** Lays out paragraphs in a box `w` points wide and returns the painted words in slide space. */
async function layout(page, runsList, w, { size = 20, pixels = false } = {}) {
  return page.evaluate(async ({ runsList, w, size, pixels }) => {
    const { renderSlide } = await import('/__renderer/render-canvas.js')
    const run = (text, color = '#000000') => ({ text, size, bold: false, italic: false, color, baseline: 0, underline: false, strike: false })
    const paragraphs = runsList.map((texts) => ({
      runs: texts.map((t, i) => run(t, i % 2 ? '#000001' : '#000000')),
      marL: 0, indent: 0, level: 0, bullet: null, endSize: size, align: 'l', spcBef: null, spcAft: null, lnSpc: null,
    }))
    const X = 20
    const slide = {
      width: 600, height: 1200, background: { type: 'solid', color: '#ffffff' },
      shapes: [{
        type: 'shape', id: 1, x: X, y: 20, w, h: 1100, rot: 0, geometry: 'rect', fill: { type: 'none' }, line: null,
        text: { paragraphs, bodyPr: { l: 0, t: 0, r: 0, b: 0, anchor: 't', autofit: null, wrap: true } },
      }],
    }
    const canvas = document.createElement('canvas')
    let boxes = []
    await renderSlide(slide, canvas, 1, 1, { onText: (b) => { boxes = b ?? [] } })
    const words = boxes.map((b) => {
      const [a, bb, c, d, e, f] = b.m
      return { str: b.str, sp: b.sp, line: b.line, x: e + a * b.x + c * b.y, y: f + bb * b.x + d * b.y, w: b.w }
    })
    // Rightmost column with ink, from the pixels (independent of the reported boxes).
    let ink = 0
    if (pixels) {
      const g = canvas.getContext('2d')
      const { data, width, height } = g.getImageData(0, 0, canvas.width, canvas.height)
      for (let y = 0; y < height; y++) for (let x = width - 1; x > ink; x--) {
        const k = (y * width + x) * 4
        if (data[k] < 128) { ink = x; break }
      }
    }
    return { words, left: X, right: X + w, ink }
  }, { runsList, w, size, pixels })
}

/** Groups words by line, each in painted order. */
function lines(words) {
  const by = new Map()
  for (const wd of words) by.set(wd.line, [...(by.get(wd.line) ?? []), wd])
  return [...by.values()]
}

const strip = (s) => s.replace(/\s+/g, '')
const joined = (words) => words.map((w) => w.str).join('')
const overflow = (r) => r.words.filter((w) => w.x + w.w > r.right + 0.5 || w.x < r.left - 0.5)

export default async function cjk() {
  try {
    const page = await browser.newPage({ viewport: { width: 800, height: 600 } })
    const problems = watch(page)
    await page.goto(`${origin}/__blank.html`)

    for (const [name, text] of [['Japanese', JA], ['Chinese', ZH]]) {
      const r = await layout(page, [[text]], 240, { pixels: true })
      const ls = lines(r.words)
      check(`cjk: a ${name} paragraph wraps onto several lines`, ls.length >= 3, `${ls.length} line(s)`)
      check(`cjk: every ${name} word is inside the text box`, overflow(r).length === 0, JSON.stringify(overflow(r).slice(0, 3)))
      check(`cjk: no ${name} ink right of the text box`, r.ink <= r.right + 1, `ink to x=${r.ink}, box ends at ${r.right}`)
      check(`cjk: the ${name} text is kept whole and in order`, strip(joined(r.words)) === strip(text), joined(r.words))
    }

    // Line-start and line-end rules, over many box widths so that punctuation lands at
    // a line edge in several of them, whatever the glyph widths of the installed fonts.
    const bad = []
    let wrapped = 0
    for (const texts of [[JA], [ZH], RUNS]) {
      for (let w = 60; w <= 420; w += 7) {
        const r = await layout(page, [texts], w)
        const ls = lines(r.words)
        if (ls.length > 1) wrapped++
        ls.forEach((l, i) => {
          if (i > 0 && NO_START.includes(l[0].str[0])) bad.push(`w=${w} starts "${l[0].str}"`)
          const last = l[l.length - 1].str
          if (i < ls.length - 1 && NO_END.includes(last[last.length - 1])) bad.push(`w=${w} ends "${last}"`)
        })
        if (strip(joined(r.words)) !== strip(texts.join(''))) bad.push(`w=${w} lost text: ${joined(r.words)}`)
        if (overflow(r).length) bad.push(`w=${w} overflows: ${overflow(r)[0].str}`)
      }
    }
    check('cjk: lines wrapped in the width sweep', wrapped > 60, `${wrapped}`)
    check('cjk: no line starts with closing or ends with opening punctuation', bad.length === 0, bad.slice(0, 5).join(' | '))

    const long = await layout(page, [[LONG]], 100)
    check('cjk: a word wider than the box is split instead of overflowing', overflow(long).length === 0 && lines(long.words).length >= 3,
      JSON.stringify(long.words.map((w) => w.str)))
    check('cjk: the split word keeps all its letters', strip(joined(long.words)) === strip(LONG), joined(long.words))

    const narrow = await layout(page, [[ZH]], 30)
    const hanging = overflow(narrow).filter((w) => !NO_START.includes(w.str[w.str.length - 1]))
    check('cjk: a box narrower than two characters still keeps the text inside', hanging.length === 0, JSON.stringify(hanging.slice(0, 3)))

    // Selectable-text boxes: words of one line share a baseline and do not overlap;
    // lines go down the box in order.
    const r = await layout(page, [[JA], [ZH]], 240)
    const ls = lines(r.words)
    const sameBaseline = ls.every((l) => l.every((w) => Math.abs(w.y - l[0].y) < 0.01))
    const inOrder = ls.every((l) => l.every((w, i) => i === 0 || w.x >= l[i - 1].x + l[i - 1].w - 0.5))
    const downwards = ls.every((l, i) => i === 0 || l[0].y > ls[i - 1][0].y)
    check('cjk: text-layer boxes share a baseline per line, without overlap, top to bottom', sameBaseline && inOrder && downwards,
      JSON.stringify({ sameBaseline, inOrder, downwards }))
    const contiguous = ls.every((l) => l.every((w, i) => i === 0 || l[i - 1].sp || Math.abs(w.x - (l[i - 1].x + l[i - 1].w)) < 0.5))
    check('cjk: text-layer boxes without a space between them touch', contiguous)

    // Latin paragraphs keep the old rules: breaks only at spaces, words never split.
    const latin = await layout(page, [[LATIN]], 150)
    check('cjk: Latin text still breaks only at spaces', JSON.stringify(latin.words.map((w) => w.str)) === JSON.stringify(LATIN.split(' ')) && lines(latin.words).length >= 3,
      JSON.stringify(latin.words.map((w) => w.str)))

    check('cjk: no console errors', problems.length === 0, problems.join(' | '))
    await page.close()
  } catch (err) {
    check('cjk checks ran', false, String(err))
  }
}
