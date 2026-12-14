import { useEffect, useMemo, useRef, useState, type CSSProperties, type ReactNode } from 'react'
import type { Highlight } from '@/hooks/useSearch'
import type { Slide } from '@/lib/pptx'
import type { TextBox } from '@/lib/textBoxes'
import { isPdfPage, renderPdfTextLayer } from '@/lib/pdf'

/** More words than this and the layer is skipped, to keep very dense slides responsive. */
const MAX_WORDS = 3000

interface Line {
  id: number
  words: TextBox[]
  top: number
  left: number
}

/** Groups words into lines, sorted top to bottom and then left to right (reading order). */
function toLines(boxes: TextBox[]): Line[] {
  const byLine = new Map<number, Line>()
  for (const b of boxes) {
    const [a, bb, c, d, e, f] = b.m
    const px = e + a * b.x + c * b.y
    const py = f + bb * b.x + d * b.y
    let line = byLine.get(b.line)
    if (!line) {
      line = { id: b.line, words: [], top: py, left: px }
      byLine.set(b.line, line)
    }
    line.words.push(b)
  }
  return [...byLine.values()].sort((p, q) => Math.round(p.top / 4) - Math.round(q.top / 4) || p.left - q.left)
}

/** A matched stretch of a word's text, from `s` to `e`; `current` marks the current match. */
interface Range {
  s: number
  e: number
  current: boolean
}

/** Lower-cases text without changing its length, so offsets in it are offsets in the original. */
const lower = (text: string) =>
  Array.from(text, (ch) => {
    const l = ch.toLowerCase()
    return l.length === ch.length ? l : ch
  }).join('')

/**
 * Finds the query in text made of pieces (words, or pdf.js text runs) and returns, for each
 * piece, the stretches of it to mark, and the number of matches. Matches are found the way
 * search finds them (case-insensitive, left to right, not overlapping). Match `current` is
 * the current one; a negative `current` counts from the end (-1 is the last match).
 */
function findRanges(pieces: string[], query: string, current: number | null): { ranges: Range[][]; count: number } {
  const q = lower(query.trim())
  const out: Range[][] = pieces.map(() => [])
  if (!q) return { ranges: out, count: 0 }
  const starts: number[] = []
  let text = ''
  for (const p of pieces) {
    starts.push(text.length)
    text += p
  }
  const hay = lower(text)
  const found: number[] = []
  for (let at = hay.indexOf(q); at >= 0; at = hay.indexOf(q, at + q.length)) found.push(at)
  const cur = current === null ? -1 : current < 0 ? found.length + current : current
  let piece = 0
  for (const [n, at] of found.entries()) {
    const end = at + q.length
    while (piece + 1 < pieces.length && starts[piece + 1] <= at) piece++
    for (let i = piece; i < pieces.length && starts[i] < end; i++) {
      const s = Math.max(0, at - starts[i])
      const e = Math.min(pieces[i].length, end - starts[i])
      if (e > s) out[i].push({ s, e, current: n === cur })
    }
  }
  return { ranges: out, count: found.length }
}

/** Text split into plain stretches and marked ones (as React nodes or DOM nodes). */
function split<T>(text: string, ranges: Range[], plain: (t: string) => T, mark: (t: string, current: boolean) => T): T[] {
  const out: T[] = []
  let at = 0
  for (const r of ranges) {
    if (r.s > at) out.push(plain(text.slice(at, r.s)))
    out.push(mark(text.slice(r.s, r.e), r.current))
    at = r.e
  }
  if (at < text.length) out.push(plain(text.slice(at)))
  return out
}

const markNode = (t: string, current: boolean, key: number) => (
  <mark key={key} data-current={current || undefined}>{t}</mark>
)

/** A word's text, with its matches marked. */
function wordText(b: TextBox, ranges: Range[] | undefined): ReactNode {
  const text = b.sp ? `${b.str} ` : b.str
  if (!ranges?.length) return text
  let k = 0
  return split<ReactNode>(text, ranges, (t) => t, (t, current) => markNode(t, current, k++))
}

/** Scrolls the slide's scroll area (the nearest ancestor that scrolls) so the mark is in view. */
function reveal(mark: Element | null | undefined) {
  let area = mark?.parentElement
  while (area && !/auto|scroll/.test(getComputedStyle(area).overflow)) area = area.parentElement
  if (!mark || !area) return
  const r = mark.getBoundingClientRect()
  const v = area.getBoundingClientRect()
  const pad = 24
  if (r.top < v.top) area.scrollTop += r.top - v.top - pad
  else if (r.bottom > v.bottom) area.scrollTop += r.bottom - v.bottom + pad
  if (r.left < v.left) area.scrollLeft += r.left - v.left - pad
  else if (r.right > v.right) area.scrollLeft += r.right - v.right + pad
}

/**
 * Marks the query in a pdf.js text layer: the text runs are read in order (a line break
 * after each line), matched as one text, and the matched stretches wrapped in <mark>.
 * Earlier marks are removed first. Returns the number of matches and the current match's
 * mark, if any.
 */
function markPdfLayer(container: HTMLElement, highlight: Highlight | null): { count: number; current: Element | null } {
  for (const old of container.querySelectorAll('mark')) {
    const parent = old.parentNode!
    old.replaceWith(...old.childNodes)
    parent.normalize()
  }
  if (!highlight) return { count: 0, current: null }
  const nodes = [...container.querySelectorAll('span:not(.markedContent), br')]
  const texts = nodes.map((n) => (n.tagName === 'BR' ? '\n' : n.textContent ?? ''))
  const { ranges, count } = findRanges(texts, highlight.query, highlight.current)
  let current: Element | null = null
  nodes.forEach((n, i) => {
    if (!ranges[i].length || n.tagName === 'BR') return
    n.replaceChildren(...split<Node>(texts[i], ranges[i], (t) => document.createTextNode(t), (t, cur) => {
      const m = document.createElement('mark')
      m.textContent = t
      if (cur) {
        m.dataset.current = 'true'
        current ??= m
      }
      return m
    }))
  })
  return { count, current }
}

/** Places one word where it was painted: the baseline start, moved up by about the ascent. */
function wordStyle(b: TextBox): CSSProperties {
  const [a, bb, c, d, e, f] = b.m
  const y = b.y - b.size * 0.8
  return {
    font: b.font,
    lineHeight: `${b.size}px`,
    // Clip to the painted width so the trailing space does not overlap the next word's highlight.
    width: `${b.w}px`,
    overflow: 'hidden',
    transform: `matrix(${a},${bb},${c},${d},${e + a * b.x + c * y},${f + bb * b.x + d * y})`,
  }
}

/** Consecutive words of a line that link to the same URL. */
interface LinkGroup {
  href: string
  words: TextBox[]
}

/** Splits a line into plain words and link groups, in order. */
function segments(words: TextBox[]): (TextBox | LinkGroup)[] {
  const out: (TextBox | LinkGroup)[] = []
  for (const b of words) {
    const last = out[out.length - 1]
    if (!b.link) out.push(b)
    else if (last && 'href' in last && last.href === b.link) last.words.push(b)
    else out.push({ href: b.link, words: [b] })
  }
  return out
}

/**
 * A link covers its words (all painted with the same transform, being on one line), so it
 * has one focus ring and one click target. The words inside are placed relative to it.
 */
function LinkWords({ group, focusable, marks }: { group: LinkGroup; focusable: boolean; marks: Map<TextBox, Range[]> }) {
  const { words } = group
  const [a, bb, c, d, e, f] = words[0].m
  const x0 = words[0].x
  const x1 = Math.max(...words.map((b) => b.x + b.w))
  const top = Math.min(...words.map((b) => b.y - b.size * 0.8))
  const bottom = Math.max(...words.map((b) => b.y + b.size * 0.2))
  return (
    <a
      href={group.href}
      target="_blank"
      rel="noopener noreferrer"
      tabIndex={focusable ? undefined : -1}
      style={{
        width: `${x1 - x0}px`,
        height: `${bottom - top}px`,
        transform: `matrix(${a},${bb},${c},${d},${e + a * x0 + c * top},${f + bb * x0 + d * top})`,
      }}
    >
      {words.map((b, i) => (
        <span
          key={i}
          style={{ ...wordStyle(b), transform: `translate(${b.x - x0}px,${b.y - b.size * 0.8 - top}px)` }}
        >
          {wordText(b, marks.get(b))}
        </span>
      ))}
    </a>
  )
}

/**
 * Invisible, selectable text laid exactly over the slide canvas, so words can be
 * selected with the mouse and copied. PowerPoint slides use the words recorded while
 * drawing; PDF pages use pdf.js's own text layer. Hyperlinks become links that open
 * in a new tab and can be reached with Tab.
 *
 * `linksOnly` (the slideshow) keeps just the links, which are clickable but not in the
 * tab order; the rest of the layer lets clicks through.
 *
 * `highlight` marks the search matches on the slide, the current one more strongly
 * (scrolled into view when it changes, not when the layer is redrawn for a zoom or
 * theme change). `onMarks` is told how many matches were marked, once the layer is
 * there (0 when it has none, or is skipped), so search can step through exactly those.
 */
export function SlideTextLayer({
  slide, zoom, boxes, linksOnly = false, highlight = null, onMarks,
}: {
  slide: Slide
  zoom: number
  boxes: TextBox[] | null
  linksOnly?: boolean
  highlight?: Highlight | null
  onMarks?: (slide: Slide, query: string, count: number) => void
}) {
  const size = { width: slide.width * zoom, height: slide.height * zoom }
  const pdfRef = useRef<HTMLDivElement>(null)
  const layerRef = useRef<HTMLDivElement>(null)
  const pdf = isPdfPage(slide) && !linksOnly
  const onMarksRef = useRef(onMarks)
  onMarksRef.current = onMarks
  // The highlight whose current match was last scrolled to.
  const revealed = useRef<Highlight | null>(null)
  const revealOnce = (mark: Element | null | undefined) => {
    if (!mark || !highlight || revealed.current === highlight) return
    revealed.current = highlight
    reveal(mark)
  }
  // The pdf.js text layer that is complete for this page and scale. Each render fills a
  // new element of its own: a render that is overtaken (another page, or zoom) cannot be
  // stopped before it has started, and would otherwise add the old page's words to the
  // new layer. Nothing is marked until the layer matches the props.
  const [pdfLayer, setPdfLayer] = useState<{ slide: Slide; zoom: number; el: HTMLElement } | null>(null)
  const pdfReady = pdf && pdfLayer?.slide === slide && pdfLayer.zoom === zoom ? pdfLayer.el : null

  useEffect(() => {
    const host = pdfRef.current
    if (!pdf || !host) return
    const el = document.createElement('div')
    host.replaceChildren(el)
    let cancel: (() => void) | undefined
    let stale = false
    void renderPdfTextLayer(slide.page, el, zoom).then((c) => {
      if (stale) c()
      else {
        cancel = c
        setPdfLayer({ slide, zoom, el })
      }
    })
    return () => {
      stale = true
      cancel?.()
      el.remove()
    }
  }, [pdf, slide, zoom])

  useEffect(() => {
    if (!pdfReady) return
    const { count, current } = markPdfLayer(pdfReady, highlight)
    if (highlight) onMarksRef.current?.(slide, highlight.query, count)
    revealOnce(current)
  }, [pdfReady, highlight])

  const lines = useMemo(() => {
    if (pdf || isPdfPage(slide) || !boxes) return []
    if (linksOnly) return toLines(boxes.filter((b) => b.link))
    return boxes.length <= MAX_WORDS ? toLines(boxes) : []
  }, [pdf, slide, boxes, linksOnly])

  // The marked stretches of each word, for a slide's own text layer.
  const { marks, count } = useMemo(() => {
    const map = new Map<TextBox, Range[]>()
    if (!highlight || linksOnly || !lines.length) return { marks: map, count: 0 }
    const words = lines.flatMap((l) => l.words)
    // Lines are joined with a space, so a phrase wrapped onto the next line still matches.
    const texts = words.map((b, i) => {
      const t = b.sp ? `${b.str} ` : b.str
      const lastOfLine = i + 1 < words.length && words[i + 1].line !== b.line
      return lastOfLine && !b.sp ? `${t} ` : t
    })
    const found = findRanges(texts, highlight.query, highlight.current)
    found.ranges.forEach((r, i) => {
      // A space added between lines is not part of the word's own text.
      const own = r.map((x) => ({ ...x, e: Math.min(x.e, words[i].sp ? words[i].str.length + 1 : words[i].str.length) })).filter((x) => x.e > x.s)
      if (own.length) map.set(words[i], own)
    })
    return { marks: map, count: found.count }
  }, [highlight, linksOnly, lines])

  // Reported once the slide's words are known (a slide over MAX_WORDS has none to mark).
  useEffect(() => {
    if (!pdf && !linksOnly && highlight && boxes) onMarksRef.current?.(slide, highlight.query, count)
  }, [pdf, linksOnly, highlight, boxes, slide, count])

  useEffect(() => {
    if (marks.size) revealOnce(layerRef.current?.querySelector('mark[data-current]'))
  }, [marks])

  if (pdf) return <div ref={pdfRef} className="absolute left-0 top-0" style={size} data-text-layer="pdf" />
  if (!lines.length) return null
  return (
    <div
      ref={layerRef}
      className={`slide-text absolute left-0 top-0 overflow-hidden${linksOnly ? ' slide-links' : ''}`}
      style={size}
      data-text-layer={linksOnly ? 'links' : 'slide'}
    >
      {lines.map((line) => (
        <div key={line.id}>
          {segments(line.words).map((seg, i) =>
            'href' in seg ? (
              <LinkWords key={i} group={seg} focusable={!linksOnly} marks={marks} />
            ) : (
              <span key={i} style={wordStyle(seg)}>
                {wordText(seg, marks.get(seg))}
              </span>
            ),
          )}
        </div>
      ))}
    </div>
  )
}
