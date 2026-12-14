import { useEffect, useMemo, useRef, type CSSProperties } from 'react'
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
function LinkWords({ group, focusable }: { group: LinkGroup; focusable: boolean }) {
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
          {b.sp ? `${b.str} ` : b.str}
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
 */
export function SlideTextLayer({
  slide, zoom, boxes, linksOnly = false,
}: { slide: Slide; zoom: number; boxes: TextBox[] | null; linksOnly?: boolean }) {
  const size = { width: slide.width * zoom, height: slide.height * zoom }
  const pdfRef = useRef<HTMLDivElement>(null)
  const pdf = isPdfPage(slide) && !linksOnly

  useEffect(() => {
    const container = pdfRef.current
    if (!pdf || !container) return
    let cancel: (() => void) | undefined
    let stale = false
    void renderPdfTextLayer(slide.page, container, zoom).then((c) => {
      if (stale) c()
      else cancel = c
    })
    return () => {
      stale = true
      cancel?.()
    }
  }, [pdf, slide, zoom])

  const lines = useMemo(() => {
    if (pdf || isPdfPage(slide) || !boxes) return []
    if (linksOnly) return toLines(boxes.filter((b) => b.link))
    return boxes.length <= MAX_WORDS ? toLines(boxes) : []
  }, [pdf, slide, boxes, linksOnly])

  if (pdf) return <div ref={pdfRef} className="absolute left-0 top-0" style={size} data-text-layer="pdf" />
  if (!lines.length) return null
  return (
    <div
      className={`slide-text absolute left-0 top-0 overflow-hidden${linksOnly ? ' slide-links' : ''}`}
      style={size}
      data-text-layer={linksOnly ? 'links' : 'slide'}
    >
      {lines.map((line) => (
        <div key={line.id}>
          {segments(line.words).map((seg, i) =>
            'href' in seg ? (
              <LinkWords key={i} group={seg} focusable={!linksOnly} />
            ) : (
              <span key={i} style={wordStyle(seg)}>
                {seg.sp ? `${seg.str} ` : seg.str}
              </span>
            ),
          )}
        </div>
      ))}
    </div>
  )
}
