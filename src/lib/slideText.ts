// Plain-text views of slides: for search, copying text, and the outline.
// Works on the slide model produced by the parser (shapes, tables, groups, charts).
// A PDF page's text is read only when first needed: await loadText() before using
// slideLines() and the functions built on it on a PDF.

import type { Slide } from './pptx'
import { isPdfPage, readPdfText, type PdfPage } from './pdf'

/* eslint-disable @typescript-eslint/no-explicit-any */
type Piece = { y: number; x: number; lines: string[] }

const paragraphText = (p: any): string => (p.runs as any[]).map((r) => r.text).join('')

const textLines = (text: any): string[] =>
  text?.paragraphs ? (text.paragraphs as any[]).flatMap((p) => paragraphText(p).split('\n')).filter((l) => l.trim()) : []

function collect(shapes: any[], out: Piece[]) {
  for (const s of shapes) {
    switch (s.type) {
      case 'shape':
        out.push({ y: s.y, x: s.x, lines: textLines(s.text) })
        break
      case 'table': {
        const lines = (s.rows as any[]).map((row) =>
          (row.cells as any[])
            .filter((c) => !c.hMerge && !c.vMerge)
            .map((c) => textLines(c.text).join(' '))
            .join('\t'),
        )
        out.push({ y: s.y, x: s.x, lines })
        break
      }
      case 'chart':
        out.push({ y: s.y, x: s.x, lines: s.chart?.title ? [s.chart.title] : [] })
        break
      case 'group':
        collect(s.shapes, out)
        break
      default:
        break
    }
  }
}

const cache = new WeakMap<Slide, string[]>()

/** True when the text of every slide is available (PowerPoint text always is; PDF text once loaded). */
export const isTextLoaded = (slides: Slide[]): boolean => slides.every((s) => !isPdfPage(s) || s.lines !== null)

/**
 * Makes the text of every slide available to slideLines() and the functions built on it,
 * reading PDF pages that have not been read yet. `onProgress(done, total)` counts those pages.
 */
export async function loadText(slides: Slide[], onProgress?: (done: number, total: number) => void): Promise<void> {
  await readPdfText((slides as unknown[]).filter(isPdfPage) as PdfPage[], onProgress)
}

/**
 * The visible text of a slide in reading order (top to bottom, then left to right).
 * Throws for a PDF page whose text has not been loaded (see loadText).
 */
export function slideLines(slide: Slide): string[] {
  const cached = cache.get(slide)
  if (cached) return cached
  if (isPdfPage(slide)) {
    if (!slide.lines) throw new Error('The text of this PDF page has not been read yet')
    return slide.lines
  }
  const pieces: Piece[] = []
  collect(slide.shapes as any[], pieces)
  pieces.sort((a, b) => Math.round(a.y / 10) - Math.round(b.y / 10) || a.x - b.x)
  const lines = pieces.flatMap((p) => p.lines).filter((l) => l.trim())
  cache.set(slide, lines)
  return lines
}

/** Text of one slide, one line per paragraph. */
export const slideText = (slide: Slide) => slideLines(slide).join('\n')

/** All slides as an outline: a heading per slide, its text, and its speaker notes. */
export function outline(slides: Slide[], includeNotes = true): string {
  return slides
    .map((slide, i) => {
      const parts = [`Slide ${i + 1}`, ...slideLines(slide)]
      if (includeNotes && slide.notes) parts.push('', 'Notes:', slide.notes)
      return parts.join('\n')
    })
    .join('\n\n')
}

/**
 * Escapes text so Markdown shows it as written: inline markup characters, and
 * a line start that would otherwise begin a heading, quote, list or rule.
 */
function mdEscape(line: string): string {
  return line
    .replace(/[\\`*_[\]<>|]/g, '\\$&')
    .replace(/^(\s*)([#>+=~-])/, '$1\\$2')
    .replace(/^(\s*\d+)([.)])/, '$1\\$2')
}

/**
 * The document as Markdown: a `## Slide N: <title>` heading per visible slide (or
 * `## Page N` for a PDF), its text, then its speaker notes under a "Notes" heading.
 * Hidden slides are left out; the others keep their own numbers. The title is the
 * first line in reading order, since the slide model does not mark title placeholders.
 */
export function toMarkdown(slides: Slide[], title: string): string {
  const out = [`# ${mdEscape(title)}`]
  slides.forEach((slide, i) => {
    if (slide.hidden) return
    const lines = slideLines(slide).map((l) => mdEscape(l.trim()).replace(/\t+/g, ' · '))
    if (isPdfPage(slide)) {
      out.push(`## Page ${i + 1}`)
      if (lines.length) out.push(lines.join('\n\n'))
      return
    }
    const [head, ...body] = lines
    out.push(head ? `## Slide ${i + 1}: ${head}` : `## Slide ${i + 1}`)
    if (body.length) out.push(body.map((l) => `- ${l}`).join('\n'))
    const notes = (slide.notes || '').split('\n').map((l) => l.trim()).filter(Boolean)
    if (notes.length) out.push('### Notes', notes.map(mdEscape).join('\n\n'))
  })
  return `${out.join('\n\n')}\n`
}

export interface SearchHit {
  /** Slide index. */
  index: number
  /** Number of matches on the slide (slide text and notes). */
  count: number
  /** A short piece of text around the first match. */
  snippet: string
  /** True when the match is only in the speaker notes. */
  inNotes: boolean
}

/** Case-insensitive search over slide text and speaker notes; one hit per matching slide. */
export function searchSlides(slides: Slide[], query: string): SearchHit[] {
  const q = query.trim().toLowerCase()
  if (!q) return []

  const hits: SearchHit[] = []
  slides.forEach((slide, index) => {
    const countIn = (s: string) => s.toLowerCase().split(q).length - 1
    const lines = slideLines(slide)
    const inSlide = lines.reduce((n, l) => n + countIn(l), 0)
    const inNotes = countIn(slide.notes || '')
    if (!inSlide && !inNotes) return

    const source = inSlide ? lines.find((l) => l.toLowerCase().includes(q))! : (slide.notes ?? '').split('\n').find((l) => l.toLowerCase().includes(q))!
    const at = source.toLowerCase().indexOf(q)
    const start = Math.max(0, at - 24)
    const snippet = `${start > 0 ? '…' : ''}${source.slice(start, at + q.length + 40)}${source.length > at + q.length + 40 ? '…' : ''}`
    hits.push({ index, count: inSlide + inNotes, snippet, inNotes: !inSlide })
  })
  return hits
}
