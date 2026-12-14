import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import type { Slide } from '@/lib/pptx'
import { isTextLoaded, loadText, searchSlides } from '@/lib/slideText'

interface Options {
  slides: Slide[]
  index: number
  setIndex: (index: number) => void
}

/** What the current slide's text layer marks: every occurrence of `query`, and occurrence `current` more strongly. */
export interface Highlight {
  query: string
  /**
   * Index of the current match among the matches marked on the slide; negative counts
   * from the end (-1 is the last). Null when no match on this slide is current.
   */
  current: number | null
}

/** How many matches of `query` the text layer of `slide` marked. */
interface Marked {
  slide: Slide
  query: string
  count: number
}

/**
 * Find in the presentation: the search bar's state, the matches and the current match.
 * A PDF's text is read when the search bar first opens; until then `searching` is true
 * and there are no hits, so the results are always for the whole document.
 *
 * `cursor` is the current matching slide (an index into `hits`) and `match` the current
 * mark on it; `step` moves one mark forward or back, on to the next slide. The stops on a
 * slide are the matches its text layer marked (reported through `onMarks`), not the
 * matches in its text: those can differ (text not painted as words, such as chart text,
 * or a slide too dense for a text layer). A slide with no marks is one stop.
 */
export function useSearch({ slides, index, setIndex }: Options) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [cursor, setCursor] = useState(0)
  const [match, setMatch] = useState(0)
  const [marked, setMarked] = useState<Marked | null>(null)
  const onMarks = useCallback((slide: Slide, q: string, count: number) => {
    setMarked((m) => (m && m.slide === slide && m.query === q && m.count === count ? m : { slide, query: q, count }))
  }, [])
  // The slides whose text has been loaded (compared by identity, so a new document starts over).
  const [loadedFor, setLoadedFor] = useState<Slide[] | null>(() => (isTextLoaded(slides) ? slides : null))
  const textReady = loadedFor === slides

  useEffect(() => {
    if (!open || textReady) return
    let live = true
    void loadText(slides).then(() => { if (live) setLoadedFor(slides) })
    return () => { live = false }
  }, [open, textReady, slides])

  const deferredQuery = useDeferredValue(query)
  const hits = useMemo(() => (textReady ? searchSlides(slides, deferredQuery) : []), [textReady, slides, deferredQuery])
  const hitSlides = useMemo(() => new Set(hits.map((h) => h.index)), [hits])
  /** True while the document's text is still being read for a query. */
  const searching = !textReady && query.trim() !== ''
  const indexRef = useRef(index)
  indexRef.current = index

  // A new result set jumps to the first match at or after the current slide.
  useEffect(() => {
    if (!hits.length) return
    const first = Math.max(0, hits.findIndex((h) => h.index >= indexRef.current))
    setCursor(first)
    setMatch(0)
    setIndex(hits[first].index)
  }, [hits, setIndex])

  const goToHit = useCallback((i: number) => {
    setCursor(i)
    setMatch(0)
    if (hits[i]) setIndex(hits[i].index)
  }, [hits, setIndex])

  /** Moves to the next (1) or previous (-1) match, across slides. */
  const step = useCallback((delta: 1 | -1) => {
    if (!hits.length) return
    const toSlide = (i: number) => {
      setCursor(i)
      setMatch(delta > 0 ? 0 : -1) // the first or the last mark there
      setIndex(hits[i].index)
    }
    const c = Math.min(cursor, hits.length - 1)
    // After moving to another slide by hand, start from that slide (its first or last
    // match), or from the nearest matching slide after or before it.
    if (hits[c].index !== indexRef.current) {
      const here = hits.findIndex((h) => h.index === indexRef.current)
      const after = hits.findIndex((h) => h.index > indexRef.current)
      const next = here >= 0 ? here : delta > 0 ? (after < 0 ? 0 : after) : (after < 0 ? hits.length : after) - 1
      toSlide((next + hits.length) % hits.length)
      return
    }
    // Marks on this slide, once its text layer has reported them (none known yet: leave it).
    const q = deferredQuery.trim()
    const count = marked && marked.slide === slides[hits[c].index] && marked.query === q ? marked.count : 0
    const m = (match < 0 ? count + match : match) + delta
    if (m >= 0 && m < count) setMatch(m)
    else toSlide((c + delta + hits.length) % hits.length)
  }, [hits, cursor, match, marked, slides, deferredQuery, setIndex])

  // What the shown slide highlights: every occurrence, and the current one when it is on this slide.
  const highlight = useMemo<Highlight | null>(() => {
    const q = deferredQuery.trim()
    if (!open || !q || !hitSlides.has(index)) return null
    return { query: q, current: hits[cursor]?.index === index ? match : null }
  }, [open, deferredQuery, hitSlides, index, hits, cursor, match])

  return { open, setOpen, query, setQuery, hits, hitSlides, cursor, goToHit, step, highlight, onMarks, searching }
}

export type SearchState = ReturnType<typeof useSearch>
