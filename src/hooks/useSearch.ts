import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import type { Slide } from '@/lib/pptx'
import { isTextLoaded, loadText, searchSlides, slideLines } from '@/lib/slideText'

interface Options {
  slides: Slide[]
  index: number
  setIndex: (index: number) => void
}

/** What the current slide's text layer marks: every occurrence of `query`, and occurrence `current` more strongly. */
export interface Highlight {
  query: string
  /** Index of the current match among the slide's matches, or -1 when none is current. */
  current: number
}

/** Occurrences of the (already lower-cased) query in the text of a slide, as search counts them. */
const countOnSlide = (slide: Slide, q: string) =>
  slideLines(slide).reduce((n, l) => n + l.toLowerCase().split(q).length - 1, 0)

/**
 * Find in the presentation: the search bar's state, the matches and the current match.
 * A PDF's text is read when the search bar first opens; until then `searching` is true
 * and there are no hits, so the results are always for the whole document.
 *
 * `cursor` is the current matching slide (an index into `hits`) and `match` the current
 * occurrence on it; `step` moves one occurrence forward or back, on to the next slide.
 */
export function useSearch({ slides, index, setIndex }: Options) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [cursor, setCursor] = useState(0)
  const [match, setMatch] = useState(0)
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

  /** Stops on a slide: one per occurrence in its text (a match only in the notes still counts as one). */
  const stops = useCallback(
    (i: number) => Math.max(1, countOnSlide(slides[hits[i].index], deferredQuery.trim().toLowerCase())),
    [slides, hits, deferredQuery],
  )

  /** Moves to the next (1) or previous (-1) occurrence, across slides. */
  const step = useCallback((delta: 1 | -1) => {
    if (!hits.length) return
    const c = Math.min(cursor, hits.length - 1)
    // After moving to another slide by hand, start from that slide (its first or last
    // match), or from the nearest matching slide after or before it.
    if (hits[c].index !== indexRef.current) {
      const here = hits.findIndex((h) => h.index === indexRef.current)
      const after = hits.findIndex((h) => h.index > indexRef.current)
      const next = here >= 0 ? here : delta > 0 ? (after < 0 ? 0 : after) : (after < 0 ? hits.length : after) - 1
      const i = (next + hits.length) % hits.length
      setCursor(i)
      setMatch(delta > 0 ? 0 : stops(i) - 1)
      setIndex(hits[i].index)
      return
    }
    const m = match + delta
    if (m >= 0 && m < stops(c)) {
      setMatch(m)
      return
    }
    const i = (c + delta + hits.length) % hits.length
    setCursor(i)
    setMatch(delta > 0 ? 0 : stops(i) - 1)
    setIndex(hits[i].index)
  }, [hits, cursor, match, stops, setIndex])

  // What the shown slide highlights: every occurrence, and the current one when it is on this slide.
  const highlight = useMemo<Highlight | null>(() => {
    const q = deferredQuery.trim()
    if (!open || !q || !hitSlides.has(index)) return null
    return { query: q, current: hits[cursor]?.index === index ? match : -1 }
  }, [open, deferredQuery, hitSlides, index, hits, cursor, match])

  return { open, setOpen, query, setQuery, hits, hitSlides, cursor, goToHit, step, highlight, searching }
}

export type SearchState = ReturnType<typeof useSearch>
