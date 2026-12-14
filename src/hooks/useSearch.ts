import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import type { Slide } from '@/lib/pptx'
import { isTextLoaded, loadText, searchSlides } from '@/lib/slideText'

interface Options {
  slides: Slide[]
  index: number
  setIndex: (index: number) => void
}

/**
 * Find in the presentation: the search bar's state, the matches and the current match.
 * A PDF's text is read when the search bar first opens; until then `searching` is true
 * and there are no hits, so the results are always for the whole document.
 */
export function useSearch({ slides, index, setIndex }: Options) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [cursor, setCursor] = useState(0)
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
    setIndex(hits[first].index)
  }, [hits, setIndex])

  const goToHit = useCallback((i: number) => {
    setCursor(i)
    if (hits[i]) setIndex(hits[i].index)
  }, [hits, setIndex])

  return { open, setOpen, query, setQuery, hits, hitSlides, cursor, goToHit, searching }
}

export type SearchState = ReturnType<typeof useSearch>
