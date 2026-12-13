import { useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import type { Slide } from '@/lib/pptx'
import { searchSlides } from '@/lib/slideText'

interface Options {
  slides: Slide[]
  index: number
  setIndex: (index: number) => void
}

/** Find in the presentation: the search bar's state, the matches and the current match. */
export function useSearch({ slides, index, setIndex }: Options) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [cursor, setCursor] = useState(0)

  const deferredQuery = useDeferredValue(query)
  const hits = useMemo(() => searchSlides(slides, deferredQuery), [slides, deferredQuery])
  const hitSlides = useMemo(() => new Set(hits.map((h) => h.index)), [hits])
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

  return { open, setOpen, query, setQuery, hits, hitSlides, cursor, goToHit }
}

export type SearchState = ReturnType<typeof useSearch>
