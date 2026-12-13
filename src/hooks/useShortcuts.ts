import { useEffect, type Dispatch, type SetStateAction } from 'react'
import { ZOOM_STEP } from './useZoom'

interface Options {
  /** Listen only while true (a document is shown and the slideshow is not running). */
  active: boolean
  index: number
  count: number
  go: (index: number) => void
  changeZoom: (delta: number) => void
  setZoom: (zoom: number | null) => void
  setShowThumbs: Dispatch<SetStateAction<boolean>>
  setSearchOpen: (open: boolean) => void
  setPresenting: (presenting: boolean) => void
}

/** Keyboard shortcuts of the normal (non-slideshow) view. */
export function useShortcuts({ active, index, count, go, changeZoom, setZoom, setShowThumbs, setSearchOpen, setPresenting }: Options) {
  useEffect(() => {
    if (!active) return
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); setSearchOpen(true); return }
      if (e.target instanceof HTMLInputElement) return
      if (e.ctrlKey || e.metaKey || e.altKey) return
      if (e.key === 'F5') { e.preventDefault(); setPresenting(true); return }
      if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') { e.preventDefault(); go(index - 1) }
      else if (e.key === 'ArrowRight' || e.key === 'ArrowDown') { e.preventDefault(); go(index + 1) }
      else if (e.key === 'Home') { e.preventDefault(); go(0) }
      else if (e.key === 'End') { e.preventDefault(); go(count - 1) }
      else if (e.key === '+' || e.key === '=') changeZoom(ZOOM_STEP)
      else if (e.key === '-') changeZoom(-ZOOM_STEP)
      else if (e.key === '0') setZoom(null)
      else if (e.key === 't') setShowThumbs((v) => !v)
    }
    document.addEventListener('keydown', onKey)
    return () => document.removeEventListener('keydown', onKey)
  }, [active, index, count, go, changeZoom, setZoom, setShowThumbs, setSearchOpen, setPresenting])
}
