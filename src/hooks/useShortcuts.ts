import { useEffect, useRef, type Dispatch, type SetStateAction } from 'react'
import { ZOOM_STEP } from './useZoom'

interface Options {
  /** Listen only while true (the slideshow is not running). Ctrl/Cmd+P works either way. */
  active: boolean
  index: number
  count: number
  go: (index: number) => void
  changeZoom: (delta: number) => void
  setZoom: (zoom: number | null) => void
  setShowThumbs: Dispatch<SetStateAction<boolean>>
  setSearchOpen: (open: boolean) => void
  setPresenting: (presenting: boolean) => void
  /** Prints the deck (the browser's own print would print the screen, which is hidden for print). */
  print: () => void
}

/** Keyboard shortcuts of the normal (non-slideshow) view. */
export function useShortcuts({ active, index, count, go, changeZoom, setZoom, setShowThumbs, setSearchOpen, setPresenting, print }: Options) {
  const printNow = useRef(print)
  printNow.current = print
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'p') {
        e.preventDefault()
        if (!e.repeat) printNow.current()
      }
    }
    document.addEventListener('keydown', onKey)
    return () => document.removeEventListener('keydown', onKey)
  }, [])

  useEffect(() => {
    if (!active) return
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); setSearchOpen(true); return }
      // F5 starts the slideshow from anywhere, the search box included (instead of reloading).
      if (e.key === 'F5' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey) {
        e.preventDefault()
        if (document.activeElement instanceof HTMLElement) document.activeElement.blur()
        setPresenting(true)
        return
      }
      if (e.target instanceof HTMLInputElement) return
      if (e.ctrlKey || e.metaKey || e.altKey) return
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
