import { useEffect, useRef, type Dispatch, type RefObject, type SetStateAction } from 'react'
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
  /** Turns the header's slide counter into a number field (Ctrl+G). */
  startJump: () => void
  /** The scrolling slide area: PageUp, PageDown and Space scroll a zoomed slide before changing slides. */
  scrollArea: RefObject<HTMLElement | null>
  /** Prints the deck (the browser's own print would print the screen, which is hidden for print). */
  print: () => void
}

/** Keyboard shortcuts of the normal (non-slideshow) view. */
export function useShortcuts({ active, index, count, go, changeZoom, setZoom, setShowThumbs, setSearchOpen, setPresenting, startJump, scrollArea, print }: Options) {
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
      // Keys typed into a dialog or menu belong to it.
      if (e.target instanceof Element && e.target.closest(OWNS_KEYS)) return
      if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'g') {
        e.preventDefault()
        startJump()
        return
      }
      if (isTextField(e.target)) return
      if (e.ctrlKey || e.metaKey || e.altKey) return
      // PageDown and Space: next; PageUp and Shift+Space: previous. Space on a focused button,
      // link or other control keeps its normal meaning (pressing it).
      const page = e.key === 'PageDown' || (e.key === ' ' && !e.shiftKey) ? 1
        : e.key === 'PageUp' || (e.key === ' ' && e.shiftKey) ? -1
        : 0
      if (page) {
        if (e.key === ' ' && isControl(e.target)) return
        e.preventDefault()
        pageStep(page)
        return
      }
      if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') { e.preventDefault(); go(index - 1) }
      else if (e.key === 'ArrowRight' || e.key === 'ArrowDown') { e.preventDefault(); go(index + 1) }
      else if (e.key === 'Home') { e.preventDefault(); go(0) }
      else if (e.key === 'End') { e.preventDefault(); go(count - 1) }
      else if (e.key === '+' || e.key === '=') changeZoom(ZOOM_STEP)
      else if (e.key === '-') changeZoom(-ZOOM_STEP)
      else if (e.key === '0') setZoom(null)
      else if (e.key === 't') setShowThumbs((v) => !v)
    }
    /**
     * A zoomed slide that is taller than the window scrolls by most of a window first;
     * at its top or bottom edge the key changes slides, and the new slide is shown from
     * the edge it is entered at (the top going forward, the bottom going back).
     */
    const pageStep = (dir: 1 | -1) => {
      const el = scrollArea.current
      if (el && el.scrollHeight > el.clientHeight + 1) {
        const atEdge = dir > 0 ? el.scrollTop + el.clientHeight >= el.scrollHeight - 1 : el.scrollTop <= 0
        if (!atEdge) {
          el.scrollBy({ top: dir * Math.max(40, el.clientHeight * 0.85), behavior: 'instant' })
          return
        }
      }
      const target = Math.max(0, Math.min(count - 1, index + dir))
      if (target === index) return
      go(target)
      if (el) requestAnimationFrame(() => { el.scrollTop = dir > 0 ? 0 : el.scrollHeight })
    }
    document.addEventListener('keydown', onKey)
    return () => document.removeEventListener('keydown', onKey)
  }, [active, index, count, go, changeZoom, setZoom, setShowThumbs, setSearchOpen, setPresenting, startJump, scrollArea])
}

/** Ancestors whose keys the viewer leaves alone: dialogs and open menus. */
const OWNS_KEYS = '[role=dialog], [role=alertdialog], [role=menu], [role=listbox]'

/** Places where keys type text. */
function isTextField(target: EventTarget | null) {
  return target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement
    || target instanceof HTMLSelectElement || (target instanceof HTMLElement && target.isContentEditable)
}

/** Focused controls on which Space means "press" (or toggle, or pick). */
function isControl(target: EventTarget | null) {
  return target instanceof Element && target !== document.body && !!target.closest(
    'button, a[href], summary, [role=button], [role=link], [role=checkbox], [role=radio], [role=switch], [role=tab], [role=option], [role=menuitem], [role=slider], [role=spinbutton], [tabindex]:not([tabindex="-1"])',
  )
}
