import { useEffect, useRef } from 'react'

export interface WordShortcuts {
  zoomIn: () => void
  zoomOut: () => void
  fitWidth: () => void
  toggleOutline: () => void
  /** Opens the search bar, or goes back to its field when it is open. */
  search: () => void
  goToPage: () => void
}

/** True while the keyboard is in a text field, where the keys are typed rather than read as shortcuts. */
const typing = () => {
  const el = document.activeElement
  return el instanceof HTMLElement && (el.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(el.tagName))
}

/**
 * Keys for the Word screen. The plain keys do nothing while a text field has focus, so
 * typing a number or a search term is safe. Ctrl+P is not handled here: printing has its own.
 */
export function useWordShortcuts(actions: WordShortcuts) {
  // The listener is set up once; it reads the latest actions through this ref.
  const latest = useRef(actions)
  latest.current = actions

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const a = latest.current
      const key = e.key.toLowerCase()
      // Ctrl+F and Ctrl+G replace the browser's find, which only sees the pages near the one
      // in view, so they work in text fields too.
      if ((e.ctrlKey || e.metaKey) && !e.altKey && (key === 'f' || key === 'g')) {
        e.preventDefault()
        if (key === 'f') a.search()
        else a.goToPage()
        return
      }
      if (typing()) return
      // Other keys must not steal browser shortcuts such as Ctrl+= or Ctrl+-.
      if (e.ctrlKey || e.metaKey || e.altKey) return
      if (e.key === '+' || e.key === '=') a.zoomIn()
      else if (e.key === '-' || e.key === '_') a.zoomOut()
      else if (e.key === '0') a.fitWidth()
      else if (key === 't') a.toggleOutline()
      else return
      e.preventDefault()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])
}
