import { useEffect, useState, type Dispatch, type SetStateAction } from 'react'
import type { Slide } from '@/lib/pptx'
import { animationStepCount } from '@/renderer/render-canvas.js'
import type { Position } from './Presenter'
import { firstShown, lastShown } from './shownSlides'
import { targetElement } from './usePresenterWindow'

const GOTO_TIMEOUT_MS = 3000

type Setter<T> = Dispatch<SetStateAction<T>>
export type Blank = 'black' | 'white' | null

/** The slideshow's panels and tools, and their setters. */
export interface Overlays {
  blank: Blank
  setBlank: Setter<Blank>
  grid: boolean
  setGrid: Setter<boolean>
  help: boolean
  setHelp: Setter<boolean>
  /** S: the speaker view beside the slide (or, while the presenter window is open, that window). */
  toggleSpeaker: () => void
  /** O: the separate presenter window. Called within the key press, so the pop-up is allowed. */
  openPresenterWindow: () => void
  pen: boolean
  setPen: Setter<boolean>
  laser: boolean
  setLaser: Setter<boolean>
}

interface Navigation {
  slides: Slide[]
  next: () => void
  prev: () => void
  jumpTo: (index: number) => void
  goTo: (p: Position) => void
  clearPen: () => void
  exit: () => void
}

/**
 * Keyboard control of the slideshow. The shortcut list shown by ? is in HelpOverlay.tsx.
 * Returns the slide number being typed (digits then Enter), shown on screen while typed.
 *
 * Keys work the same in the presenter window, `presenterDoc`, while it is open.
 */
export function useSlideshowKeys(o: Overlays, { slides, next, prev, jumpTo, goTo, clearPen, exit }: Navigation, presenterDoc: Document | null = null) {
  const [typed, setTyped] = useState('')
  const { blank, setBlank, grid, setGrid, help, setHelp, toggleSpeaker, openPresenterWindow, pen, setPen, laser, setLaser } = o

  // Typing digits builds a slide number; it clears itself if you stop.
  useEffect(() => {
    if (!typed) return
    const timer = window.setTimeout(() => setTyped(''), GOTO_TIMEOUT_MS)
    return () => window.clearTimeout(timer)
  }, [typed])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.ctrlKey || e.metaKey || e.altKey) return
      const key = e.key

      // A blank screen is dismissed by any key (B / W toggle it).
      if (blank && key !== 'b' && key !== 'B' && key !== 'w' && key !== 'W') {
        e.preventDefault()
        setBlank(null)
        return
      }

      if (/^[0-9]$/.test(key)) { setTyped((t) => (t + key).slice(0, 4)); return }
      if (key === 'Enter' && typed) {
        e.preventDefault()
        jumpTo(parseInt(typed, 10) - 1)
        setTyped('')
        return
      }

      // In the grid, Enter and Space belong to the focused thumbnail: they open that slide.
      if (grid && (key === 'Enter' || key === ' ') && targetElement(e.target)?.closest('[data-slide-grid] button')) return

      switch (key) {
        case 'ArrowRight': case 'ArrowDown': case 'PageDown': case ' ': case 'Enter': case 'n':
          e.preventDefault(); next(); break
        case 'ArrowLeft': case 'ArrowUp': case 'PageUp': case 'Backspace': case 'p':
          e.preventDefault(); prev(); break
        // Home and End skip hidden slides; a typed number (above) can open one.
        case 'Home':
          e.preventDefault(); goTo({ index: firstShown(slides), step: 0 }); break
        case 'End': {
          e.preventDefault()
          const last = lastShown(slides)
          goTo({ index: last, step: animationStepCount(slides[last]) })
          break
        }
        case 'b': case 'B':
          setBlank((v) => (v === 'black' ? null : 'black')); break
        case 'w': case 'W':
          setBlank((v) => (v === 'white' ? null : 'white')); break
        case 'g': case 'G':
          setGrid((v) => !v); break
        case 's': case 'S':
          toggleSpeaker(); break
        case 'o': case 'O':
          openPresenterWindow(); break
        case 'l': case 'L':
          setLaser((v) => !v); setPen(false); break
        case 'd': case 'D':
          setPen((v) => !v); setLaser(false); break
        case 'e': case 'E':
          clearPen(); break
        case '?':
          setHelp((v) => !v); break
        case 'Escape':
          // Close the innermost thing first.
          if (typed) setTyped('')
          else if (help) setHelp(false)
          else if (grid) setGrid(false)
          else if (pen || laser) { setPen(false); setLaser(false) }
          else exit()
          break
      }
    }
    const docs = presenterDoc ? [document, presenterDoc] : [document]
    for (const d of docs) d.addEventListener('keydown', onKey)
    return () => { for (const d of docs) d.removeEventListener('keydown', onKey) }
  }, [blank, typed, help, grid, pen, laser, next, prev, jumpTo, goTo, clearPen, exit, slides, presenterDoc,
    setBlank, setGrid, setHelp, toggleSpeaker, openPresenterWindow, setPen, setLaser])

  return { typed }
}
