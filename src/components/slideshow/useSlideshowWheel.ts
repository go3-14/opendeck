import { useEffect, useRef } from 'react'
import { createWheelNav } from '@/lib/wheelNav'
import { targetElement } from './usePresenterWindow'

/**
 * Mouse wheel in the slideshow: down = next (builds first), up = previous. Off while `paused`,
 * and over an element marked `data-own-wheel` (the speaker notes) that can scroll, which scrolls as usual.
 * Works the same in the presenter window, `presenterDoc`, while it is open.
 */
export function useSlideshowWheel(paused: boolean, next: () => void, prev: () => void, presenterDoc: Document | null = null) {
  const wheelNav = useRef(createWheelNav())
  useEffect(() => {
    if (paused) return
    const onWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) return
      // Notes that fit their panel have nothing to scroll, so there the wheel still changes slide.
      const own = targetElement(e.target)?.closest('[data-own-wheel]')
      if (own && own.scrollHeight > own.clientHeight) return
      e.preventDefault()
      const step = wheelNav.current(e.deltaY)
      if (step === 1) next()
      else if (step === -1) prev()
    }
    const docs = presenterDoc ? [document, presenterDoc] : [document]
    for (const d of docs) d.addEventListener('wheel', onWheel, { passive: false })
    return () => { for (const d of docs) d.removeEventListener('wheel', onWheel) }
  }, [paused, next, prev, presenterDoc])
}
