import { useEffect, useRef } from 'react'
import { createWheelNav } from '@/lib/wheelNav'

/**
 * Mouse wheel in the slideshow: down = next (builds first), up = previous. Off while `paused`,
 * and over an element marked `data-own-wheel` (the speaker notes) that can scroll, which scrolls as usual.
 */
export function useSlideshowWheel(paused: boolean, next: () => void, prev: () => void) {
  const wheelNav = useRef(createWheelNav())
  useEffect(() => {
    if (paused) return
    const onWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) return
      // Notes that fit their panel have nothing to scroll, so there the wheel still changes slide.
      const own = e.target instanceof Element ? e.target.closest('[data-own-wheel]') : null
      if (own && own.scrollHeight > own.clientHeight) return
      e.preventDefault()
      const step = wheelNav.current(e.deltaY)
      if (step === 1) next()
      else if (step === -1) prev()
    }
    document.addEventListener('wheel', onWheel, { passive: false })
    return () => document.removeEventListener('wheel', onWheel)
  }, [paused, next, prev])
}
