import { useEffect, useRef, type RefObject } from 'react'
import { createWheelNav } from '@/lib/wheelNav'
import { ZOOM_STEP } from './useZoom'

interface Options {
  /** Listen only while true (a document is shown). */
  active: boolean
  index: number
  go: (index: number) => void
  changeZoom: (delta: number) => void
  /** Values that re-mount the scrolling area; the listener is re-attached when they change. */
  layout: unknown[]
}

/**
 * Mouse wheel over the main slide: Ctrl/Cmd + wheel zooms; otherwise it changes slides
 * when the slide fits the window, and scrolls the slide (changing slides only at its edge)
 * when it is zoomed in.
 */
export function useWheelNavigation(mainRef: RefObject<HTMLElement | null>, { active, index, go, changeZoom, layout }: Options) {
  const wheelNav = useRef(createWheelNav())
  const indexNow = useRef(index)
  indexNow.current = index
  useEffect(() => {
    const el = mainRef.current
    if (!el || !active) return
    const onWheel = (e: WheelEvent) => {
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault()
        changeZoom(e.deltaY < 0 ? ZOOM_STEP : -ZOOM_STEP)
        return
      }
      if (Math.abs(e.deltaX) > Math.abs(e.deltaY)) return // sideways scrolling is left alone
      const overflowing = el.scrollHeight > el.clientHeight + 1
      if (overflowing) {
        const atEdge = e.deltaY > 0 ? el.scrollTop + el.clientHeight >= el.scrollHeight - 1 : el.scrollTop <= 0
        if (!atEdge) return
      }
      e.preventDefault()
      const step = wheelNav.current(e.deltaY)
      if (step) go(indexNow.current + step)
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [active, go, changeZoom, ...layout])
}
