import { useEffect, useLayoutEffect, useRef, type RefObject } from 'react'
import { createWheelNav } from '@/lib/wheelNav'
import { ZOOM_STEP } from './useZoom'

interface Options {
  /** Listen only while true (a document is shown). */
  active: boolean
  index: number
  /** The number of slides. */
  count: number
  go: (index: number) => void
  changeZoom: (delta: number) => void
  /** Values that re-mount the scrolling area; the listener is re-attached when they change. */
  layout: unknown[]
}

/**
 * Mouse wheel over the main slide: Ctrl/Cmd + wheel zooms; otherwise it changes slides
 * when the slide fits the window, and scrolls the slide (changing slides only at its edge)
 * when it is zoomed in. The slide entered from a zoomed one is shown from the edge it is
 * entered at: its top going forward, its bottom going back.
 */
export function useWheelNavigation(mainRef: RefObject<HTMLElement | null>, { active, index, count, go, changeZoom, layout }: Options) {
  const wheelNav = useRef(createWheelNav())
  const indexNow = useRef(index)
  indexNow.current = index
  const countNow = useRef(count)
  countNow.current = count
  // The edge to show of the slide being moved to, set when the wheel leaves a zoomed slide.
  const enterAt = useRef<'top' | 'bottom' | null>(null)
  useLayoutEffect(() => {
    const el = mainRef.current
    const edge = enterAt.current
    enterAt.current = null
    if (el && edge) el.scrollTop = edge === 'top' ? 0 : el.scrollHeight
  }, [index])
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
      const target = indexNow.current + step
      if (!step || target < 0 || target >= countNow.current) return
      // A zoomed slide is left at its edge; the next one is entered at the matching edge.
      if (overflowing) enterAt.current = step > 0 ? 'top' : 'bottom'
      go(target)
    }
    el.addEventListener('wheel', onWheel, { passive: false })
    return () => el.removeEventListener('wheel', onWheel)
  }, [active, go, changeZoom, ...layout])
}
