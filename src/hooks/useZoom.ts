import { useCallback, useEffect, useRef, useState } from 'react'
import type { Slide } from '@/lib/pptx'

export const MIN_ZOOM = 0.25
export const MAX_ZOOM = 3
export const ZOOM_STEP = 0.25
const PAD = 48 // matches the p-6 padding around the slide

/**
 * Zoom of the main slide. `zoom` is null while the slide is fitted to the window;
 * `effectiveZoom` is the zoom actually used. `mainRef` goes on the scrolling slide area.
 * `layout` lists the values that change the area's size (it is re-measured when they change).
 */
export function useZoom(current: Slide | undefined, layout: unknown[]) {
  // null = fit the slide to the window
  const [zoom, setZoom] = useState<number | null>(null)
  const mainRef = useRef<HTMLElement>(null)
  const [area, setArea] = useState({ w: 0, h: 0 })

  // Track the slide area so "fit" always matches the window.
  useEffect(() => {
    const el = mainRef.current
    if (!el) return
    const update = () => setArea({ w: el.clientWidth, h: el.clientHeight })
    update()
    const observer = new ResizeObserver(update)
    observer.observe(el)
    return () => observer.disconnect()
  }, layout)

  const fitZoom = current && area.w > 0
    ? Math.max(0.1, Math.min((area.w - PAD) / current.width, (area.h - PAD) / current.height))
    : 1
  const effectiveZoom = zoom ?? fitZoom
  const changeZoom = useCallback(
    (delta: number) =>
      setZoom(Math.max(MIN_ZOOM, Math.min(MAX_ZOOM, Math.round((effectiveZoom + delta) * 100) / 100))),
    [effectiveZoom],
  )

  return { mainRef, zoom, setZoom, effectiveZoom, changeZoom }
}

export type ZoomState = ReturnType<typeof useZoom>
