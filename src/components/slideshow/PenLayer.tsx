import { useCallback, useEffect, useRef, type PointerEvent as ReactPointerEvent, type RefObject } from 'react'
import { cn } from '@/lib/utils'

const PEN_COLOR = '#ef4444'

/**
 * The pen's drawing canvas. Drawings belong to a slide: they are cleared when any of
 * `resetOn` changes (the slide or the stage size). Returns the canvas ref and `clear` (E).
 */
export function usePen(resetOn: unknown[]) {
  const penRef = useRef<HTMLCanvasElement>(null)
  const clearPen = useCallback(() => {
    const c = penRef.current
    c?.getContext('2d')?.clearRect(0, 0, c.width, c.height)
  }, [])
  useEffect(() => { clearPen() }, [...resetOn, clearPen])
  return { penRef, clearPen }
}

interface Props {
  penRef: RefObject<HTMLCanvasElement | null>
  /** Whether the pen is on (D); otherwise the layer lets clicks through. */
  active: boolean
  width: number
  height: number
}

/** Transparent canvas over the slide that the pen draws on. */
export function PenLayer({ penRef, active, width, height }: Props) {
  const drawing = useRef<{ x: number; y: number } | null>(null)
  const penPoint = (e: ReactPointerEvent<HTMLCanvasElement>) => {
    const rect = e.currentTarget.getBoundingClientRect()
    return { x: e.clientX - rect.left, y: e.clientY - rect.top }
  }
  const onPenDown = (e: ReactPointerEvent<HTMLCanvasElement>) => {
    try {
      e.currentTarget.setPointerCapture(e.pointerId) // keeps the stroke going outside the canvas
    } catch {
      // not fatal: the stroke just stops if the pointer leaves the canvas
    }
    drawing.current = penPoint(e)
  }
  const onPenMove = (e: ReactPointerEvent<HTMLCanvasElement>) => {
    if (!drawing.current) return
    const ctx = e.currentTarget.getContext('2d')
    const to = penPoint(e)
    if (ctx) {
      const dpr = window.devicePixelRatio || 1
      ctx.strokeStyle = PEN_COLOR
      ctx.lineWidth = 3 * dpr
      ctx.lineCap = 'round'
      ctx.beginPath()
      ctx.moveTo(drawing.current.x * dpr, drawing.current.y * dpr)
      ctx.lineTo(to.x * dpr, to.y * dpr)
      ctx.stroke()
    }
    drawing.current = to
  }
  const onPenUp = () => { drawing.current = null }

  const dpr = window.devicePixelRatio || 1
  return (
    <canvas
      ref={penRef}
      aria-label="Drawing layer"
      width={Math.round(width * dpr)}
      height={Math.round(height * dpr)}
      className={cn('absolute left-0 top-0 z-10', active ? 'pointer-events-auto' : 'pointer-events-none')}
      style={{ width, height, touchAction: 'none' }}
      onPointerDown={onPenDown}
      onPointerMove={onPenMove}
      onPointerUp={onPenUp}
      onPointerCancel={onPenUp}
    />
  )
}
