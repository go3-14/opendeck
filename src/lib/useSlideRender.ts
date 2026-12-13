import { useEffect, useRef, type RefObject } from 'react'
import { renderSlide } from '@/renderer/render-canvas.js'
import type { Slide } from './pptx'
import { thumbnailLimiter } from './renderQueue'
import { useInvert } from './theme'
import type { TextBox } from './textBoxes'

interface Options {
  /** Keep the finished slide so showing it again is instant (main canvas). */
  cache?: boolean
  /** Wait for a free slot in the shared thumbnail queue before rendering. */
  limited?: boolean
  /** Render nothing until true (e.g. thumbnail not yet scrolled into view). */
  enabled?: boolean
  /** Animation build step to draw; omit to draw every shape. */
  step?: number
  /** Called right after the canvas was updated with a finished slide. */
  onDrawn?: () => void
  /** Receives the words painted on the slide (for selectable text); null for PDF pages. */
  onText?: (boxes: TextBox[] | null) => void
  /** Draw colour-inverted; defaults to the dark-mode setting. The slideshow passes false. */
  invert?: boolean
}

/**
 * Draws a slide onto a canvas whenever the slide or scale changes.
 *
 * Latest request wins: a newer request aborts the previous one, and renderSlide
 * only touches the canvas once a slide is completely ready, so the canvas keeps
 * showing the previous slide until the next one can be shown whole. If the render
 * fails, the canvas shows an error placeholder instead of the previous slide.
 */
export function useSlideRender(
  canvasRef: RefObject<HTMLCanvasElement | null>,
  slide: Slide | undefined,
  scale: number,
  dpr?: number,
  { cache = false, limited = false, enabled = true, step, onDrawn, onText, invert: invertOption }: Options = {},
) {
  // Dark mode: draw with inverted colours (the canvas redraws when the setting changes).
  const darkInvert = useInvert()
  const invert = invertOption ?? darkInvert
  // Latest callback without re-running the render effect when it changes.
  const onDrawnRef = useRef(onDrawn)
  onDrawnRef.current = onDrawn
  const onTextRef = useRef(onText)
  onTextRef.current = onText

  useEffect(() => {
    const canvas = canvasRef.current
    if (!enabled || !slide || !canvas) return

    const controller = new AbortController()
    const task = () =>
      controller.signal.aborted
        ? Promise.resolve(false)
        : renderSlide(slide, canvas, scale, dpr, {
            signal: controller.signal, cache, step, invert,
            onText: onText ? (boxes: TextBox[] | null) => onTextRef.current?.(boxes) : undefined,
          }).then((drawn: boolean) => {
            if (drawn) {
              delete canvas.dataset.renderError
              onDrawnRef.current?.()
            }
            return drawn
          })

    const run = limited ? thumbnailLimiter(task) : task()
    run.catch((err: unknown) => {
      if (controller.signal.aborted) return
      console.warn('[Opendeck] Slide render failed:', err)
      // Never leave the previous slide up as if it were this one.
      drawErrorPlaceholder(canvas, slide, scale, dpr ?? (window.devicePixelRatio || 1), invert)
      if (onText) onTextRef.current?.([]) // no words left over from the previous slide
    })

    return () => controller.abort()
  }, [canvasRef, slide, scale, dpr, cache, limited, enabled, step, invert])
}

/**
 * Replaces the canvas contents with a plain "could not be shown" card the size of the slide.
 * Marks the canvas with data-render-error until a later render succeeds.
 */
function drawErrorPlaceholder(canvas: HTMLCanvasElement, slide: Slide, scale: number, dpr: number, dark: boolean) {
  const cssW = slide.width * scale
  const cssH = slide.height * scale
  const valid = Number.isFinite(cssW) && Number.isFinite(cssH) && cssW > 0 && cssH > 0 && cssW * dpr < 16384 && cssH * dpr < 16384
  if (valid) {
    canvas.width = Math.max(1, Math.round(cssW * dpr))
    canvas.height = Math.max(1, Math.round(cssH * dpr))
    canvas.style.width = `${cssW}px`
    canvas.style.height = `${cssH}px`
  }
  canvas.dataset.renderError = '1'
  const ctx = canvas.getContext('2d')
  if (!ctx) return
  const w = canvas.width
  const h = canvas.height
  ctx.setTransform(1, 0, 0, 1, 0, 0)
  ctx.fillStyle = dark ? ERROR_BG_DARK : ERROR_BG
  ctx.fillRect(0, 0, w, h)
  ctx.fillStyle = dark ? '#a1a1aa' : '#52525b'
  ctx.textAlign = 'center'
  ctx.textBaseline = 'middle'
  ctx.font = `${Math.max(10, Math.round(Math.min(w, h) / 16))}px system-ui, sans-serif`
  ctx.fillText('This slide could not be shown', w / 2, h / 2, w * 0.9)
}

// Background of the error placeholder (light and dark).
const ERROR_BG = '#e4e4e7'
const ERROR_BG_DARK = '#27272a'
