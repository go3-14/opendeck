import { useEffect, useRef, useState, type RefObject } from 'react'
import type { Highlight } from '@/hooks/useSearch'
import type { Slide } from '@/lib/pptx'
import { useSlideRender } from '@/lib/useSlideRender'
import { cn } from '@/lib/utils'
import type { TextBox } from '@/lib/textBoxes'
import { SlideTextLayer } from './SlideTextLayer'

/** The main, full-size slide, with selectable text laid over it (and search matches marked on it). */
export function SlideCanvas({
  slide, zoom, highlight = null, onMarks,
}: { slide: Slide; zoom: number; highlight?: Highlight | null; onMarks?: (slide: Slide, query: string, count: number) => void }) {
  const ref = useRef<HTMLCanvasElement>(null)
  // The words painted, with the slide and zoom they belong to: while the next slide (or zoom)
  // is being drawn, the previous words are not laid (or marked) over it. They are placed in
  // pixels at the zoom they were drawn at, so words from another zoom would also be misplaced.
  const [text, setText] = useState<{ slide: Slide; zoom: number; boxes: TextBox[] | null } | null>(null)
  useSlideRender(ref, slide, zoom, undefined, { cache: true, onText: (boxes) => setText({ slide, zoom, boxes }) })
  const boxes = text?.slide === slide && text.zoom === zoom ? text.boxes : null
  return (
    <div className="relative" style={{ width: slide.width * zoom, height: slide.height * zoom }}>
      <canvas
        ref={ref}
        className="block border bg-white dark:bg-neutral-900"
        style={{ width: slide.width * zoom, height: slide.height * zoom }}
        aria-label="Current slide"
      />
      <SlideTextLayer slide={slide} zoom={zoom} boxes={boxes} highlight={highlight} onMarks={onMarks} />
    </div>
  )
}

/** True once the element has come near the viewport (and stays true). */
export function useNearViewport(ref: RefObject<Element | null>): boolean {
  const [visible, setVisible] = useState(false)
  useEffect(() => {
    const el = ref.current
    if (!el || visible) return
    const observer = new IntersectionObserver(
      ([entry]) => {
        if (entry.isIntersecting) {
          setVisible(true)
          observer.disconnect()
        }
      },
      { rootMargin: '300px' },
    )
    observer.observe(el)
    return () => observer.disconnect()
  }, [ref, visible])
  return visible
}

/**
 * A small slide preview, drawn lazily through the shared thumbnail queue.
 * `invert` overrides the dark-mode setting (the slideshow grid passes false).
 */
export function SlidePreview({ slide, width, className, invert }: { slide: Slide; width: number; className?: string; invert?: boolean }) {
  const ref = useRef<HTMLCanvasElement>(null)
  const visible = useNearViewport(ref)
  useSlideRender(ref, slide, width / slide.width, 1, { enabled: visible, limited: true, invert })
  return (
    <canvas
      ref={ref}
      className={cn('block border', invert === false ? 'bg-white' : 'bg-white dark:bg-neutral-900', className)}
      style={{ width, height: (width * slide.height) / slide.width }}
    />
  )
}

/** One row of the slide list. A slide hidden in PowerPoint is dimmed and marked "Hidden". */
export function Thumbnail({
  slide, index, active, match, onSelect,
}: { slide: Slide; index: number; active: boolean; match?: boolean; onSelect: () => void }) {
  const rowRef = useRef<HTMLButtonElement>(null)

  useEffect(() => {
    if (active) rowRef.current?.scrollIntoView({ block: 'nearest' })
  }, [active])

  return (
    <button
      ref={rowRef}
      type="button"
      onClick={onSelect}
      aria-label={`Slide ${index + 1}${slide.hidden ? ' (hidden)' : ''}`}
      aria-current={active}
      className="flex w-full items-start gap-2 rounded-md p-1 text-left hover:bg-accent"
      data-hidden-slide={slide.hidden || undefined}
    >
      <span className="flex w-4 flex-col items-end gap-1 pt-1 text-xs text-muted-foreground">
        {index + 1}
        {match && <span className="size-1.5 rounded-full bg-primary" aria-label="Matches the search" />}
      </span>
      <span className="relative">
        <SlidePreview slide={slide} width={144} className={cn(active && 'outline-2 outline-offset-1 outline-primary', slide.hidden && 'opacity-40')} />
        {slide.hidden && (
          <span className="absolute bottom-1 left-1 rounded bg-background/90 px-1 text-[10px] font-medium uppercase tracking-wide text-muted-foreground" aria-hidden>
            Hidden
          </span>
        )}
      </span>
    </button>
  )
}
