import { useEffect, useRef } from 'react'
import { SlidePreview } from '@/components/SlideCanvas'
import type { Slide } from '@/lib/pptx'
import { cn } from '@/lib/utils'

interface Props {
  slides: Slide[]
  current: number
  onSelect: (index: number) => void
}

/**
 * The slide grid (G): every slide as a thumbnail; choosing one goes there.
 * Hidden slides are listed too, dimmed and marked, so one can be shown on purpose.
 * By keyboard: Tab moves between thumbnails, Enter or Space opens one (useSlideshowKeys lets them through).
 */
export function SlideGrid({ slides, current, onSelect }: Props) {
  // Start keyboard focus on the slide being shown, so Tab, Enter and Space work at once.
  const currentRef = useRef<HTMLButtonElement>(null)
  useEffect(() => {
    currentRef.current?.focus({ preventScroll: true })
    currentRef.current?.scrollIntoView({ block: 'nearest' })
  }, [])

  return (
    <div
      className="absolute inset-0 z-30 cursor-default overflow-auto bg-black/90 p-8"
      onClick={(e) => e.stopPropagation()}
      role="dialog"
      aria-label="All slides"
      data-slide-grid
    >
      <div className="mx-auto grid max-w-6xl grid-cols-[repeat(auto-fill,minmax(200px,1fr))] gap-4">
        {slides.map((s, i) => (
          <button
            key={i}
            ref={i === current ? currentRef : undefined}
            type="button"
            aria-label={`Go to slide ${i + 1}${s.hidden ? ' (hidden)' : ''}`}
            data-hidden-slide={s.hidden || undefined}
            className={cn(
              'flex flex-col items-start gap-1 rounded p-1 text-left text-xs text-white/70 outline-none hover:bg-white/10 focus-visible:ring-2 focus-visible:ring-white',
              i === current && 'bg-white/15',
            )}
            onClick={() => onSelect(i)}
          >
            <SlidePreview slide={s} width={200} invert={false} className={cn(s.hidden && 'opacity-40')} />
            <span>{i + 1}{s.hidden && <span className="ml-2 uppercase tracking-wide text-white/50" aria-hidden>Hidden</span>}</span>
          </button>
        ))}
      </div>
    </div>
  )
}
