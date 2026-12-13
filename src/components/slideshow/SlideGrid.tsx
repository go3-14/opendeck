import { SlidePreview } from '@/components/SlideCanvas'
import type { Slide } from '@/lib/pptx'
import { cn } from '@/lib/utils'

interface Props {
  slides: Slide[]
  current: number
  onSelect: (index: number) => void
}

/** The slide grid (G): every slide as a thumbnail; choosing one goes there. */
export function SlideGrid({ slides, current, onSelect }: Props) {
  return (
    <div
      className="absolute inset-0 z-30 cursor-default overflow-auto bg-black/90 p-8"
      onClick={(e) => e.stopPropagation()}
      role="dialog"
      aria-label="All slides"
    >
      <div className="mx-auto grid max-w-6xl grid-cols-[repeat(auto-fill,minmax(200px,1fr))] gap-4">
        {slides.map((s, i) => (
          <button
            key={i}
            type="button"
            aria-label={`Go to slide ${i + 1}`}
            className={cn(
              'flex flex-col items-start gap-1 rounded p-1 text-left text-xs text-white/70 hover:bg-white/10',
              i === current && 'bg-white/15',
            )}
            onClick={() => onSelect(i)}
          >
            <SlidePreview slide={s} width={200} invert={false} />
            {i + 1}
          </button>
        ))}
      </div>
    </div>
  )
}
