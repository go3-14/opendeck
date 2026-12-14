import { useRef } from 'react'
import { Timer } from '@/components/slideshow/Timer'
import type { Slide } from '@/lib/pptx'
import { useSlideRender } from '@/lib/useSlideRender'

/** Preview of the slide that follows, as it will first appear. */
function NextSlide({ slide, number, width }: { slide: Slide; number: number; width: number }) {
  const ref = useRef<HTMLCanvasElement>(null)
  useSlideRender(ref, slide, width / slide.width, undefined, { cache: true, step: 0, invert: false })
  return <canvas ref={ref} aria-label={`Next: slide ${number}`} style={{ width, height: (width * slide.height) / slide.width }} className="border border-white/20" />
}

interface Props {
  index: number
  count: number
  slide: Slide
  /** The next slide the show will go to (hidden slides are skipped), and its index. */
  nextSlide: Slide | undefined
  nextIndex: number
  /** Width of the window, in CSS pixels. */
  screenWidth: number
  /** When the slideshow started (Date.now()); the timer counts from here. */
  startedAt: number
}

/** Speaker view: the side panel with the timer, the next slide and the notes. */
export function SpeakerPanel({ index, count, slide, nextSlide, nextIndex, screenWidth, startedAt }: Props) {
  return (
    <aside
      className="flex h-full w-[34%] cursor-default flex-col gap-3 overflow-hidden bg-zinc-900 p-4 text-white"
      onClick={(e) => e.stopPropagation()}
      aria-label="Speaker view"
    >
      <div className="flex items-baseline justify-between text-sm text-white/70">
        <span>Slide {index + 1} of {count}{slide.hidden && ' (hidden)'}</span>
        <span className="text-xl font-medium text-white"><Timer start={startedAt} /></span>
      </div>
      <div>
        <p className="mb-1 text-xs uppercase tracking-wide text-white/50">Next</p>
        {nextSlide
          ? <NextSlide slide={nextSlide} number={nextIndex + 1} width={Math.max(160, Math.round(screenWidth * 0.34 - 32))} />
          : <p className="text-sm text-white/60">End of slideshow</p>}
      </div>
      {/* data-own-wheel: the wheel scrolls the notes rather than changing slide (useSlideshowWheel). */}
      <div className="min-h-0 flex-1 overflow-auto" data-own-wheel>
        <p className="mb-1 text-xs uppercase tracking-wide text-white/50">Notes</p>
        <p className="whitespace-pre-wrap text-lg leading-snug">{slide.notes || <span className="text-white/40">No notes for this slide.</span>}</p>
      </div>
    </aside>
  )
}
