import { useRef } from 'react'
import { Timer } from '@/components/slideshow/Timer'
import type { Slide } from '@/lib/pptx'
import { useSlideRender } from '@/lib/useSlideRender'

/**
 * Preview of the slide that follows, as it will first appear. `dpr` is the pixel ratio of the
 * screen it is shown on (the presenter window's may differ from this window's).
 */
export function NextSlide({ slide, number, width, dpr }: { slide: Slide; number: number; width: number; dpr?: number }) {
  const ref = useRef<HTMLCanvasElement>(null)
  useSlideRender(ref, slide, width / slide.width, dpr, { cache: true, step: 0, invert: false })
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
  /** Moves the speaker view to a window of its own (O). */
  onOpenWindow: () => void
}

/** Speaker view: the side panel with the timer, the next slide and the notes. */
export function SpeakerPanel({ index, count, slide, nextSlide, nextIndex, screenWidth, startedAt, onOpenWindow }: Props) {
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
      <button
        type="button"
        className="self-start rounded border border-white/25 px-2 py-1 text-xs text-white/80 hover:bg-white/10"
        onClick={onOpenWindow}
        title="Shows the speaker view in a window of its own, so this one shows only the slide (O)"
      >
        Open presenter window
      </button>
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
