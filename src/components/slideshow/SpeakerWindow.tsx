import { useEffect, useRef, useState, type MouseEvent } from 'react'
import { HelpOverlay } from '@/components/slideshow/HelpOverlay'
import { NextSlide } from '@/components/slideshow/SpeakerPanel'
import { Timer } from '@/components/slideshow/Timer'
import { targetElement } from '@/components/slideshow/usePresenterWindow'
import type { Blank } from '@/components/slideshow/useSlideshowKeys'
import { SlideTextLayer } from '@/components/SlideTextLayer'
import type { Slide } from '@/lib/pptx'
import type { TextBox } from '@/lib/textBoxes'
import { useSlideRender } from '@/lib/useSlideRender'
import { animationStepCount } from '@/renderer/render-canvas.js'

/** Height of the bar at the top, in CSS pixels. */
const BAR_H = 56
const GAP = 16

interface Props {
  /** The presenter window this is rendered into. */
  win: Window
  slides: Slide[]
  index: number
  step: number
  /** The next slide the show will go to (hidden slides are skipped), or -1 at the end. */
  nextIndex: number
  startedAt: number
  blank: Blank
  help: boolean
  next: () => void
  prev: () => void
  exit: () => void
  /** A link on the slide was opened (the slideshow window may leave full screen for it). */
  onLinkOpened: () => void
}

/** The size of a window's viewport, kept up to date as it is resized. */
function useWindowSize(win: Window) {
  const [size, setSize] = useState({ w: win.innerWidth, h: win.innerHeight })
  useEffect(() => {
    const onResize = () => setSize({ w: win.innerWidth, h: win.innerHeight })
    onResize()
    win.addEventListener('resize', onResize)
    return () => win.removeEventListener('resize', onResize)
  }, [win])
  return size
}

/**
 * The speaker view in the presenter window: the current slide at its current build, the next
 * slide, the notes, the timer and buttons to move on, back or end the show. It shares the
 * slideshow's state, so moving in either window moves both. The keys and the wheel are handled
 * by the slideshow (useSlideshowKeys, useSlideshowWheel), which listens in this window too.
 */
export function SpeakerWindow({ win, slides, index, step, nextIndex, startedAt, blank, help, next, prev, exit, onLinkOpened }: Props) {
  const size = useWindowSize(win)
  const dpr = win.devicePixelRatio || 1
  const slide = slides[index]
  const nextSlide = nextIndex >= 0 ? slides[nextIndex] : undefined
  const steps = animationStepCount(slide)

  // The current slide takes about 60 % of the width; the next slide and the notes the rest.
  const mainW = Math.max(200, size.w * 0.6 - GAP * 1.5)
  const mainH = Math.max(120, size.h - BAR_H - GAP * 2)
  const scale = Math.min(mainW / slide.width, mainH / slide.height)
  const stageW = slide.width * scale
  const stageH = slide.height * scale
  const sideW = Math.max(160, size.w - mainW - GAP * 3)

  const canvasRef = useRef<HTMLCanvasElement>(null)
  const [text, setText] = useState<{ slide: Slide; step: number; scale: number; boxes: TextBox[] | null } | null>(null)
  const boxes = text && text.slide === slide && text.step === step && text.scale === scale ? text.boxes : null
  useSlideRender(canvasRef, slide, scale, dpr, {
    cache: true,
    step,
    invert: false,
    onText: (b) => setText({ slide, step, scale, boxes: b }),
  })

  const stop = (e: MouseEvent) => e.stopPropagation()
  const isLink = (e: MouseEvent) => !!targetElement(e.target)?.closest('a[href]')
  const onSlideClick = (e: MouseEvent) => {
    if (isLink(e)) onLinkOpened()
    else next()
  }

  const button = 'rounded border border-white/25 px-3 py-1 text-sm text-white/90 hover:bg-white/10'

  return (
    // React passes events from a portal on to its parents, the slideshow among them, whose
    // click handler would move on a second time; they stop here.
    <main
      className="fixed inset-0 flex select-none flex-col bg-zinc-950 text-white"
      aria-label="Speaker view"
      data-speaker-window
      onClick={stop}
      onAuxClick={stop}
      onContextMenu={stop}
    >
      <div className="flex shrink-0 items-center gap-4 border-b border-white/10 px-4" style={{ height: BAR_H }}>
        <span className="text-2xl font-medium" aria-label="Elapsed time"><Timer start={startedAt} /></span>
        <span className="text-sm text-white/70" data-speaker-position>
          Slide {index + 1} of {slides.length}{slide.hidden && ' (hidden)'}
          {steps > 0 && <span className="ml-2 text-white/50">build {step} of {steps}</span>}
        </span>
        {blank && (
          <span className="rounded bg-white/15 px-2 py-0.5 text-xs" role="status">
            Audience sees a {blank} screen
          </span>
        )}
        <span className="ml-auto flex gap-2">
          <button type="button" className={button} onClick={prev}>Previous</button>
          <button type="button" className={button} onClick={next}>Next</button>
          <button type="button" className={button} onClick={exit}>End show</button>
        </span>
      </div>

      <div className="flex min-h-0 flex-1 gap-4 p-4">
        <div className="flex shrink-0 items-start justify-center" style={{ width: mainW }}>
          <div
            className="relative cursor-pointer overflow-hidden"
            style={{ width: stageW, height: stageH }}
            onClick={onSlideClick}
            onAuxClick={(e) => { if (isLink(e)) onLinkOpened() }}
            onContextMenu={(e) => { e.preventDefault(); prev() }}
            role="presentation"
          >
            <canvas
              ref={canvasRef}
              aria-label={`Current: slide ${index + 1}${slide.hidden ? ' (hidden)' : ''}`}
              data-step={step}
              className="absolute left-0 top-0"
              style={{ width: stageW, height: stageH }}
            />
            <SlideTextLayer slide={slide} zoom={scale} boxes={boxes} linksOnly />
          </div>
        </div>

        <div className="flex min-w-0 flex-1 flex-col gap-3" style={{ maxWidth: sideW }}>
          <div>
            <p className="mb-1 text-xs uppercase tracking-wide text-white/50">Next</p>
            {nextSlide
              ? <NextSlide slide={nextSlide} number={nextIndex + 1} width={Math.round(Math.min(sideW, 480))} dpr={dpr} />
              : <p className="text-sm text-white/60">End of slideshow</p>}
          </div>
          {/* data-own-wheel: the wheel scrolls the notes rather than changing slide (useSlideshowWheel).
              Keyed by slide, so each slide's notes start at the top. */}
          <div key={index} className="min-h-0 flex-1 overflow-auto" data-own-wheel data-speaker-notes>
            <p className="mb-1 text-xs uppercase tracking-wide text-white/50">Notes</p>
            <p className="whitespace-pre-wrap text-xl leading-snug">{slide.notes || <span className="text-white/40">No notes for this slide.</span>}</p>
          </div>
        </div>
      </div>

      {help && <HelpOverlay />}
    </main>
  )
}
