import { useCallback, useEffect, useRef, useState, type MouseEvent } from 'react'
import { createPortal } from 'react-dom'
import { HelpOverlay } from '@/components/slideshow/HelpOverlay'
import { Laser, usePointer } from '@/components/slideshow/Laser'
import { PenLayer, usePen } from '@/components/slideshow/PenLayer'
import { SlideGrid } from '@/components/slideshow/SlideGrid'
import { SpeakerPanel } from '@/components/slideshow/SpeakerPanel'
import { SpeakerWindow } from '@/components/slideshow/SpeakerWindow'
import { SlideTextLayer } from '@/components/SlideTextLayer'
import { nextShown, prevShown } from '@/components/slideshow/shownSlides'
import { targetElement, usePresenterWindow } from '@/components/slideshow/usePresenterWindow'
import { useSlideshowKeys, type Blank } from '@/components/slideshow/useSlideshowKeys'
import { useSlideshowWheel } from '@/components/slideshow/useSlideshowWheel'
import type { Slide } from '@/lib/pptx'
import type { TextBox } from '@/lib/textBoxes'
import { playTransition, prefersReducedMotion, snapshotCanvas } from '@/lib/transitions'
import { useSlideRender } from '@/lib/useSlideRender'
import { cn } from '@/lib/utils'
import { animationStepCount } from '@/renderer/render-canvas.js'

/**
 * How long after a link or the presenter window is opened a loss of full screen is put down
 * to the new tab or window (some browsers leave full screen when a page opens a pop-up).
 */
const LINK_GRACE_MS = 1500

interface Props {
  slides: Slide[]
  startIndex: number
  /** Called when the slideshow ends, with the slide that was showing. */
  onExit: (index: number) => void
}

export interface Position {
  index: number
  /** Number of animation clicks already played on this slide. */
  step: number
}

/**
 * Full-screen slideshow. Plays each slide's animation builds and transitions:
 * a click (or arrow / space / enter) reveals the next build, then moves on.
 * Also offers a speaker view, laser pointer and pen; each lives in its own file here.
 * The speaker view can move to a separate presenter window (usePresenterWindow), leaving
 * this window with only the slide, for a projector.
 */
export default function Presenter({ slides, startIndex, onExit }: Props) {
  const [pos, setPos] = useState<Position>({ index: startIndex, step: 0 })
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  const [blank, setBlank] = useState<Blank>(null)
  const [grid, setGrid] = useState(false)
  const [help, setHelp] = useState(false)
  const [speaker, setSpeaker] = useState(false)
  const [laser, setLaser] = useState(false)
  const [pen, setPen] = useState(false)
  // Kept here, not in the timer, so toggling the speaker view does not restart it.
  const [startedAt] = useState(() => Date.now())

  const canvasRef = useRef<HTMLCanvasElement>(null)
  const overlayRef = useRef<HTMLCanvasElement>(null) // snapshot of the outgoing slide
  const pendingTransition = useRef<Slide['transition']>(null)
  // Words painted on the slide; the links among them are clickable. Kept with the slide, build
  // step and scale they were painted at, so that while the next one is being drawn, the links
  // of the one before cannot be clicked.
  const [text, setText] = useState<{ slide: Slide; step: number; scale: number; boxes: TextBox[] | null } | null>(null)

  const posRef = useRef(pos)
  posRef.current = pos
  // Keep the latest onExit without re-running effects when the parent re-renders.
  const onExitRef = useRef(onExit)
  onExitRef.current = onExit
  const exit = useCallback(() => onExitRef.current(posRef.current.index), [])

  const slide = slides[pos.index]
  // Hidden slides are skipped (shownSlides.ts), so the preview shows the next shown one.
  const nextIndex = nextShown(slides, pos.index)
  const nextSlide = slides[nextIndex] as Slide | undefined
  // In speaker view the slide shares the screen with a side panel.
  // While the presenter window is open, this window shows only the slide: never the notes.
  const { presenter, blocked: presenterBlocked, open: openPresenter } = usePresenterWindow()
  const panel = speaker && !presenter
  const stage = panel ? { w: size.w * 0.64, h: size.h * 0.94 } : size
  const scale = Math.min(stage.w / slide.width, stage.h / slide.height)
  const stageW = slide.width * scale
  const stageH = slide.height * scale

  const boxes = text && text.slide === slide && text.step === pos.step && text.scale === scale ? text.boxes : null

  useSlideRender(canvasRef, slide, scale, undefined, {
    cache: true,
    step: pos.step,
    // A slideshow shows the slides as authored, whatever the app theme.
    invert: false,
    onText: (boxes) => setText({ slide, step: pos.step, scale, boxes }),
    onDrawn: () => {
      const t = pendingTransition.current
      pendingTransition.current = null
      if (t && canvasRef.current && overlayRef.current) playTransition(canvasRef.current, overlayRef.current, t)
    },
  })

  const goTo = useCallback((p: Position, animate = false) => {
    const target = slides[p.index]
    if (animate && target.transition && !prefersReducedMotion() && canvasRef.current && overlayRef.current) {
      // Snapshot what is on screen now; the transition plays once the new slide is drawn.
      snapshotCanvas(canvasRef.current, overlayRef.current)
      pendingTransition.current = target.transition
    } else {
      pendingTransition.current = null
    }
    posRef.current = p
    setPos(p)
  }, [slides])

  const next = useCallback(() => {
    const p = posRef.current
    if (p.step < animationStepCount(slides[p.index])) goTo({ index: p.index, step: p.step + 1 })
    else {
      const i = nextShown(slides, p.index)
      if (i >= 0) goTo({ index: i, step: 0 }, true)
    }
  }, [slides, goTo])

  const prev = useCallback(() => {
    const p = posRef.current
    if (p.step > 0) goTo({ index: p.index, step: p.step - 1 })
    // Going back lands on the finished state of the previous slide.
    else {
      const i = prevShown(slides, p.index)
      if (i >= 0) goTo({ index: i, step: animationStepCount(slides[i]) })
    }
  }, [slides, goTo])

  const jumpTo = useCallback((index: number) => {
    goTo({ index: Math.max(0, Math.min(slides.length - 1, index)), step: 0 })
  }, [slides.length, goTo])

  // When a link or the presenter window was last opened (Date.now()); see the full-screen effect below.
  const linkOpenedAt = useRef(0)
  const noteLinkOpened = useCallback(() => { linkOpenedAt.current = Date.now() }, [])

  const openPresenterWindow = useCallback(() => {
    linkOpenedAt.current = Date.now()
    // The notes move to the new window; they do not come back here when it is closed.
    setSpeaker(false)
    openPresenter()
  }, [openPresenter])
  // S shows or hides the notes beside the slide; with the presenter window open, it brings that window forward.
  const toggleSpeaker = useCallback(() => {
    if (presenter) presenter.win.focus()
    else setSpeaker((v) => !v)
  }, [presenter])

  // Enter full screen, and leave the slideshow when the user leaves full screen (Esc).
  // The browser also drops full screen when a link opens a new tab in front of this one;
  // the slideshow then stays, window-sized, and the next click on it returns to full screen.
  useEffect(() => {
    const onFullscreenChange = () => {
      if (document.fullscreenElement) return
      if (document.hidden || Date.now() - linkOpenedAt.current < LINK_GRACE_MS) return
      exit()
    }
    document.addEventListener('fullscreenchange', onFullscreenChange)
    void document.documentElement.requestFullscreen?.().catch(() => {
      // Full screen can be refused (for example inside an embedded pane);
      // the slideshow still works as a window-sized overlay.
    })
    return () => {
      document.removeEventListener('fullscreenchange', onFullscreenChange)
      if (document.fullscreenElement) void document.exitFullscreen()
    }
  }, [exit])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  const { laserRef, cursorHidden } = usePointer()
  const { penRef, clearPen } = usePen([pos.index, stageW, stageH])

  const { typed } = useSlideshowKeys(
    { blank, setBlank, grid, setGrid, help, setHelp, toggleSpeaker, openPresenterWindow, pen, setPen, laser, setLaser },
    { slides, next, prev, jumpTo, goTo, clearPen, exit },
    presenter?.win.document ?? null,
  )
  useSlideshowWheel(!!(blank || grid || help), next, prev, presenter?.win.document ?? null)

  const isLink = (e: MouseEvent) => !!targetElement(e.target)?.closest('a[href]')

  const onClick = (e: MouseEvent) => {
    // A click on a link opens it (in a new tab) and stays on this slide.
    if (isLink(e)) {
      linkOpenedAt.current = Date.now()
      return
    }
    linkOpenedAt.current = 0 // back on the slideshow: leaving full screen now ends it again
    // Full screen needs a user gesture; a slideshow that started on its own gets it from the first click.
    if (!document.fullscreenElement && document.fullscreenEnabled) {
      void document.documentElement.requestFullscreen?.().catch(() => undefined)
      // With the presenter window open, this window was likely just moved to the projector:
      // the click that makes it full screen again does not also move the show on.
      if (presenter) return
    }
    if (blank) setBlank(null)
    else if (!grid && !pen) next()
  }

  const hideCursor = laser || (cursorHidden && !grid && !pen)

  return (
    <div
      className={cn('fixed inset-0 z-50 flex items-center justify-center bg-black', hideCursor ? 'cursor-none' : pen ? 'cursor-crosshair' : 'cursor-pointer')}
      onClick={onClick}
      onAuxClick={(e) => { if (isLink(e)) linkOpenedAt.current = Date.now() }}
      onContextMenu={(e) => { e.preventDefault(); prev() }}
      role="presentation"
    >
      <div className={cn('flex items-center justify-center', panel ? 'w-[66%]' : 'w-full')} style={{ height: '100%' }}>
        <div className="relative overflow-hidden" style={{ width: stageW, height: stageH }}>
          <canvas ref={canvasRef} aria-label={`Slide ${pos.index + 1}${slide.hidden ? ' (hidden)' : ''}`} className="absolute left-0 top-0" style={{ width: stageW, height: stageH }} />
          <canvas ref={overlayRef} aria-hidden className="pointer-events-none absolute left-0 top-0 opacity-0" style={{ width: stageW, height: stageH }} />
          <SlideTextLayer slide={slide} zoom={scale} boxes={boxes} linksOnly />
          <PenLayer penRef={penRef} active={pen} width={stageW} height={stageH} />
        </div>
      </div>

      {panel && (
        <SpeakerPanel
          index={pos.index} count={slides.length} slide={slide} nextSlide={nextSlide} nextIndex={nextIndex}
          screenWidth={size.w} startedAt={startedAt} onOpenWindow={openPresenterWindow}
        />
      )}

      {blank && <div className={cn('absolute inset-0 z-20', blank === 'black' ? 'bg-black' : 'bg-white')} />}

      {laser && <Laser laserRef={laserRef} />}

      {!panel && (
        <span className="pointer-events-none absolute bottom-3 right-4 text-xs text-white/40">
          {pos.index + 1} / {slides.length}{slide.hidden && ' (hidden)'}
        </span>
      )}
      {typed && (
        <span className="pointer-events-none absolute bottom-3 left-4 z-30 rounded bg-white/15 px-2 py-1 text-sm text-white">
          Go to slide {typed}
        </span>
      )}

      {grid && <SlideGrid slides={slides} current={pos.index} onSelect={(i) => { jumpTo(i); setGrid(false) }} />}

      {/* Help goes to the presenter window when there is one, so the audience does not see it. */}
      {help && !presenter && <HelpOverlay />}

      {presenterBlocked && (
        <span className="pointer-events-none absolute left-1/2 top-4 z-30 -translate-x-1/2 rounded bg-black/80 px-3 py-2 text-sm text-white" role="status">
          The browser blocked the presenter window. Allow pop-ups for this page, then press O again.
        </span>
      )}

      {presenter && createPortal(
        <SpeakerWindow
          win={presenter.win} slides={slides} index={pos.index} step={pos.step} nextIndex={nextIndex}
          startedAt={startedAt} blank={blank} help={help} next={next} prev={prev} exit={exit} onLinkOpened={noteLinkOpened}
        />,
        presenter.root,
      )}
    </div>
  )
}
