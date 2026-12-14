import { useEffect, useRef, useState, type ReactNode } from 'react'
import { Tip } from '@/components/Tip'
import { Button } from '@/components/ui/button'
import { MonitorIcon, MoonIcon, SunIcon } from '@/components/ui/icons'
import { Separator } from '@/components/ui/separator'
import { ZOOM_STEP, type ZoomState } from '@/hooks/useZoom'
import { nextTheme, setTheme, useTheme } from '@/lib/theme'

interface Props {
  filename: string
  notice: string | null
  index: number
  count: number
  go: (index: number) => void
  /** True while the slide counter is a number field (click it, or Ctrl+G). */
  jumping: boolean
  setJumping: (jumping: boolean) => void
  showThumbs: boolean
  onToggleThumbs: () => void
  zoom: ZoomState
  searchOpen: boolean
  onToggleSearch: () => void
  onPresent: () => void
  /** The More menu, at the right end. */
  menu: ReactNode
}

/** The toolbar above the open document. */
export function Header({ filename, notice, index, count, go, jumping, setJumping, showThumbs, onToggleThumbs, zoom, searchOpen, onToggleSearch, onPresent, menu }: Props) {
  const themeState = useTheme()
  return (
    <header className="flex h-12 shrink-0 items-center gap-2 border-b px-4">
      <Tip label="Show or hide slides (T)">
        <Button variant={showThumbs ? 'secondary' : 'ghost'} size="sm" onClick={onToggleThumbs}>
          Slides
        </Button>
      </Tip>
      <span className="min-w-0 truncate text-sm font-medium">{filename}</span>
      <span className="shrink-0 text-xs text-muted-foreground" role="status">{notice}</span>
      <div className="ml-auto flex items-center gap-1">
        <Tip label="Previous slide (←)">
          <Button variant="ghost" size="sm" disabled={index === 0} onClick={() => go(index - 1)}>
            Prev
          </Button>
        </Tip>
        <SlideNumber index={index} count={count} go={go} jumping={jumping} setJumping={setJumping} />
        <Tip label="Next slide (→)">
          <Button variant="ghost" size="sm" disabled={index === count - 1} onClick={() => go(index + 1)}>
            Next
          </Button>
        </Tip>
        <Separator orientation="vertical" className="mx-2 h-5" />
        <Tip label="Zoom out (−)">
          <Button variant="ghost" size="sm" aria-label="Zoom out" onClick={() => zoom.changeZoom(-ZOOM_STEP)}>
            −
          </Button>
        </Tip>
        <span className="min-w-12 text-center text-sm tabular-nums">{Math.round(zoom.effectiveZoom * 100)}%</span>
        <Tip label="Zoom in (+)">
          <Button variant="ghost" size="sm" aria-label="Zoom in" onClick={() => zoom.changeZoom(ZOOM_STEP)}>
            +
          </Button>
        </Tip>
        <Tip label="Fit slide to window (0)">
          <Button variant={zoom.zoom === null ? 'secondary' : 'ghost'} size="sm" onClick={() => zoom.setZoom(null)}>
            Fit
          </Button>
        </Tip>
        <Separator orientation="vertical" className="mx-2 h-5" />
        <Tip label="Search slides (Ctrl+F)">
          <Button variant={searchOpen ? 'secondary' : 'ghost'} size="sm" onClick={onToggleSearch}>
            Search
          </Button>
        </Tip>
        <Tip label={`Theme: ${themeState.theme === 'auto' ? 'follows your system' : themeState.theme} (click to change)`}>
          <Button variant="ghost" size="icon-sm" aria-label={`Theme: ${themeState.theme}`} onClick={() => setTheme(nextTheme(themeState.theme))}>
            {themeState.theme === 'auto' ? <MonitorIcon /> : themeState.theme === 'dark' ? <MoonIcon /> : <SunIcon />}
          </Button>
        </Tip>
        <Tip label="Start slideshow (F5)">
          <Button variant="outline" size="sm" onClick={onPresent}>
            Present
          </Button>
        </Tip>
        {menu}
      </div>
    </header>
  )
}

/**
 * The "3 / 8" counter. Clicking it (or Ctrl+G) turns it into a number field:
 * Enter jumps to that slide (clamped to the deck), Escape or leaving the field cancels.
 */
function SlideNumber({ index, count, go, jumping, setJumping }: Pick<Props, 'index' | 'count' | 'go' | 'jumping' | 'setJumping'>) {
  const buttonRef = useRef<HTMLButtonElement>(null)
  // Focus goes back to the counter only when the field was closed from the keyboard.
  const refocus = useRef(false)

  useEffect(() => {
    if (jumping) refocus.current = false
    else if (refocus.current) {
      refocus.current = false
      buttonRef.current?.focus()
    }
  }, [jumping])

  const close = (fromKeyboard: boolean) => {
    // A blur that follows Enter or Escape (the field is removed) must not undo the refocus.
    if (fromKeyboard) refocus.current = true
    setJumping(false)
  }

  if (!jumping) {
    return (
      <Tip label="Go to slide (Ctrl+G)">
        <Button
          ref={buttonRef}
          variant="ghost"
          size="sm"
          className="min-w-14 tabular-nums font-normal"
          aria-label={`Go to slide, now ${index + 1} of ${count}`}
          onClick={() => setJumping(true)}
        >
          {index + 1} / {count}
        </Button>
      </Tip>
    )
  }
  return (
    <SlideNumberField
      index={index}
      count={count}
      onDone={(n) => {
        if (n !== null) go(Math.max(1, Math.min(count, n)) - 1)
        close(true)
      }}
      onBlur={() => close(false)}
    />
  )
}

/** The number field: starts with the current slide number, selected, so typing replaces it. */
function SlideNumberField({ index, count, onDone, onBlur }: { index: number; count: number; onDone: (n: number | null) => void; onBlur: () => void }) {
  const [value, setValue] = useState(String(index + 1))
  return (
    <span className="flex items-center gap-1 text-sm tabular-nums">
      <input
        type="text"
        inputMode="numeric"
        autoComplete="off"
        autoFocus
        aria-label={`Slide number, 1 to ${count}`}
        className="h-7 w-12 rounded-md border border-input bg-transparent px-1.5 text-center outline-none focus-visible:border-ring focus-visible:ring-3 focus-visible:ring-ring/50 dark:bg-input/30"
        value={value}
        onFocus={(e) => e.currentTarget.select()}
        onChange={(e) => setValue(e.target.value.replace(/[^0-9]/g, ''))}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault()
            const n = parseInt(value, 10)
            onDone(Number.isFinite(n) ? n : null)
          } else if (e.key === 'Escape') {
            e.preventDefault()
            e.stopPropagation()
            onDone(null)
          }
        }}
        onBlur={onBlur}
      />
      <span aria-hidden="true">/ {count}</span>
    </span>
  )
}
