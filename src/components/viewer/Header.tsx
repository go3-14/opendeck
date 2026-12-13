import type { ReactNode } from 'react'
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
export function Header({ filename, notice, index, count, go, showThumbs, onToggleThumbs, zoom, searchOpen, onToggleSearch, onPresent, menu }: Props) {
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
        <span className="min-w-14 text-center text-sm tabular-nums">
          {index + 1} / {count}
        </span>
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
