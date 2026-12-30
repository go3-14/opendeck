import { useEffect, useRef, useState } from 'react'
import { Tip } from '@/components/Tip'
import { Button } from '@/components/ui/button'
import { MonitorIcon, MoonIcon, SunIcon } from '@/components/ui/icons'
import { Separator } from '@/components/ui/separator'
import type { RecentEntry } from '@/lib/recent'
import { nextTheme, setTheme, useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { useWordEditor, useWordLayingOut, useWordOutline, useWordStatus, useWordZoom } from '@/word/editor'
import { WordMenu } from '@/word/WordMenu'
import type { SaveState, WordFile } from '@/word/useWordFile'
import { useWordShortcuts } from '@/word/useWordShortcuts'

export interface WordHeaderProps {
  filename: string
  /** The file exactly as it was opened, for "Download original". */
  original: { bytes: ArrayBuffer; name: string } | null
  outlineOpen: boolean
  onToggleOutline: () => void
  searchOpen: boolean
  onToggleSearch: () => void
  recent: RecentEntry[]
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onNewWord: () => void
  onOpenSettings: () => void
  onPrint: () => void
  editing: boolean
  /** The file asks not to be edited, so it opens for reading only. */
  locked: boolean
  canEdit: boolean
  onEdit: () => void
  onDone: () => void
  file: WordFile
}

const SAVE_TEXT: Record<SaveState, string> = { unchanged: '', changed: 'Not saved', saving: 'Saving…', saved: 'Saved' }

/** The toolbar above an open Word document. */
export function WordHeader({
  filename, original, outlineOpen, onToggleOutline, searchOpen, onToggleSearch, recent, onOpenRecent, onChooseFile, onNewWord, onOpenSettings, onPrint,
  editing, locked, canEdit, onEdit, onDone, file,
}: WordHeaderProps) {
  const themeState = useTheme()
  const zoom = useWordZoom()
  // Documents open at 100%, or smaller when the window is narrow: a fit with an upper limit.
  const fitted = zoom.mode.type === 'fit' && zoom.mode.maxZoom !== 1
  const { pages, opening } = useWordStatus()
  const layingOut = useWordLayingOut()
  const unsaved = file.state === 'changed' || file.state === 'saving'
  const [jumping, setJumping] = useState(false)
  const settled = opening || layingOut ? null : pages
  const editor = useWordEditor()
  const page = useViewportPage(editor, [pages, zoom.zoom])
  const [said, setSaid] = useState('')
  useEffect(() => {
    if (settled === null) return
    const timer = window.setTimeout(() => setSaid(`Page ${page} of ${settled}`), 800)
    return () => window.clearTimeout(timer)
  }, [page, settled])
  // A document without headings has no outline to show, so the button is off and T does nothing.
  const { isEmpty: noHeadings } = useWordOutline()
  const showOutline = outlineOpen && !noHeadings

  useWordShortcuts({
    zoomIn: zoom.zoomIn,
    zoomOut: zoom.zoomOut,
    fitWidth: zoom.fitToWidth,
    toggleOutline: () => { if (!noHeadings) onToggleOutline() },
    search: () => {
      const field = document.querySelector<HTMLInputElement>('[role=search] input')
      if (!field) return onToggleSearch()
      field.focus()
      field.select()
    },
    goToPage: () => setJumping(true),
  })

  return (
    // Below 1100 px the name keeps at least 80 px and the actions wrap onto a second line.
    // As the window narrows, the controls hide in this order: theme (below 680 px), Fit width
    // (below 580), the zoom buttons (below 480), the page counter (below 400). Their keyboard
    // shortcuts keep working.
    <header data-word-region="header" className="flex min-h-12 shrink-0 items-center gap-2 border-b px-4 max-[1099px]:flex-wrap max-[1099px]:py-1.5">
      {/* aria-disabled, not disabled: a disabled button gets no hover or focus, so its reason could not show. */}
      <Tip label={noHeadings ? 'This document has no headings' : 'Show or hide the outline (T)'}>
        <Button
          variant={showOutline ? 'secondary' : 'ghost'}
          size="sm"
          aria-pressed={showOutline}
          aria-disabled={noHeadings || undefined}
          className="aria-disabled:opacity-50"
          onClick={noHeadings ? undefined : onToggleOutline}
        >
          Outline
        </Button>
      </Tip>
      <span className="min-w-0 truncate text-sm font-medium max-[1099px]:min-w-20 max-[1099px]:flex-1">{filename}</span>
      <span role="status" data-save-state={file.state} className="shrink-0 text-sm text-muted-foreground max-[1099px]:shrink">
        {file.state === 'saved' && file.downloaded ? 'Saved a copy to your downloads' : SAVE_TEXT[file.state]}
        {locked && file.state === 'unchanged' && 'Locked against editing'}
      </span>
      {/* Says the page once the view has rested on it, not at every scroll step. */}
      <span role="status" className="sr-only">{said}</span>
      <div className="ml-auto flex items-center gap-1 max-[1099px]:flex-wrap max-[1099px]:justify-end">
        <PageNumber
          className="max-[399px]:hidden"
          page={page}
          pages={pages}
          settled={settled}
          jumping={jumping}
          setJumping={setJumping}
          goTo={(n) => {
            // A page that is not laid out yet is scrolled to by the library once it is.
            editor?.scrollToPage(Math.max(1, settled === null ? n : Math.min(settled, n)))
          }}
        />
        <Separator orientation="vertical" className="mx-2 h-5 max-[479px]:hidden" />
        <Tip label="Zoom out (−)">
          <Button variant="ghost" size="sm" aria-label="Zoom out" disabled={!zoom.canZoomOut} className="max-[479px]:hidden" onClick={zoom.zoomOut}>
            −
          </Button>
        </Tip>
        <span className="min-w-12 text-center text-sm tabular-nums max-[479px]:hidden">{Math.round(zoom.zoom * 100)}%</span>
        <Tip label="Zoom in (+)">
          <Button variant="ghost" size="sm" aria-label="Zoom in" disabled={!zoom.canZoomIn} className="max-[479px]:hidden" onClick={zoom.zoomIn}>
            +
          </Button>
        </Tip>
        <Tip label="Fit page width (0)">
          <Button variant={fitted ? 'secondary' : 'ghost'} size="sm" aria-pressed={fitted} className="max-[579px]:hidden" onClick={zoom.fitToWidth}>
            Fit width
          </Button>
        </Tip>
        <Separator orientation="vertical" className="mx-2 h-5 max-[579px]:hidden" />
        <Tip label="Search (Ctrl+F)">
          <Button variant={searchOpen ? 'secondary' : 'ghost'} size="sm" aria-pressed={searchOpen} onClick={onToggleSearch}>
            Search
          </Button>
        </Tip>
        <Tip label={`Theme: ${themeState.theme === 'auto' ? 'follows your system' : themeState.theme} (click to change)`}>
          <Button variant="ghost" size="icon-sm" aria-label={`Theme: ${themeState.theme}`} className="max-[679px]:hidden" onClick={() => setTheme(nextTheme(themeState.theme))}>
            {themeState.theme === 'auto' ? <MonitorIcon /> : themeState.theme === 'dark' ? <MoonIcon /> : <SunIcon />}
          </Button>
        </Tip>
        {editing && <Button variant="outline" size="sm" onClick={onDone}>Done</Button>}
        {!editing && !locked && (
          <Button variant={unsaved ? 'outline' : 'default'} size="sm" disabled={!canEdit} onClick={onEdit}>Edit</Button>
        )}
        {(editing || unsaved) && (
          <Tip label="Save (Ctrl+S)">
            <Button size="sm" disabled={file.state !== 'changed'} onClick={() => void file.save()}>Save</Button>
          </Tip>
        )}
        <WordMenu
          onSaveAs={editing || file.revision > 0 ? () => void file.saveAs() : null}
          original={original}
          recent={recent}
          onOpenRecent={onOpenRecent}
          onChooseFile={onChooseFile}
          onNewWord={onNewWord}
          onOpenSettings={onOpenSettings}
          onPrint={onPrint}
        />
      </div>
    </header>
  )
}

/**
 * The page in the middle of the window. The library's own page is the caret's, which does not
 * move while the document scrolls, so the counter follows the scroll itself.
 */
function useViewportPage(editor: ReturnType<typeof useWordEditor>, deps: unknown[]): number {
  const [page, setPage] = useState(1)
  useEffect(() => {
    if (!editor) return
    let frame = 0
    const update = () => {
      frame = 0
      setPage(editor.getCurrentPage('viewport'))
    }
    update()
    // Scroll events do not bubble, so listen in the capture phase on the document.
    const onScroll = () => { if (!frame) frame = requestAnimationFrame(update) }
    document.addEventListener('scroll', onScroll, true)
    return () => {
      document.removeEventListener('scroll', onScroll, true)
      if (frame) cancelAnimationFrame(frame)
    }
  }, [editor, ...deps])
  return page
}

interface PageNumberProps {
  page: number
  pages: number
  settled: number | null
  jumping: boolean
  setJumping: (jumping: boolean) => void
  goTo: (page: number) => void
  /** Hides the counter button on narrow windows; the field still shows when Ctrl+G opens it. */
  className?: string
}

/** The "3 / 12" counter. Clicking it (or Ctrl+G) turns it into a page number field. */
function PageNumber({ page, pages, settled, jumping, setJumping, goTo, className }: PageNumberProps) {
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

  const current = Math.max(1, page)
  const total = settled === null ? '…' : settled
  if (!jumping) {
    return (
      <Tip label="Go to page (Ctrl+G)">
        <Button
          ref={buttonRef}
          variant="ghost"
          size="sm"
          className={cn('min-w-14 tabular-nums font-normal', className)}
          aria-label={`Go to page, now ${current} of ${total}`}
          onClick={() => setJumping(true)}
        >
          {current} / {total}
        </Button>
      </Tip>
    )
  }
  return (
    <PageNumberField
      current={current}
      total={total}
      pages={pages}
      onDone={(n) => {
        // Enter or Escape: close and give the keyboard back to the counter.
        if (n !== null) goTo(n)
        refocus.current = true
        setJumping(false)
      }}
      onBlur={() => setJumping(false)}
    />
  )
}

/** The number field: starts with the current page, selected, so typing replaces it. */
function PageNumberField({
  current, total, pages, onDone, onBlur,
}: { current: number; total: number | string; pages: number; onDone: (n: number | null) => void; onBlur: () => void }) {
  const [value, setValue] = useState(String(current))
  return (
    <span className="flex items-center gap-1 text-sm tabular-nums">
      <input
        type="text"
        inputMode="numeric"
        autoComplete="off"
        autoFocus
        aria-label={`Page number, 1 to ${Math.max(1, pages)}`}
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
      <span aria-hidden="true">/ {total}</span>
    </span>
  )
}
