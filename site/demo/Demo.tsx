import { useCallback, useEffect, useRef, useState, type DragEvent, type KeyboardEvent } from 'react'
import { SlideCanvas, SlidePreview } from '@/components/SlideCanvas'
import { Button, buttonVariants } from '@/components/ui/button'
import { ChevronRightIcon, MoonIcon, SunIcon } from '@/components/ui/icons'
import { loadPptx, type Slide } from '@/lib/pptx'
import { setTheme, useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import sampleUrl from '../../store/sample/Quarterly Business Review.pptx?url'

const SAMPLE_NAME = 'Quarterly Business Review.pptx'
const MAX_MB = 60
const ACCEPT = '.pptx,.pptm,.ppsx,.ppsm,.potx,.potm'

interface Deck {
  name: string
  slides: Slide[]
}

/** The real renderer on the page: a sample deck, or a presentation the visitor picks. */
export default function Demo() {
  const [deck, setDeck] = useState<Deck | null>(null)
  const [index, setIndex] = useState(0)
  const [status, setStatus] = useState('Opening the sample deck…')
  const [width, setWidth] = useState(0)
  const [dragging, setDragging] = useState(false)
  const busy = useRef(false)
  const stage = useRef<HTMLDivElement>(null)
  const strip = useRef<HTMLDivElement>(null)
  const { dark } = useTheme()

  /** Reads one presentation at a time (the parser keeps shared state). */
  const open = useCallback(async (name: string, read: () => Promise<ArrayBuffer>) => {
    if (busy.current) return
    busy.current = true
    setStatus(`Opening ${name}…`)
    try {
      const slides = await loadPptx(await read())
      setDeck({ name, slides })
      setIndex(0)
      setStatus('')
    } catch (err) {
      console.warn('[Opendeck] The demo could not open a file:', err)
      setStatus(`Could not open ${name}. It may be damaged or not a presentation.`)
    } finally {
      busy.current = false
    }
  }, [])

  useEffect(() => {
    void open(SAMPLE_NAME, async () => {
      const res = await fetch(sampleUrl)
      if (!res.ok) throw new Error(`The server answered ${res.status}`)
      return res.arrayBuffer()
    })
  }, [open])

  useEffect(() => {
    const el = stage.current
    if (!el) return
    const observer = new ResizeObserver(([entry]) => setWidth(Math.floor(entry.contentRect.width)))
    observer.observe(el)
    return () => observer.disconnect()
  }, [])

  // Keep the current thumbnail visible by scrolling the strip only, never the page.
  useEffect(() => {
    const row = strip.current
    const item = row?.children[index] as HTMLElement | undefined
    if (!row || !item) return
    const delta = item.getBoundingClientRect().left - row.getBoundingClientRect().left
    row.scrollTo({ left: row.scrollLeft + delta - (row.clientWidth - item.clientWidth) / 2 })
  }, [index, deck])

  const openFile = (file: File | undefined) => {
    if (!file) return
    if (/\.pdf$/i.test(file.name)) return setStatus('The demo opens presentations only. For PDF files, use the web app.')
    if (file.size > MAX_MB * 1024 * 1024) return setStatus(`The demo takes files up to ${MAX_MB} MB. Use the web app for larger ones.`)
    void open(file.name, () => file.arrayBuffer())
  }

  const count = deck?.slides.length ?? 0
  const go = (to: number) => setIndex(Math.max(0, Math.min(count - 1, to)))
  const onKeyDown = (e: KeyboardEvent) => {
    if (e.key === 'ArrowRight' || e.key === 'ArrowDown') go(index + 1)
    else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') go(index - 1)
    else return
    e.preventDefault()
  }
  const onDrop = (e: DragEvent) => {
    e.preventDefault()
    setDragging(false)
    openFile(e.dataTransfer.files[0])
  }

  const slide = deck?.slides[index]
  // As large as the stage allows, but no taller than most of the window.
  const zoom = slide && width ? Math.min(width / slide.width, (window.innerHeight * 0.65) / slide.height) : 0

  return (
    <div
      data-demo
      onKeyDown={onKeyDown}
      onDragOver={(e) => { e.preventDefault(); setDragging(true) }}
      onDragLeave={(e) => { if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setDragging(false) }}
      onDrop={onDrop}
      className={cn(dragging && 'outline-2 -outline-offset-2 outline-primary')}
    >
      <div className="flex flex-wrap items-center gap-2 border-b bg-muted px-3 py-2">
        <p className="mr-auto min-w-0 basis-full truncate text-sm font-medium sm:basis-0 sm:grow">{deck?.name ?? 'Opendeck'}</p>
        <div className="flex items-center gap-1">
          <Button variant="ghost" size="icon" aria-label="Previous slide" onClick={() => go(index - 1)} disabled={index <= 0}>
            <ChevronRightIcon className="rotate-180" />
          </Button>
          <span className="min-w-12 text-center text-sm tabular-nums">{count ? index + 1 : 0} / {count}</span>
          <Button variant="ghost" size="icon" aria-label="Next slide" onClick={() => go(index + 1)} disabled={index >= count - 1}>
            <ChevronRightIcon />
          </Button>
        </div>
        <Button variant="ghost" size="icon" aria-label={dark ? 'Switch to light mode' : 'Switch to dark mode'} onClick={() => setTheme(dark ? 'light' : 'dark')}>
          {dark ? <SunIcon /> : <MoonIcon />}
        </Button>
        <label className={cn(buttonVariants({ variant: 'outline' }), 'cursor-pointer focus-within:ring-3 focus-within:ring-ring/50')}>
          Open your own .pptx
          <input
            type="file"
            accept={ACCEPT}
            className="sr-only"
            onChange={(e) => { openFile(e.target.files?.[0]); e.target.value = '' }}
          />
        </label>
      </div>

      <div className="bg-muted/40 p-3 sm:p-6">
        <div ref={stage} tabIndex={0} aria-label="Demo slide. Use the arrow keys to change slides." className="grid min-h-48 place-items-center rounded-sm outline-none focus-visible:ring-3 focus-visible:ring-ring/50">
          {slide && zoom > 0 && <SlideCanvas slide={slide} zoom={zoom} />}
        </div>
      </div>

      {deck && (
        <div ref={strip} className="flex gap-3 overflow-x-auto border-t p-3">
          {deck.slides.map((s, i) => (
            <button
              key={`${deck.name}-${i}`}
              type="button"
              onClick={() => go(i)}
              aria-label={`Slide ${i + 1}`}
              aria-current={i === index}
              className={cn('shrink-0 rounded-sm outline-offset-2', i === index && 'outline-2 outline-primary', s.hidden && 'opacity-40')}
            >
              <SlidePreview slide={s} width={112} />
            </button>
          ))}
        </div>
      )}

      <p role="status" className={cn('border-t px-4 py-2 text-sm', !status && 'text-muted-foreground')}>
        {status || 'Drop a presentation here. It is read on your device and not uploaded or saved.'}
      </p>
    </div>
  )
}
