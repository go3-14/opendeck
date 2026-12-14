import { useEffect, useRef, useState } from 'react'
import type { PrintPage } from '@/components/PrintPages'
import { baseName, mimeFor, saveBlob } from '@/lib/download'
import { isPdfPage } from '@/lib/pdf'
import { exportPdf } from '@/lib/pdfExport'
import { exportSlidesAsZip, type Slide } from '@/lib/pptx'
import { slideToJpeg, slideToPng } from '@/lib/slideImage'
import { isTextLoaded, loadText, outline, slideText, toMarkdown } from '@/lib/slideText'

interface Options {
  slides: Slide[]
  index: number
  filename: string
  original: { bytes: ArrayBuffer; name: string } | null
  setError: (message: string) => void
  showNotice: (message: string | null, forMs?: number) => void
}

/** The slides that print and export: hidden slides are left out, as PowerPoint does. */
const visibleSlides = (slides: Slide[]) => slides.filter((s) => !s.hidden)

const ALL_HIDDEN = 'Every slide is hidden, so there is nothing to print or export'

/** Copy, print, download and export actions for the open document. */
export function useExports({ slides, index, filename, original, setError, showNotice }: Options) {
  const [exporting, setExporting] = useState<string | null>(null)
  const [exportingPdf, setExportingPdf] = useState<string | null>(null)
  const [printPages, setPrintPages] = useState<PrintPage[] | null>(null)

  // False once the document is closed or replaced. Work still running then (print,
  // export, copy) stops quietly: its pages may already be freed, and an error about
  // them must not show over the next document.
  const mounted = useRef(true)
  const fail = (message: string) => { if (mounted.current) setError(message) }

  /** Reads the text of `of` (a PDF's pages are read on first use), with a progress notice. */
  const readText = async (of: Slide[]) => {
    if (isTextLoaded(of)) return
    await loadText(of, (done, total) => showNotice(`Reading text ${done}/${total}…`, 0))
    showNotice(null)
  }

  // ── Copy ──────────────────────────────────────────────────────────────────
  const copyImage = async () => {
    try {
      const blob = await slideToPng(slides[index])
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })])
      showNotice('Slide copied as an image')
    } catch (err) {
      fail(`Could not copy the slide: ${err instanceof Error ? err.message : err}`)
    }
  }

  const copyText = async (what: 'slide' | 'all') => {
    try {
      const slide = slides[index]
      await readText(what === 'all' ? slides : [slide])
      if (!mounted.current) return
      const text = what === 'all' ? outline(slides) : [slideText(slide), slide.notes].filter(Boolean).join('\n\n')
      await navigator.clipboard.writeText(text || '')
      showNotice(text ? (what === 'all' ? 'Text of all slides copied' : 'Slide text copied') : 'This slide has no text')
    } catch (err) {
      fail(`Could not copy the text: ${err instanceof Error ? err.message : err}`)
    }
  }

  // ── Print ─────────────────────────────────────────────────────────────────
  // Printing / Save as PDF: render every visible slide, show them as pages, then open
  // the print dialog. With notes, each page also shows the slide's speaker notes.
  // The images are Blob URLs (a whole deck of data URLs would be held as huge strings);
  // they are revoked once printing ends (afterprint), or if the document closes first.
  // True from the start of preparing the pages until printing ends, so a second Print
  // (a repeated Ctrl+P) does not open a second dialog.
  const printing = useRef(false)
  const printDeck = async (withNotes = false) => {
    if (printing.current) return
    const visible = slides.map((slide, i) => ({ slide, number: i + 1 })).filter(({ slide }) => !slide.hidden)
    if (!visible.length) { setError(ALL_HIDDEN); return }
    printing.current = true
    const pages: PrintPage[] = []
    try {
      for (const [k, { slide, number }] of visible.entries()) {
        if (!mounted.current) throw new Error('the document was closed')
        showNotice(`Preparing pages ${k + 1}/${visible.length}…`, 0)
        const notes = withNotes ? slide.notes?.trim() : ''
        pages.push({
          src: URL.createObjectURL(await slideToJpeg(slide)),
          number,
          portrait: slide.height > slide.width,
          ...(notes ? { notes } : {}),
        })
        await new Promise((r) => setTimeout(r, 0))
      }
      if (!mounted.current) throw new Error('the document was closed')
      showNotice(null)
      setPrintPages(pages)
    } catch (err) {
      for (const p of pages) URL.revokeObjectURL(p.src)
      printing.current = false
      showNotice(null)
      fail(`Could not prepare the pages: ${err instanceof Error ? err.message : err}`)
    }
  }
  // The Blob URLs on show, revoked when printing ends or the document closes.
  const printUrls = useRef<string[]>([])
  const revokePrintUrls = () => {
    for (const url of printUrls.current) URL.revokeObjectURL(url)
    printUrls.current = []
  }
  useEffect(() => {
    mounted.current = true
    return () => {
      mounted.current = false
      revokePrintUrls()
    }
  }, [])
  useEffect(() => {
    if (!printPages) return
    printUrls.current = printPages.map((p) => p.src)
    const finish = () => {
      revokePrintUrls()
      printing.current = false
      setPrintPages(null)
    }
    window.addEventListener('afterprint', finish, { once: true })
    void (async () => {
      const images = Array.from(document.querySelectorAll<HTMLImageElement>('.print-pages img'))
      await Promise.all(images.map((img) => img.decode().catch(() => undefined)))
      window.print()
    })()
    return () => window.removeEventListener('afterprint', finish)
  }, [printPages])

  // ── Download and export ───────────────────────────────────────────────────
  const exportAll = async () => {
    setExporting('Exporting…')
    try {
      await exportSlidesAsZip(slides, filename, (done, total) => setExporting(`Exporting ${done}/${total}`))
    } catch (err) {
      fail(`Export failed: ${err instanceof Error ? err.message : err}`)
    } finally {
      setExporting(null)
    }
  }

  const downloadOriginal = () => {
    if (!original) return
    saveBlob(new Blob([original.bytes], { type: mimeFor(original.name) }), original.name)
  }

  const exportPdfFile = async () => {
    setExportingPdf('Exporting PDF…')
    try {
      const visible = visibleSlides(slides)
      if (!visible.length) throw new Error(ALL_HIDDEN)
      await exportPdf(visible, filename, (done, total) => setExportingPdf(`Exporting PDF ${done}/${total}`))
    } catch (err) {
      fail(`PDF export failed: ${err instanceof Error ? err.message : err}`)
    } finally {
      setExportingPdf(null)
    }
  }

  // Slide text and notes as a Markdown file, hidden slides left out.
  const exportMarkdown = async () => {
    try {
      await readText(slides)
      if (!mounted.current) return
      const title = baseName(filename)
      saveBlob(new Blob([toMarkdown(slides, title)], { type: 'text/markdown;charset=utf-8' }), `${title}.md`)
    } catch (err) {
      fail(`Markdown export failed: ${err instanceof Error ? err.message : err}`)
    }
  }

  const isPdfDocument = slides.length > 0 && isPdfPage(slides[0])

  return {
    copyImage, copyText, printDeck, printPages,
    exportAll, exporting, exportPdfFile, exportingPdf, exportMarkdown,
    downloadOriginal, canDownloadOriginal: !!original, isPdfDocument,
  }
}

export type ExportsState = ReturnType<typeof useExports>
