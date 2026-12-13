import { useCallback, useEffect, useState } from 'react'
import { isPdfFile, isPresentationFile, isSlideshowFile } from '@/lib/files'
import { PdfCancelled, loadPdf, looksLikePdf } from '@/lib/pdf'
import { prefetchAround } from '@/lib/prefetch'
import { loadPptx, type Slide } from '@/lib/pptx'
import { addRecent, loadRecent, type RecentEntry } from '@/lib/recent'

export type Status = 'empty' | 'loading' | 'ready'

const askPdfPassword = async (wrong: boolean) =>
  window.prompt(wrong ? 'That password was not correct. Enter the password for this PDF:' : 'This PDF is protected. Enter its password:')

/**
 * The open document: loading it from bytes, a File or a recent entry, its slides,
 * the current slide and the load status and error shown to the user.
 */
export function useDocument(refreshRecent: () => void) {
  const [status, setStatus] = useState<Status>('empty')
  const [message, setMessage] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [filename, setFilename] = useState('')
  const [slides, setSlides] = useState<Slide[]>([])
  const [index, setIndex] = useState(0)
  // The file exactly as it was opened, so it can be saved again ("Download original").
  const [original, setOriginal] = useState<{ bytes: ArrayBuffer; name: string } | null>(null)
  const [presenting, setPresenting] = useState(false)
  // Changes with every document shown; DocumentView is keyed by it, so per-document state starts fresh.
  const [docId, setDocId] = useState(0)

  /** Shows the loading screen with a message. */
  const startLoading = useCallback((text: string) => {
    setStatus('loading')
    setMessage(text)
  }, [])

  /** Goes back to the start screen with an error. */
  const fail = useCallback((text: string) => {
    setStatus('empty')
    setError(text)
  }, [])

  const openBytes = useCallback(async (bytes: ArrayBuffer, name: string) => {
    setError(null)
    setStatus('loading')
    setMessage('Opening…')
    try {
      const loaded = isPdfFile(name) || looksLikePdf(bytes)
        ? await loadPdf(bytes, setMessage, askPdfPassword)
        : await loadPptx(bytes, setMessage)
      setSlides(loaded)
      setOriginal({ bytes, name })
      setFilename(name)
      setIndex(0)
      setDocId((id) => id + 1)
      setStatus('ready')
      // PowerPoint Show files (.ppsx) are meant to open straight into the slideshow.
      setPresenting(isSlideshowFile(name))
      void addRecent(name, bytes).then(refreshRecent).catch(() => undefined)
    } catch (err) {
      console.error('[Opendeck] Failed to open presentation:', err)
      if (err instanceof PdfCancelled) {
        setStatus(slides.length ? 'ready' : 'empty')
        return
      }
      setError(`Could not open the file: ${err instanceof Error ? err.message : err}`)
      setStatus(slides.length ? 'ready' : 'empty')
    }
  }, [slides.length, refreshRecent])

  const openFile = useCallback(
    async (file: File | undefined) => {
      if (!file) return
      if (!isPresentationFile(file.name)) {
        setError('Please choose a PowerPoint file (.pptx, .ppsx, .potx, …) or a PDF.')
        return
      }
      await openBytes(await file.arrayBuffer(), file.name)
    },
    [openBytes],
  )

  const openRecent = useCallback(
    async (entry: RecentEntry) => {
      const bytes = await loadRecent(entry.id)
      if (!bytes) {
        setError(`"${entry.name}" is no longer stored. Please choose the file again.`)
        refreshRecent()
        return
      }
      await openBytes(bytes, entry.name)
    },
    [openBytes, refreshRecent],
  )

  const go = useCallback(
    (i: number) => setIndex(Math.max(0, Math.min(slides.length - 1, i))),
    [slides.length],
  )

  // Keep the neighbouring slides' images decoded so paging is instant.
  useEffect(() => {
    if (status === 'ready') prefetchAround(slides, index)
  }, [status, slides, index])

  return {
    status, message, error, setError, filename, slides, index, setIndex, go, original,
    presenting, setPresenting, docId,
    startLoading, fail, openBytes, openFile, openRecent,
  }
}

export type DocumentState = ReturnType<typeof useDocument>
