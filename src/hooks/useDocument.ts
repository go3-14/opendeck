import { useCallback, useEffect, useRef, useState } from 'react'
import { documentKind, type DocumentKind } from '@/lib/documentKind'
import { isSlideshowFile, isSupportedFile } from '@/lib/files'
import { PdfCancelled, loadPdf } from '@/lib/pdf'
import { prefetchAround } from '@/lib/prefetch'
import { loadPptx, type Slide } from '@/lib/pptx'
import { addRecent, loadRecent, setRecentIndex, type RecentEntry } from '@/lib/recent'
import { clearCaches } from '@/renderer/render-canvas.js'
import type { SaveTarget } from '@/word/save'

export type Status = 'empty' | 'loading' | 'ready'

export interface OpenOptions {
  /** From begin(): the open this belongs to. Without one, a new open starts here. */
  ticket?: number
  /** Save the file to Recents (default true). */
  remember?: boolean
  /** The slide to show first (0-based; default the first). */
  startIndex?: number
  /** The recovery copy these bytes came from: the document has unsaved changes. */
  recovery?: string | null
  /** A new blank document: the Word screen opens it for editing at once. */
  fresh?: boolean
  /** The file the bytes were read from, when it was opened from disk: a Word document is saved back to it. */
  handle?: SaveTarget | null
}

/** How long the slide must stay put before it is saved as the place to resume from. */
const SAVE_INDEX_DELAY = 500

/**
 * Points the page's URL at what is open, so a reload reopens it: the Recents entry,
 * or, for a file too large to keep, a note that explains why it cannot be reopened.
 */
function replaceUrl(recentId: string | null) {
  const query = recentId ? `?mode=recent&id=${encodeURIComponent(recentId)}` : '?mode=recent&reason=too-large'
  history.replaceState(history.state, '', `${location.pathname}${query}`)
}

/** A protected PDF waiting for its password; PasswordDialog shows it. */
export interface PasswordRequest {
  /** True when the password given before was not correct. */
  wrong: boolean
  /** Gives the password, or null to cancel the open. */
  answer: (password: string | null) => void
}

/**
 * The open document: loading it from bytes, a File or a recent entry, its slides,
 * the current slide and the load status and error shown to the user.
 */
export function useDocument(refreshRecent: () => void) {
  const [status, setStatus] = useState<Status>('empty')
  const [message, setMessage] = useState('')
  const [error, setError] = useState<string | null>(null)
  // What the open document is: slides (a presentation or a PDF's pages) or a Word document.
  const [kind, setKind] = useState<DocumentKind>('slides')
  const [filename, setFilename] = useState('')
  const [slides, setSlides] = useState<Slide[]>([])
  const [index, setIndex] = useState(0)
  // The file exactly as it was opened, so it can be saved again ("Download original").
  // `fresh` marks a new blank document, which the Word screen opens for editing.
  const [original, setOriginal] = useState<{ bytes: ArrayBuffer; name: string; fresh: boolean; handle: SaveTarget | null } | null>(null)
  const [presenting, setPresenting] = useState(false)
  // Changes with every document shown; DocumentView is keyed by it, so per-document state starts fresh.
  const [docId, setDocId] = useState(0)
  // The recovery copy the shown document came from (src/lib/recovery.ts), or null.
  const [recoveryId, setRecoveryId] = useState<string | null>(null)
  // The Recents entry of the open file, where the slide being viewed is saved (null if not kept).
  const [recentId, setRecentId] = useState<string | null>(null)
  // Frees the shown document's resources (a PDF's pdf.js document and worker); null if it has none.
  const [release, setRelease] = useState<{ dispose: () => void } | null>(null)
  // The release of the document being shown, as of the latest render.
  const shownRelease = useRef(release)
  shownRelease.current = release
  // The password being asked for, while a protected PDF opens.
  const [passwordRequest, setPasswordRequest] = useState<PasswordRequest | null>(null)
  // The same request, set as soon as it is made (not at the next render), so a newer open can cancel it.
  const askingPassword = useRef<PasswordRequest | null>(null)
  /** Hides `request` if it is still the one shown (a newer open may have replaced it). */
  const dropPasswordRequest = useCallback((request: PasswordRequest | null) => {
    if (!request) return
    if (askingPassword.current === request) askingPassword.current = null
    setPasswordRequest((shown) => (shown === request ? null : shown))
  }, [])

  // The previous document is freed once a new one has replaced it on screen: by then
  // everything that drew from it (main slide, thumbnails, slideshow, text layer) has
  // been unmounted and its renders aborted. A failed or cancelled open keeps it.
  // (The check also keeps StrictMode's trial unmount from freeing the shown document.)
  useEffect(() => {
    if (!release) return
    return () => {
      if (shownRelease.current !== release) release.dispose()
    }
  }, [release])

  // Every open takes a ticket; only the newest one may change what is shown, so an open
  // that started earlier and finishes later is dropped.
  const generation = useRef(0)
  const begin = useCallback(() => {
    // A newer open replaces one still asking for its password: cancel that open.
    askingPassword.current?.answer(null)
    return ++generation.current
  }, [])
  const isCurrent = useCallback((ticket: number) => ticket === generation.current, [])
  // Read in callbacks that outlive a render (a load that is still running).
  const hasDocument = useRef(false)
  hasDocument.current = original !== null

  // Asks about unsaved changes before the open document is replaced; set by the Word screen.
  // Resolves to false to stay with the open document.
  const leaveCheck = useRef<(() => Promise<boolean>) | null>(null)
  const setLeaveCheck = useCallback((check: (() => Promise<boolean>) | null) => { leaveCheck.current = check }, [])
  const mayLeave = useCallback(async () => await leaveCheck.current?.() ?? true, [])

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

  const openBytes = useCallback(async (bytes: ArrayBuffer, name: string, { ticket = begin(), remember = true, startIndex = 0, recovery = null, fresh = false, handle = null }: OpenOptions = {}) => {
    if (!isCurrent(ticket)) return
    setError(null)
    setStatus('loading')
    setMessage('Opening…')
    const progress = (text: string) => { if (isCurrent(ticket)) setMessage(text) }
    // The dialog stays open while a password is checked; a wrong one asks again in it.
    let asking: PasswordRequest | null = null // this open's latest request
    const askPassword = (wrong: boolean) => new Promise<string | null>((resolve) => {
      if (!isCurrent(ticket)) return resolve(null)
      let answered = false
      const request: PasswordRequest = {
        wrong,
        answer: (password) => {
          if (answered) return
          answered = true
          if (password === null) dropPasswordRequest(request)
          resolve(password)
        },
      }
      asking = request
      askingPassword.current = request
      setPasswordRequest(request)
    })
    try {
      const opened = await documentKind(bytes, name)
      const { slides: loaded, dispose } = opened === 'pdf'
        ? await loadPdf(bytes, progress, askPassword).finally(() => dropPasswordRequest(asking))
        // A Word document has no slides: the Word screen lays it out from the bytes.
        : { slides: opened === 'word' ? [] : await loadPptx(bytes, progress), dispose: null }
      if (!isCurrent(ticket)) {
        dispose?.() // a newer open replaced this one before it was shown
        return
      }
      // The new file replaces the old one: free the old one's decoded pictures and
      // finished slides now (only here, so a failed open keeps the shown file fast).
      clearCaches()
      setKind(opened)
      setSlides(loaded)
      setRelease(dispose ? { dispose } : null)
      setOriginal({ bytes, name, fresh, handle })
      setFilename(name)
      setIndex(Math.max(0, Math.min(loaded.length - 1, Math.floor(startIndex) || 0)))
      setRecentId(null)
      setRecoveryId(recovery)
      setDocId((id) => id + 1)
      setStatus('ready')
      // PowerPoint Show files (.ppsx) are meant to open straight into the slideshow.
      setPresenting(opened === 'slides' && isSlideshowFile(name))
      if (remember) {
        void addRecent(name, bytes)
          .then((id) => {
            refreshRecent()
            if (!isCurrent(ticket)) return
            setRecentId(id)
            replaceUrl(id)
          })
          .catch(() => undefined)
      }
    } catch (err) {
      if (!isCurrent(ticket)) return
      if (err instanceof PdfCancelled) { // the password dialog was cancelled: not an error
        setStatus(hasDocument.current ? 'ready' : 'empty')
        return
      }
      console.error('[Opendeck] Failed to open the file:', err)
      setError(`Could not open the file: ${err instanceof Error ? err.message : err}`)
      setStatus(hasDocument.current ? 'ready' : 'empty')
    }
  }, [begin, isCurrent, refreshRecent, dropPasswordRequest])

  const openFile = useCallback(
    async (file: File | undefined, handle?: FileSystemFileHandle) => {
      if (!file) return
      if (!isSupportedFile(file.name)) {
        setError('Please choose a PowerPoint file (.pptx, .ppsx, .potx, …), a Word file (.docx, .dotx, …) or a PDF.')
        return
      }
      if (!await mayLeave()) return
      const ticket = begin()
      // The size and time are those of the file as read, so a change on disk after this is noticed.
      const target = handle ? { handle, size: file.size, modified: file.lastModified } : null
      await openBytes(await file.arrayBuffer(), file.name, { ticket, handle: target })
    },
    [begin, openBytes, mayLeave],
  )

  const openRecent = useCallback(
    async (entry: RecentEntry) => {
      if (!await mayLeave()) return
      const ticket = begin()
      const stored = await loadRecent(entry.id)
      if (!isCurrent(ticket)) return
      if (!stored) {
        setError(`"${entry.name}" is no longer stored. Please choose the file again.`)
        refreshRecent()
        return
      }
      await openBytes(stored.bytes, entry.name, { ticket, startIndex: stored.entry.lastIndex })
    },
    [begin, isCurrent, openBytes, refreshRecent, mayLeave],
  )

  /**
   * A Word document was saved: Recents and a reload must show what was saved, not what was
   * opened. `original` stays, because the editor was loaded from it.
   */
  const markSaved = useCallback((bytes: ArrayBuffer, name: string) => {
    setFilename(name)
    const ticket = generation.current
    void addRecent(name, bytes)
      .then((id) => {
        refreshRecent()
        if (!isCurrent(ticket)) return
        setRecentId(id)
        replaceUrl(id)
      })
      .catch(() => undefined)
  }, [isCurrent, refreshRecent])

  /** A new document in place of the open one, after the same question about unsaved changes. */
  const openNew = useCallback(
    async (bytes: ArrayBuffer, name: string) => {
      if (!await mayLeave()) return
      const ticket = begin()
      await openBytes(bytes, name, { ticket, remember: false, fresh: true })
    },
    [begin, openBytes, mayLeave],
  )

  const go = useCallback(
    (i: number) => setIndex(Math.max(0, Math.min(slides.length - 1, i))),
    [slides.length],
  )

  // Remember the slide being viewed, once it has stayed put for a moment, so reopening
  // the file (from Recents, or by reloading the page) returns to it.
  useEffect(() => {
    if (!recentId) return
    const timer = setTimeout(() => void setRecentIndex(recentId, index).catch(() => undefined), SAVE_INDEX_DELAY)
    return () => clearTimeout(timer)
  }, [recentId, index])

  // Keep the neighbouring slides' images decoded so paging is instant.
  useEffect(() => {
    if (status === 'ready') prefetchAround(slides, index)
  }, [status, slides, index])

  return {
    status, message, error, setError, kind, filename, slides, index, setIndex, go, original,
    presenting, setPresenting, docId, passwordRequest,
    begin, isCurrent, startLoading, fail, openBytes, openFile, openRecent, openNew, recoveryId, setLeaveCheck, markSaved,
  }
}

export type DocumentState = ReturnType<typeof useDocument>
