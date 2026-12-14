import { useEffect, useRef, useState } from 'react'
import { consumeHandoff } from '@/lib/idb'
import { looksLikePdf } from '@/lib/pdf'
import { permissionsSupported, readTakeover } from '@/lib/permissions'
import { MAX_FILE_BYTES, loadRecent } from '@/lib/recent'
import type { DocumentState } from './useDocument'

type Opener = Pick<DocumentState, 'openBytes' | 'startLoading' | 'fail' | 'setError' | 'begin' | 'isCurrent'>

/** Decodes %-escapes, or returns null if the text is not validly encoded. */
const decode = (text: string) => {
  try {
    return decodeURIComponent(text)
  } catch {
    return null
  }
}

/**
 * The link to open from `?mode=url&src=<link>`, or null if it may not be opened here:
 * only http, https and file links whose path ends in .pdf (the links the extension redirects).
 */
export function linkToOpen(search: string): URL | null {
  // The link is everything after "src=" (it may carry its own ? and & characters).
  const raw = /[?&]src=(.*)$/s.exec(search)?.[1]
  if (!raw) return null
  const text = /^(?:https?|file)%3A/i.test(raw) ? decode(raw) : raw
  if (!text) return null
  let url: URL
  try {
    url = new URL(text)
  } catch {
    return null
  }
  if (!['http:', 'https:', 'file:'].includes(url.protocol)) return null
  if (!url.pathname.toLowerCase().endsWith('.pdf')) return null
  return url
}

const MAX_MB = MAX_FILE_BYTES / 1024 / 1024

/** Why a file that is no longer stored cannot be reopened after a reload. */
export const TOO_LARGE_TO_RESTORE =
  `Files larger than ${MAX_MB} MB are not kept in Recents, so they cannot be reopened after the page is reloaded.`

/** The file name in a link's path, decoded when it can be. */
function fileNameOf(url: URL) {
  const last = url.pathname.split('/').pop() || ''
  return decode(last) || last || 'document.pdf'
}

/**
 * Opens the file named in the viewer's URL, once:
 * - `?mode=intercepted&handoff=<key>`: a download the service worker stored in IndexedDB;
 * - `?mode=url&src=<link>`: a PDF link the extension took over, fetched here (cookies included);
 * - `?mode=recent&id=<id>`: a file kept in Recents, at the slide last viewed. The viewer
 *   switches to this URL once a file is saved to Recents, so reloading the page reopens it.
 */
export function useOpenFromUrl({ openBytes, startLoading, fail, setError, begin, isCurrent }: Opener) {
  // A web link that could not be opened, with the error it produced.
  const [failedLink, setFailedLink] = useState<{ url: string; error: string } | null>(null)

  // Opened from an intercepted download: the service worker stored the bytes.
  const handoffStarted = useRef(false)
  useEffect(() => {
    const params = new URLSearchParams(location.search)
    if (params.get('mode') !== 'intercepted' || handoffStarted.current) return
    handoffStarted.current = true

    const key = params.get('handoff')
    if (!key) {
      setError('No presentation was handed to the viewer. Please choose a file.')
      return
    }
    const ticket = begin()
    startLoading('Opening…')
    consumeHandoff(key)
      .then((payload) => {
        if (!isCurrent(ticket)) return
        if (!payload?.bytes) {
          fail(`This download is no longer available (already opened or expired). ${TOO_LARGE_TO_RESTORE} Please choose the file.`)
          return
        }
        return openBytes(payload.bytes, payload.filename || 'presentation.pptx', { ticket })
      })
      .catch((err) => {
        console.error('[Opendeck] Handoff read failed:', err)
        if (isCurrent(ticket)) fail(`Could not load the presentation: ${err?.message || err}`)
      })
  }, [openBytes, startLoading, fail, setError, begin, isCurrent])

  // A PDF link was taken over by the extension: fetch the file ourselves (cookies included).
  // Files opened this way are not saved to Recents: the user did not choose to keep them.
  const urlStarted = useRef(false)
  useEffect(() => {
    const params = new URLSearchParams(location.search)
    if (params.get('mode') !== 'url' || urlStarted.current) return
    urlStarted.current = true
    const url = linkToOpen(location.search)
    if (!url) {
      setError('This link cannot be opened here. Only links to PDF files on the web or on this computer can be.')
      return
    }
    const src = url.href
    const ticket = begin()
    startLoading('Downloading…')
    // Any website can send a tab to this address, so the extension fetches it (with cookies)
    // only while the user has PDF links opening here.
    const allowed = permissionsSupported ? readTakeover().then((t) => t.pdfLinks) : Promise.resolve(true)
    allowed
      .then(async (on) => {
        if (!on) throw new Error('"Open PDF links in Opendeck" is off in Settings')
        const res = await fetch(src, { credentials: 'include' })
        if (!res.ok) throw new Error(`The server answered ${res.status}`)
        const bytes = await res.arrayBuffer()
        if (!looksLikePdf(bytes)) throw new Error('It is not a PDF file')
        if (isCurrent(ticket)) await openBytes(bytes, fileNameOf(url), { ticket, remember: false })
      })
      .catch((err) => {
        if (!isCurrent(ticket)) return
        console.error('[Opendeck] Could not fetch the linked file:', err)
        const hint = url.protocol === 'file:'
          ? 'Turn on "Allow access to file URLs" for this extension on the extensions page to open files from your computer.'
          : 'You can turn off "Open PDF links in Opendeck" in Settings to use the browser\'s own PDF viewer.'
        const error = `Could not open ${src}: ${err?.message || err}. ${hint}`
        // An extension page cannot open a local file again, so only web links are offered.
        if (url.protocol !== 'file:') setFailedLink({ url: src, error })
        fail(error)
      })
  }, [openBytes, startLoading, fail, setError, begin, isCurrent])

  // A file kept in Recents (usually: the page was reloaded): reopen it where the reader left off.
  const recentStarted = useRef(false)
  useEffect(() => {
    const params = new URLSearchParams(location.search)
    if (params.get('mode') !== 'recent' || recentStarted.current) return
    recentStarted.current = true
    const id = params.get('id')
    if (!id) {
      setError(params.get('reason') === 'too-large'
        ? `The file you had open cannot be reopened. ${TOO_LARGE_TO_RESTORE} Please choose the file again.`
        : 'No file was named to reopen. Please choose a file.')
      return
    }
    const ticket = begin()
    startLoading('Opening…')
    loadRecent(id)
      .then((stored) => {
        if (!isCurrent(ticket)) return
        if (!stored) {
          fail('This file is no longer in Recents (it was removed or replaced by newer files). Please choose the file again.')
          return
        }
        return openBytes(stored.bytes, stored.entry.name, { ticket, startIndex: stored.entry.lastIndex })
      })
      .catch((err) => {
        console.error('[Opendeck] Could not read the recent file:', err)
        if (isCurrent(ticket)) fail(`Could not reopen the file: ${err?.message || err}`)
      })
  }, [openBytes, startLoading, fail, setError, begin, isCurrent])

  return { failedLink }
}
