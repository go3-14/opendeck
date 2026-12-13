import { useEffect, useRef } from 'react'
import { consumeHandoff } from '@/lib/idb'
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

/** The file name in a link's path, decoded when it can be. */
function fileNameOf(url: URL) {
  const last = url.pathname.split('/').pop() || ''
  return decode(last) || last || 'document.pdf'
}

/**
 * Opens the file named in the viewer's URL, once:
 * - `?mode=intercepted&handoff=<key>`: a download the service worker stored in IndexedDB;
 * - `?mode=url&src=<link>`: a PDF link the extension took over, fetched here (cookies included).
 */
export function useOpenFromUrl({ openBytes, startLoading, fail, setError, begin, isCurrent }: Opener) {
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
          fail('This download is no longer available (already opened or expired). Please choose the file.')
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
    fetch(src, { credentials: 'include' })
      .then(async (res) => {
        if (!res.ok) throw new Error(`The server answered ${res.status}`)
        const bytes = await res.arrayBuffer()
        if (isCurrent(ticket)) await openBytes(bytes, fileNameOf(url), { ticket, remember: false })
      })
      .catch((err) => {
        if (!isCurrent(ticket)) return
        console.error('[Opendeck] Could not fetch the linked file:', err)
        const hint = url.protocol === 'file:'
          ? 'Turn on "Allow access to file URLs" for this extension on the extensions page to open files from your computer.'
          : 'You can turn off "Open downloads and links here" in Settings to use the browser\'s own PDF viewer.'
        fail(`Could not open ${src}: ${err?.message || err}. ${hint}`)
      })
  }, [openBytes, startLoading, fail, setError, begin, isCurrent])
}
