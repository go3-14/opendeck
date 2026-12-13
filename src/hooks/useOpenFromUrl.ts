import { useEffect, useRef } from 'react'
import { consumeHandoff } from '@/lib/idb'
import type { DocumentState } from './useDocument'

type Opener = Pick<DocumentState, 'openBytes' | 'startLoading' | 'fail' | 'setError'>

/**
 * Opens the file named in the viewer's URL, once:
 * - `?mode=intercepted&handoff=<key>`: a download the service worker stored in IndexedDB;
 * - `?mode=url&src=<link>`: a PDF link the extension took over, fetched here (cookies included).
 */
export function useOpenFromUrl({ openBytes, startLoading, fail, setError }: Opener) {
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
    startLoading('Opening…')
    consumeHandoff(key)
      .then((payload) => {
        if (!payload?.bytes) {
          fail('This download is no longer available (already opened or expired). Please choose the file.')
          return
        }
        return openBytes(payload.bytes, payload.filename || 'presentation.pptx')
      })
      .catch((err) => {
        console.error('[Opendeck] Handoff read failed:', err)
        fail(`Could not load the presentation: ${err?.message || err}`)
      })
  }, [openBytes, startLoading, fail, setError])

  // A PDF link was taken over by the extension: fetch the file ourselves (cookies included).
  const urlStarted = useRef(false)
  useEffect(() => {
    const params = new URLSearchParams(location.search)
    // The link is everything after "src=" (it may carry its own ? and & characters).
    const raw = /[?&]src=(.*)$/s.exec(location.search)?.[1]
    const src = raw && (/^https?%3A/i.test(raw) ? decodeURIComponent(raw) : raw)
    if (params.get('mode') !== 'url' || !src || urlStarted.current) return
    urlStarted.current = true
    startLoading('Downloading…')
    fetch(src, { credentials: 'include' })
      .then(async (res) => {
        if (!res.ok) throw new Error(`The server answered ${res.status}`)
        const name = decodeURIComponent(new URL(src).pathname.split('/').pop() || '') || 'document.pdf'
        return openBytes(await res.arrayBuffer(), name)
      })
      .catch((err) => {
        console.error('[Opendeck] Could not fetch the linked file:', err)
        const hint = src.startsWith('file:')
          ? 'Turn on "Allow access to file URLs" for this extension on the extensions page to open files from your computer.'
          : 'You can turn off "Open downloads and links here" in Settings to use the browser\'s own PDF viewer.'
        fail(`Could not open ${src}: ${err?.message || err}. ${hint}`)
      })
  }, [openBytes, startLoading, fail])
}
