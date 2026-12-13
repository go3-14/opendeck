import { useCallback, useRef, useState } from 'react'

/** A short status message in the header ("Slide copied as an image"). */
export function useNotice() {
  const [notice, setNotice] = useState<string | null>(null)
  const timer = useRef<number>(0)

  /** Shows a message for `forMs` milliseconds (0 = until replaced); null hides it. */
  const showNotice = useCallback((message: string | null, forMs = 2500) => {
    window.clearTimeout(timer.current)
    setNotice(message)
    if (message && forMs) timer.current = window.setTimeout(() => setNotice(null), forMs)
  }, [])

  return { notice, showNotice }
}
