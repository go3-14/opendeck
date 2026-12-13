import { useEffect, useState } from 'react'

const pad = (n: number) => String(n).padStart(2, '0')

/**
 * Elapsed time since `start` (a Date.now() value), as m:ss (or h:mm:ss).
 * The start time belongs to the slideshow, so hiding and showing the timer does not reset it.
 */
export function Timer({ start }: { start: number }) {
  const [now, setNow] = useState(() => Date.now())
  useEffect(() => {
    const id = window.setInterval(() => setNow(Date.now()), 250)
    return () => window.clearInterval(id)
  }, [])
  const seconds = Math.max(0, Math.floor((now - start) / 1000))
  const h = Math.floor(seconds / 3600)
  const m = Math.floor((seconds % 3600) / 60)
  return <span className="tabular-nums">{h ? `${h}:${pad(m)}` : m}:{pad(seconds % 60)}</span>
}
