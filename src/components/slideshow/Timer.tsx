import { useEffect, useState } from 'react'

const pad = (n: number) => String(n).padStart(2, '0')

/** Elapsed time since the slideshow started, as m:ss (or h:mm:ss). */
export function Timer() {
  const [seconds, setSeconds] = useState(0)
  useEffect(() => {
    const id = window.setInterval(() => setSeconds((s) => s + 1), 1000)
    return () => window.clearInterval(id)
  }, [])
  const h = Math.floor(seconds / 3600)
  const m = Math.floor((seconds % 3600) / 60)
  return <span className="tabular-nums">{h ? `${h}:${pad(m)}` : m}:{pad(seconds % 60)}</span>
}
