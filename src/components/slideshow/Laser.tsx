import { useEffect, useRef, useState, type RefObject } from 'react'

const CURSOR_HIDE_MS = 2000

/**
 * Follows the mouse: hides the cursor after a moment of inactivity and moves the
 * laser dot. Returns the ref for <Laser> and whether the cursor is hidden.
 */
export function usePointer() {
  const laserRef = useRef<HTMLDivElement>(null)
  const [cursorHidden, setCursorHidden] = useState(false)
  useEffect(() => {
    let timer: number
    const onMove = (e: MouseEvent) => {
      setCursorHidden(false)
      window.clearTimeout(timer)
      timer = window.setTimeout(() => setCursorHidden(true), CURSOR_HIDE_MS)
      if (laserRef.current) laserRef.current.style.transform = `translate(${e.clientX}px, ${e.clientY}px)`
    }
    timer = window.setTimeout(() => setCursorHidden(true), CURSOR_HIDE_MS)
    window.addEventListener('mousemove', onMove)
    return () => {
      window.removeEventListener('mousemove', onMove)
      window.clearTimeout(timer)
    }
  }, [])
  return { laserRef, cursorHidden }
}

/** The laser pointer (L): a red dot that follows the mouse. */
export function Laser({ laserRef }: { laserRef: RefObject<HTMLDivElement | null> }) {
  return (
    <div ref={laserRef} className="pointer-events-none fixed left-0 top-0 z-30">
      <div className="-ml-2.5 -mt-2.5 size-5 rounded-full bg-red-500 shadow-[0_0_14px_6px_rgba(239,68,68,0.55)]" />
    </div>
  )
}
