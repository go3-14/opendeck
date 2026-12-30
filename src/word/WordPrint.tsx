import { useEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { useWordEditor } from './editor'
import type { PrintedDocument } from './print'

interface WordPrintProps {
  /** The bytes as opened. An edited document is printed from what a save would write. */
  bytes: ArrayBuffer
  edited?: boolean
  onError: (message: string) => void
}

/**
 * Prints the open document with Ctrl+P or the `print` callback. The browser's own print
 * command cannot wait, so the pages are prepared first and the print dialog opens after.
 */
export function useWordPrint({ bytes, edited = false, onError }: WordPrintProps) {
  const editor = useWordEditor()
  const holder = useRef<HTMLDivElement>(null)
  const running = useRef<AbortController | null>(null)
  const printed = useRef<PrintedDocument | null>(null)
  const [preparing, setPreparing] = useState(false)

  const clear = () => {
    printed.current?.dispose()
    printed.current = null
  }

  const print = async () => {
    if (!editor || !holder.current || running.current) return
    const run = new AbortController()
    running.current = run
    setPreparing(true)
    clear()
    try {
      const { paintForPrint } = await import('./print')
      const source = edited ? await editor.save() : bytes
      printed.current = await paintForPrint(source, editor, holder.current, run.signal)
      window.print()
    } catch (err) {
      if (!run.signal.aborted) {
        console.error('Printing the document failed:', err)
        onError('The document could not be prepared for printing.')
      }
    } finally {
      if (running.current === run) running.current = null
      if (!run.signal.aborted) setPreparing(false)
    }
  }

  // The pages go once the dialog closes. Another document, or the screen closing, ends a
  // print that is still being prepared.
  useEffect(() => {
    window.addEventListener('afterprint', clear)
    return () => {
      window.removeEventListener('afterprint', clear)
      running.current?.abort()
      running.current = null
      clear()
    }
  }, [bytes])

  const latest = useRef(print)
  useEffect(() => { latest.current = print })
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 'p') return
      e.preventDefault()
      void latest.current()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const pages = createPortal(<div ref={holder} className="word-print" aria-hidden />, document.body)
  return { print, preparing, pages }
}
