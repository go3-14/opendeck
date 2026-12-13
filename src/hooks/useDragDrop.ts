import { useEffect, useState } from 'react'

/** Drag and drop anywhere on the page. Returns whether a file is being dragged over it. */
export function useDragDrop(openFile: (file: File | undefined) => unknown) {
  const [dragging, setDragging] = useState(false)
  useEffect(() => {
    const over = (e: DragEvent) => { e.preventDefault(); setDragging(true) }
    const leave = (e: DragEvent) => { if (!e.relatedTarget) setDragging(false) }
    const drop = (e: DragEvent) => {
      e.preventDefault()
      setDragging(false)
      void openFile(e.dataTransfer?.files?.[0])
    }
    document.addEventListener('dragover', over)
    document.addEventListener('dragleave', leave)
    document.addEventListener('drop', drop)
    return () => {
      document.removeEventListener('dragover', over)
      document.removeEventListener('dragleave', leave)
      document.removeEventListener('drop', drop)
    }
  }, [openFile])
  return dragging
}
