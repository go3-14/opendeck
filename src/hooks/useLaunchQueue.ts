import { useEffect, useRef } from 'react'

// File Handling API (Chromium): not in the DOM typings yet.
interface LaunchParams { files?: readonly FileSystemFileHandle[] }
interface LaunchQueue { setConsumer(consumer: (params: LaunchParams) => void): void }

/**
 * Opens a file the operating system handed to the installed web app (site/app/, whose
 * manifest lists the file types under file_handlers). Does nothing anywhere else: the
 * extension declares no file handlers, so its launch queue never receives a file.
 */
export function useLaunchQueue(openFile: (file: File | undefined, handle?: FileSystemFileHandle) => unknown) {
  const latest = useRef(openFile)
  latest.current = openFile
  useEffect(() => {
    const queue = (window as unknown as { launchQueue?: LaunchQueue }).launchQueue
    queue?.setConsumer(async (params) => {
      const handle = params.files?.[0]
      if (handle?.kind !== 'file') return
      try {
        // The handle lets a Word document be saved back to the file it was opened from.
        void latest.current(await handle.getFile(), handle)
      } catch (err) {
        console.error('[Opendeck] Could not read the file the app was opened with:', err)
      }
    })
  }, [])
}
