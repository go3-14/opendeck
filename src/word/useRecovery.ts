import { useEffect, useRef, useState } from 'react'
import { dropCopy, holdCopy, keepCopy, MAX_COPY_BYTES } from '@/lib/recovery'
import { useWordEditor } from '@/word/editor'
import { withKeptLinks } from '@/word/links'
import type { WordFile } from './useWordFile'

interface RecoveryOptions {
  name: string
  /** The recovery copy this document was opened from, or null. */
  recoveryId: string | null
  /** The bytes as opened. */
  opened: ArrayBuffer
  file: WordFile
}

/** A copy is written this long after the last edit... */
const QUIET_MS = 5000
/** ...and at the latest this long after the first edit that is not in a copy yet. */
const MAX_WAIT_MS = 30000

/**
 * Keeps a recovery copy of the open document while it has unsaved changes. The copy goes when
 * the document is saved, or when it is replaced after `discard` was called. If the screen goes
 * away for any other reason, such as an error, the copy stays and is offered on the next start.
 */
export function useRecovery({ name, recoveryId, opened, file }: RecoveryOptions) {
  const editor = useWordEditor()
  // One ID per open document; a document opened from a copy keeps the copy's ID.
  const [id] = useState(() => recoveryId ?? crypto.randomUUID())

  // Read by the queued work, which runs after the render that changed them.
  const latest = useRef({ name, editor, state: file.state, revision: file.revision })
  latest.current = { name, editor, state: file.state, revision: file.revision }

  // The revision the copy holds: -1 for none; a copy from an earlier session holds revision 0.
  const kept = useRef(recoveryId ? 0 : -1)
  // All copy work runs one after another, so two copies never write at once.
  const chain = useRef<Promise<void>>(Promise.resolve())
  const quiet = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const maxWait = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const dropTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  // When the first edit that is not in a copy was made.
  const since = useRef<number | null>(null)
  // Set when the document is replaced: no copy is written after that.
  const stopped = useRef(false)
  const warned = useRef(false)
  // Set when the user chose to lose the changes, until the next edit.
  const discarded = useRef(false)

  const queue = (task: () => Promise<void>) => {
    chain.current = chain.current.then(task).catch(() => {})
  }

  const clearTimers = () => {
    clearTimeout(quiet.current)
    clearTimeout(maxWait.current)
    quiet.current = undefined
    maxWait.current = undefined
    since.current = null
  }

  /** Schedules a copy if there are edits not in one. `retry` waits only for the maximum. */
  const arm = (retry = false) => {
    const { state, revision } = latest.current
    if (stopped.current || (state !== 'changed' && state !== 'saving') || revision === kept.current) return
    since.current ??= Date.now()
    if (!retry) {
      clearTimeout(quiet.current)
      quiet.current = setTimeout(keepNow, QUIET_MS)
    }
    if (!maxWait.current) {
      maxWait.current = setTimeout(keepNow, Math.max(0, since.current + MAX_WAIT_MS - Date.now()))
    }
  }

  const keep = async () => {
    clearTimers()
    const { state, revision, editor: current } = latest.current
    if (stopped.current || (state !== 'changed' && state !== 'saving') || revision === kept.current || !current) return
    let failed = false
    // The editor can refuse to save, for example while a form field holds an invalid value.
    const bytes = await current.save().then((b) => b && withKeptLinks(opened, b)).catch(() => null)
    if (!bytes) {
      failed = true
    } else if (bytes.byteLength > MAX_COPY_BYTES) {
      // Too large to keep: no retry until the next edit.
      kept.current = revision
    } else if (!stopped.current && latest.current.state !== 'saved') {
      try {
        await keepCopy({ id, name: latest.current.name, bytes, savedAt: Date.now() })
        kept.current = revision
      } catch (error) {
        failed = true
        if (!warned.current) {
          warned.current = true
          console.warn('The recovery copy could not be kept; the changes are still open.', error)
        }
      }
    }
    // Edits made while this was written are not in a copy yet; a failure is retried at the maximum wait.
    arm(failed)
  }

  const keepNow = () => queue(keep)

  // Once saved, the copy is no longer needed. Queued after any copy still being written.
  const dropSaved = () => queue(async () => {
    if (latest.current.state === 'saved') await dropCopy(id)
  })

  useEffect(() => {
    // The other file may have failed to open: editing goes on, and so does keeping copies.
    discarded.current = false
  }, [file.revision])

  useEffect(() => {
    if (file.state === 'saved') {
      clearTimers()
      dropSaved()
    } else {
      arm()
    }
  }, [file.state, file.revision])

  useEffect(() => {
    stopped.current = false
    clearTimeout(dropTimer.current)
    const release = holdCopy(id)
    const onHide = () => { if (document.visibilityState === 'hidden') keepNow() }
    document.addEventListener('visibilitychange', onHide)
    return () => {
      document.removeEventListener('visibilitychange', onHide)
      release()
      stopped.current = true
      clearTimers()
      if (!discarded.current) return
      // React's StrictMode runs this cleanup and the effect again at once: the drop waits a
      // tick, and the remount above cancels it.
      dropTimer.current = setTimeout(() => queue(() => dropCopy(id)), 0)
    }
  }, [id])

  return { discard: () => { discarded.current = true } }
}
