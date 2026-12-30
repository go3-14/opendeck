import { useEffect, useRef, useState } from 'react'
import { mimeFor, saveBlob } from '@/lib/download'
import { useWordChange, useWordEditor } from '@/word/editor'
import { SaveError, allowWrite, canPick, changedOnDisk, checkBytes, pickFile, writeFile, type SaveTarget } from '@/word/save'
import { asDocument, savedName } from '@/word/template'

/** What the header shows about the file. A failed save goes back to 'changed' with an error. */
export type SaveState = 'unchanged' | 'changed' | 'saving' | 'saved'

export interface WordFile {
  state: SaveState
  /** Counts edits, so work started before an edit can tell that it is out of date. */
  revision: number
  /** Whether there is anything to lose right now, counting letters the editor has not reported yet. */
  hasUnsaved: () => boolean
  /** Saves to the file chosen earlier, or asks where. True when the document was written. */
  save: () => Promise<boolean>
  /** Asks where and saves there; later saves use that file. */
  saveAs: () => Promise<boolean>
  /** Why the last save failed, in words for the user. */
  error: string | null
  clearError: () => void
  /** Set after a save that downloaded a copy because the browser cannot write to files. */
  downloaded: boolean
  /** The file changed on disk since it was last read or written: the user decides. */
  conflict: { name: string; answer: (choice: 'replace' | 'copy' | 'cancel') => void } | null
}

export interface WordFileOptions {
  /** The bytes as opened. */
  opened: ArrayBuffer
  name: string
  /** True for a document opened from a recovery copy: it has unsaved changes from the start. */
  recovered: boolean
  /** The file the document was opened from, with the size and time it had when read: the first save goes there. */
  handle: SaveTarget | null
  onSaved: (bytes: ArrayBuffer, name: string) => void
}

type Choice = 'replace' | 'copy' | 'cancel'

const UNKNOWN = 'The document could not be saved. Your changes are still open.'

/** Only a Word document is saved back to its file: a template is never written over. */
const keepHandle = (handle: SaveTarget | null, name: string) => (/\.docx$|\.docm$/i.test(name) ? handle : null)

/** The save state of the open document. */
export function useWordFile(options: WordFileOptions): WordFile {
  const { recovered } = options
  const editor = useWordEditor()
  const [revision, setRevision] = useState(0)
  // The revision the last successful write holds, or null when nothing was written yet.
  const [written, setWritten] = useState<number | null>(null)
  // True after a failed save, until one succeeds: the document is still unsaved.
  const [failed, setFailed] = useState(false)
  const [saving, setSaving] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [downloaded, setDownloaded] = useState(false)
  const [conflict, setConflict] = useState<WordFile['conflict']>(null)

  // Read by save(), which may run long after the render that started it.
  const latest = useRef(options)
  latest.current = options
  const editorRef = useRef(editor)
  editorRef.current = editor
  const revisionRef = useRef(0)
  // Where the next save goes: the file it was opened from, if any, until a save picks another.
  const target = useRef<SaveTarget | null>(keepHandle(options.handle, options.name))
  // The bytes a new save is checked against: the file as opened, then as last written.
  const base = useRef(options.opened)
  const running = useRef<Promise<boolean> | null>(null)
  // The same as `written` and `failed`, for hasUnsaved, which cannot wait for a render.
  const outcome = useRef<{ written: number | null; failed: boolean }>({ written: null, failed: false })
  // A save that finishes after the screen is gone still writes, but sets no state.
  const mounted = useRef(false)
  useEffect(() => {
    mounted.current = true
    return () => { mounted.current = false }
  }, [])
  const update = (fn: () => void) => { if (mounted.current) fn() }

  useWordChange(() => {
    revisionRef.current += 1
    setRevision(revisionRef.current)
  })

  // Derived, so that an edit after a write can never leave the state at 'saved'.
  const dirty = failed || (written === null ? recovered || revision > 0 : revision !== written)
  const state: SaveState = saving ? 'saving' : dirty ? 'changed' : written !== null ? 'saved' : 'unchanged'

  /** Asks what to do about a file changed on disk; resolves with the user's answer. */
  const ask = (name: string) => new Promise<Choice>((resolve) => {
    update(() => setConflict({
      name,
      answer: (choice) => {
        update(() => setConflict(null))
        resolve(choice)
      },
    }))
  })

  /**
   * One save. `asNew` asks for a file even when there is one. The file picker is opened before
   * anything else, because the browser only allows it straight after the click.
   */
  const run = async (asNew: boolean): Promise<boolean> => {
    // A template is saved as a document, so that the user's template is not written over.
    const name = savedName(latest.current.name)
    update(() => setError(null))
    let dest: FileSystemFileHandle | null = null
    let picked = false
    try {
      if (canPick()) {
        if (asNew || !target.current) {
          dest = await pickFile(name)
          if (!dest) return false
          picked = true
        } else {
          // Permission first: asking for it needs the click that started this save.
          await allowWrite(target.current.handle)
          dest = target.current.handle
        }
      }
      update(() => setSaving(true))

      if (dest && !picked && target.current && await changedOnDisk(target.current)) {
        const choice = await ask(name)
        if (choice === 'cancel') return false
        if (choice === 'copy') {
          dest = await pickFile(name)
          if (!dest) return false
        }
      }

      let rev = 0
      let bytes: ArrayBuffer | null
      try {
        // The bytes are the document at the moment of this call, which first commits letters
        // still waiting to be typed. So the revision is read after it: later edits are not in.
        const taken = editorRef.current?.save()
        rev = revisionRef.current
        bytes = (await taken) ?? null
      } catch (err) {
        console.error('[Opendeck] The editor could not produce the document:', err)
        throw new SaveError(UNKNOWN)
      }
      if (!bytes) throw new SaveError(UNKNOWN)
      // Unless the user typed a template's name in the save dialog: that file must be a template.
      if (!/\.dot[xm]$/i.test(dest?.name ?? name)) bytes = await asDocument(bytes)
      await checkBytes(base.current, bytes)

      if (dest) {
        target.current = await writeFile(dest, bytes)
        update(() => setDownloaded(false))
      } else {
        saveBlob(new Blob([bytes], { type: mimeFor(name) }), name)
        update(() => setDownloaded(true))
      }
      base.current = bytes
      outcome.current = { written: rev, failed: false }
      update(() => {
        setWritten(rev)
        setFailed(false)
      })
      if (mounted.current) latest.current.onSaved(bytes, dest ? dest.name : name)
      return true
    } catch (err) {
      let message = UNKNOWN
      if (err instanceof SaveError) message = err.message
      else console.error('[Opendeck] Save failed:', err)
      outcome.current.failed = true
      update(() => {
        setError(message)
        setFailed(true)
      })
      return false
    } finally {
      update(() => setSaving(false))
    }
  }

  /** Starts a save, or returns the one already running, so a second press writes nothing new. */
  const start = (asNew: boolean): Promise<boolean> => {
    if (!running.current) {
      running.current = run(asNew).finally(() => { running.current = null })
    }
    return running.current
  }

  const hasUnsaved = () => {
    // The editor collects typed letters for a moment before it reports a change.
    editorRef.current?.surface?.flushPendingInput()
    const { written: last, failed: lost } = outcome.current
    return running.current !== null || lost || (last === null ? recovered || revisionRef.current > 0 : revisionRef.current !== last)
  }

  return {
    state,
    revision,
    hasUnsaved,
    save: () => start(false),
    saveAs: () => start(true),
    error,
    clearError: () => update(() => setError(null)),
    downloaded,
    conflict,
  }
}
