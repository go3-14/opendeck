import { use, useEffect, useRef, useState, type ReactNode } from 'react'
import { ErrorAlert } from '@/components/viewer/ErrorAlert'
import type { DocumentState } from '@/hooks/useDocument'
import type { RecentEntry } from '@/lib/recent'
import { useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { WordCharts } from '@/word/charts'
import { WordEditor, WordPages, useWordProtected, useWordRefusal, useWordStatus, type OpenFailure, type Refusal } from '@/word/editor'
import { withoutDeadLinks } from '@/word/links'
import { SaveDialogs } from '@/word/SaveDialogs'
import { useRecovery } from '@/word/useRecovery'
import { useWordFile } from '@/word/useWordFile'
import { WordHeader } from '@/word/WordHeader'
import { WordNotice } from '@/word/WordNotice'
import { WordOutline } from '@/word/WordOutline'
import { useWordPrint } from '@/word/WordPrint'
import { WordSearchBar } from '@/word/WordSearchBar'
import { WordToolbar } from '@/word/WordToolbar'

export interface WordViewProps {
  doc: DocumentState
  recent: RecentEntry[]
  dragging: boolean
  onChooseFile: () => void
  onNewWord: () => void
  onOpenSettings: () => void
  /** The file input and settings dialog, which live outside the screens. */
  children: ReactNode
}

const FAILURES: Record<OpenFailure, string> = {
  damaged: 'the file is damaged.',
  'not-docx': 'it is not a Word document.',
  'legacy-format': 'it was saved in an old Word format. Save it as .docx and try again.',
  'password-protected': 'it is protected with a password.',
  'too-large': 'the file is too large to open safely.',
  blocked: 'it contains something that is not safe to open.',
  unknown: 'something in it could not be read.',
}

const REFUSALS: Record<Refusal, string> = {
  'broken-file': 'This file is missing something it refers to, such as a picture, so it cannot be edited here. You can still read, search and print it.',
  'fixed-part': 'That could not be changed: this part of the document is fixed or locked.',
}

// The bytes the editor gets, prepared once per opened file.
const editable = new WeakMap<ArrayBuffer, Promise<ArrayBuffer>>()
function editableBytes(bytes: ArrayBuffer): Promise<ArrayBuffer> {
  let ready = editable.get(bytes)
  if (!ready) editable.set(bytes, ready = withoutDeadLinks(bytes))
  return ready
}

/**
 * The open Word document: header, notice, outline, search bar and pages. Loaded on demand
 * by App, and keyed by the document, so the state here starts fresh for every file.
 */
export default function WordView(props: WordViewProps) {
  if (!props.doc.original) return null
  return <OpenWord {...props} original={props.doc.original} />
}

function OpenWord({ doc, original, ...props }: WordViewProps & { original: NonNullable<DocumentState['original']> }) {
  // App shows "Opening…" until this is ready.
  const ready = use(editableBytes(original.bytes))
  const { dark, invertSlides } = useTheme()
  // A new blank document starts in editing; a file opened from disk starts for reading.
  const [editing, setEditing] = useState(() => original.fresh === true)
  return (
    <WordEditor bytes={ready} mode={editing ? 'edit' : 'view'} dark={dark && invertSlides} name={doc.filename}>
      <WordScreen doc={doc} bytes={original.bytes} editing={editing} setEditing={setEditing} {...props} />
    </WordEditor>
  )
}

interface ScreenProps extends WordViewProps {
  bytes: ArrayBuffer
  editing: boolean
  setEditing: (editing: boolean) => void
}

function WordScreen({ doc, bytes, editing, setEditing, recent, dragging, onChooseFile, onNewWord, onOpenSettings, children }: ScreenProps) {
  const { opening, failure } = useWordStatus()
  // On a narrow window the outline would cover the page, so it starts closed there.
  const [outlineOpen, setOutlineOpen] = useState(() => window.innerWidth >= 700)
  const [searchOpen, setSearchOpen] = useState(false)
  const locked = useWordProtected()
  const { refusal, clearRefusal } = useWordRefusal()
  const file = useWordFile({ opened: bytes, name: doc.filename, recovered: doc.recoveryId !== null, handle: doc.original?.handle ?? null, onSaved: doc.markSaved })
  const { discard } = useRecovery({ name: doc.filename, recoveryId: doc.recoveryId, opened: bytes, file })
  const { print, preparing, pages } = useWordPrint({ bytes, edited: file.revision > 0, onError: doc.setError })
  const unsaved = file.state === 'changed' || file.state === 'saving'

  // Unsaved changes are asked about before another file replaces them, and the browser
  // asks before the tab closes.
  const [leaving, setLeaving] = useState<((leave: boolean) => void) | null>(null)
  const { setLeaveCheck } = doc
  const discardCopy = useRef(discard)
  useEffect(() => { discardCopy.current = discard })
  const latest = useRef(file)
  useEffect(() => { latest.current = file })
  useEffect(() => {
    setLeaveCheck(async () => !latest.current.hasUnsaved() || await new Promise<boolean>((resolve) => {
      setLeaving(() => (leave: boolean) => {
        setLeaving(null)
        if (leave) discardCopy.current()
        resolve(leave)
      })
    }))
    const onUnload = (e: BeforeUnloadEvent) => { if (latest.current.hasUnsaved()) e.preventDefault() }
    window.addEventListener('beforeunload', onUnload)
    return () => {
      setLeaveCheck(null)
      window.removeEventListener('beforeunload', onUnload)
    }
  }, [setLeaveCheck])

  // Asked during a save that then finished: there is nothing left to ask about.
  useEffect(() => {
    if (leaving && !unsaved) leaving(true)
  }, [leaving, unsaved])

  // Ctrl+S must never offer to save the web page.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.key.toLowerCase() !== 's') return
      e.preventDefault()
      if (latest.current.hasUnsaved()) void latest.current.save()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  useEffect(() => {
    document.title = `${doc.filename} – Opendeck`
    return () => { document.title = 'Opendeck' }
  }, [doc.filename])

  return (
    <div className={cn('flex h-screen flex-col print:hidden', dragging && 'bg-accent')}>
      {children}
      <WordHeader
        filename={doc.filename}
        original={doc.original}
        outlineOpen={outlineOpen}
        onToggleOutline={() => setOutlineOpen((v) => !v)}
        searchOpen={searchOpen}
        onToggleSearch={() => setSearchOpen((v) => !v)}
        recent={recent}
        onOpenRecent={(entry) => void doc.openRecent(entry)}
        onChooseFile={onChooseFile}
        onNewWord={onNewWord}
        onOpenSettings={onOpenSettings}
        onPrint={() => void print()}
        editing={editing}
        locked={locked}
        // Editing starts from a document that is fully open, so nothing is typed into a half-read one.
        canEdit={!opening && !failure}
        onEdit={() => setEditing(true)}
        onDone={() => setEditing(false)}
        file={file}
      />
      <SaveDialogs name={doc.filename} file={file} leaving={leaving} />
      {editing && !failure && <WordToolbar />}
      {preparing && <p role="status" className="border-b bg-muted px-4 py-2 text-sm">Preparing the pages to print…</p>}
      {pages}
      {doc.error && (
        <ErrorAlert error={doc.error} onDismiss={() => doc.setError(null)} className="rounded-none border-x-0 border-t-0" />
      )}
      {file.error && <ErrorAlert error={file.error} onDismiss={file.clearError} className="rounded-none border-x-0 border-t-0" />}
      {refusal && editing && <ErrorAlert error={REFUSALS[refusal]} onDismiss={clearRefusal} className="rounded-none border-x-0 border-t-0" />}
      {doc.status === 'loading' && <p role="status" className="border-b bg-muted px-4 py-2 text-sm">{doc.message}</p>}
      <WordNotice bytes={bytes} />
      {failure ? (
        <p role="alert" className="m-auto max-w-md p-6 text-sm">Could not open the file: {FAILURES[failure]}</p>
      ) : (
        <div className="relative flex min-h-0 flex-1">
          {outlineOpen && <WordOutline />}
          <main className="flex min-w-0 flex-1 flex-col bg-muted" aria-busy={opening}>
            {searchOpen && <WordSearchBar editing={editing} onClose={() => setSearchOpen(false)} />}
            <WordPages />
            <WordCharts bytes={bytes} />
          </main>
        </div>
      )}
    </div>
  )
}
