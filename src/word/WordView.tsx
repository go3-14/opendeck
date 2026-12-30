import { useEffect, useState, type ReactNode } from 'react'
import { ErrorAlert } from '@/components/viewer/ErrorAlert'
import type { DocumentState } from '@/hooks/useDocument'
import type { RecentEntry } from '@/lib/recent'
import { useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { WordCharts } from '@/word/charts'
import { WordEditor, WordPages, useWordStatus, type OpenFailure } from '@/word/editor'
import { WordHeader } from '@/word/WordHeader'
import { WordNotice } from '@/word/WordNotice'
import { WordOutline } from '@/word/WordOutline'
import { useWordPrint } from '@/word/WordPrint'
import { WordSearchBar } from '@/word/WordSearchBar'

export interface WordViewProps {
  doc: DocumentState
  recent: RecentEntry[]
  dragging: boolean
  onChooseFile: () => void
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

/**
 * The open Word document: header, notice, outline, search bar and pages. Loaded on demand
 * by App, and keyed by the document, so the state here starts fresh for every file.
 */
export default function WordView({ doc, ...props }: WordViewProps) {
  const { dark, invertSlides } = useTheme()
  if (!doc.original) return null
  return (
    <WordEditor bytes={doc.original.bytes} mode="view" dark={dark && invertSlides}>
      <WordScreen doc={doc} bytes={doc.original.bytes} {...props} />
    </WordEditor>
  )
}

function WordScreen({ doc, bytes, recent, dragging, onChooseFile, onOpenSettings, children }: WordViewProps & { bytes: ArrayBuffer }) {
  const { opening, failure } = useWordStatus()
  const [outlineOpen, setOutlineOpen] = useState(true)
  const [searchOpen, setSearchOpen] = useState(false)
  const { print, preparing, pages } = useWordPrint({ bytes, onError: doc.setError })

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
        onOpenSettings={onOpenSettings}
        onPrint={() => void print()}
      />
      {preparing && <p role="status" className="border-b bg-muted px-4 py-2 text-sm">Preparing the pages to print…</p>}
      {pages}
      {searchOpen && <WordSearchBar onClose={() => setSearchOpen(false)} />}
      {doc.error && (
        <ErrorAlert error={doc.error} onDismiss={() => doc.setError(null)} className="rounded-none border-x-0 border-t-0" />
      )}
      <WordNotice bytes={bytes} />
      {failure ? (
        <p role="alert" className="m-auto max-w-md p-6 text-sm">Could not open the file: {FAILURES[failure]}</p>
      ) : (
        <div className="relative flex min-h-0 flex-1">
          {outlineOpen && <WordOutline />}
          <main className="flex min-w-0 flex-1 flex-col bg-muted" aria-busy={opening}>
            <WordPages />
            <WordCharts bytes={bytes} />
          </main>
        </div>
      )}
    </div>
  )
}
