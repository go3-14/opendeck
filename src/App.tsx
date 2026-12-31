import { Suspense, lazy, useRef, useState } from 'react'
import { PasswordDialog } from '@/components/PasswordDialog'
import { ReportDialog } from '@/components/ReportDialog'
import { Button } from '@/components/ui/button'
import { SettingsDialog } from '@/components/SettingsDialog'
import { DocumentView } from '@/components/viewer/DocumentView'
import { FileInput } from '@/components/viewer/FileInput'
import { StartScreen } from '@/components/viewer/StartScreen'
import { RecoveryPrompt } from '@/components/viewer/RecoveryPrompt'
import { useDocument, type DocumentState } from '@/hooks/useDocument'
import { useDragDrop } from '@/hooks/useDragDrop'
import { useLaunchQueue } from '@/hooks/useLaunchQueue'
import { useOpenFromUrl } from '@/hooks/useOpenFromUrl'
import { useRecent } from '@/hooks/useRecent'
import { loadSample, type Sample } from '@/lib/samples'
import type { WordViewProps } from '@/word/WordView'

// The Word screen and its editor are a separate download, fetched when a Word file opens.
// If they cannot be loaded (offline before the first use, or files of an older version
// gone from the server), the page says so instead of staying empty.
const WordView = lazy(() => import('@/word/WordView').catch((err) => {
  console.error('[Opendeck] Could not load the Word editor:', err)
  return { default: WordLoadFailed }
}))

/** Shown in place of the Word screen when its code cannot be loaded. Nothing is open yet, so nothing is lost. */
function WordLoadFailed(_props: WordViewProps) {
  return (
    <div role="alert" className="m-auto flex max-w-md flex-col items-start gap-4 p-6">
      <p className="text-sm">Opendeck could not load its Word editor. Check your connection and reload the page. If that does not help, close every Opendeck window and open it again.</p>
      <Button onClick={() => window.location.reload()}>Reload</Button>
    </div>
  )
}

/**
 * The viewer page. Each area keeps its state in its own hook (src/hooks/) and draws
 * through its own components (src/components/viewer/); this file only connects them.
 * State that belongs to one document (search, zoom, print) lives in DocumentView,
 * which is keyed by the document so it starts fresh for every file.
 */
export default function App() {
  const recent = useRecent()
  const doc = useDocument(recent.refresh)
  return (
    <>
      <Screens doc={doc} recent={recent} />
      {/* Beside the screens, so that it asks once per start and not on every change of screen. */}
      <RecoveryPrompt onRecover={(copy) => void doc.openBytes(copy.bytes, copy.name, { remember: false, recovery: copy.id })} />
    </>
  )
}

/** The start screen, or the screen for the kind of document that is open. */
function Screens({ doc, recent }: { doc: DocumentState; recent: ReturnType<typeof useRecent> }) {
  const { failedLink } = useOpenFromUrl(doc)

  const [showThumbs, setShowThumbs] = useState(true)
  // ?settings=1 is used by the first-run page and the "allow downloads" notification
  const [settingsOpen, setSettingsOpen] = useState(() => new URLSearchParams(location.search).has('settings'))
  const fileInput = useRef<HTMLInputElement>(null)
  const dragging = useDragDrop(doc.openFile)
  useLaunchQueue(doc.openFile)

  const chooseFile = () => fileInput.current?.click()
  const openSettings = () => setSettingsOpen(true)
  // The blank document's bytes are built when asked for, so the code stays out of the main bundle.
  const newWord = async () => {
    const { blankWord } = await import('@/lib/newWord')
    await doc.openNew(await blankWord(), 'Document.docx')
  }
  // Not added to Recents, and with no file behind it: the first save asks where.
  const openSample = async (sample: Sample) => {
    const ticket = doc.begin()
    doc.startLoading('Opening…')
    let bytes: ArrayBuffer
    try {
      bytes = await loadSample(sample)
    } catch (err) {
      console.error('[Opendeck] Could not load the sample:', err)
      if (doc.isCurrent(ticket)) doc.fail('Could not load the sample. Check your connection and try again.')
      return
    }
    await doc.openBytes(bytes, sample.name, { ticket, remember: false })
  }
  const shared = (
    <>
      <FileInput inputRef={fileInput} onFile={(file) => void doc.openFile(file)} />
      <PasswordDialog request={doc.passwordRequest} />
      <SettingsDialog open={settingsOpen} onOpenChange={setSettingsOpen} onClearRecent={recent.clear} />
      <ReportDialog filename={doc.filename} word={doc.kind === 'word' ? doc.original?.bytes ?? null : null} />
    </>
  )

  // An open Word document stays on screen while another file loads: it may hold unsaved
  // changes, and a file that fails to open must not take them away.
  const word = doc.kind === 'word' && doc.original && doc.status !== 'empty'
  if (doc.status !== 'ready' && !word) {
    return (
      <StartScreen
        status={doc.status}
        message={doc.message}
        error={doc.error}
        originalPage={failedLink && failedLink.error === doc.error ? failedLink.url : null}
        onDismissError={() => doc.setError(null)}
        dragging={dragging}
        recent={recent}
        onOpenRecent={(entry) => void doc.openRecent(entry)}
        onChooseFile={chooseFile}
        onNewWord={() => void newWord()}
        onOpenSample={(sample) => void openSample(sample)}
        onOpenSettings={openSettings}
      >
        {shared}
      </StartScreen>
    )
  }

  if (word) {
    return (
      <Suspense fallback={<p className="p-6 text-sm text-muted-foreground" role="status">Opening…</p>}>
        <WordView
          key={doc.docId}
          doc={doc}
          recent={recent.recent}
          dragging={dragging}
          onChooseFile={chooseFile}
          onNewWord={() => void newWord()}
          onOpenSettings={openSettings}
        >
          {shared}
        </WordView>
      </Suspense>
    )
  }

  return (
    <DocumentView
      key={doc.docId}
      doc={doc}
      recent={recent.recent}
      showThumbs={showThumbs}
      setShowThumbs={setShowThumbs}
      dragging={dragging}
      onChooseFile={chooseFile}
      onOpenSettings={openSettings}
    >
      {shared}
    </DocumentView>
  )
}
