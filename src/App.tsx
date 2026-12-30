import { Suspense, lazy, useRef, useState } from 'react'
import { PasswordDialog } from '@/components/PasswordDialog'
import { SettingsDialog } from '@/components/SettingsDialog'
import { DocumentView } from '@/components/viewer/DocumentView'
import { FileInput } from '@/components/viewer/FileInput'
import { StartScreen } from '@/components/viewer/StartScreen'
import { useDocument } from '@/hooks/useDocument'
import { useDragDrop } from '@/hooks/useDragDrop'
import { useLaunchQueue } from '@/hooks/useLaunchQueue'
import { useOpenFromUrl } from '@/hooks/useOpenFromUrl'
import { useRecent } from '@/hooks/useRecent'

// The Word screen and its editor are a separate download, fetched when a Word file opens.
const WordView = lazy(() => import('@/word/WordView'))

/**
 * The viewer page. Each area keeps its state in its own hook (src/hooks/) and draws
 * through its own components (src/components/viewer/); this file only connects them.
 * State that belongs to one document (search, zoom, print) lives in DocumentView,
 * which is keyed by the document so it starts fresh for every file.
 */
export default function App() {
  const recent = useRecent()
  const doc = useDocument(recent.refresh)
  const { failedLink } = useOpenFromUrl(doc)

  const [showThumbs, setShowThumbs] = useState(true)
  // ?settings=1 is used by the first-run page and the "allow downloads" notification
  const [settingsOpen, setSettingsOpen] = useState(() => new URLSearchParams(location.search).has('settings'))
  const fileInput = useRef<HTMLInputElement>(null)
  const dragging = useDragDrop(doc.openFile)
  useLaunchQueue(doc.openFile)

  const chooseFile = () => fileInput.current?.click()
  const openSettings = () => setSettingsOpen(true)
  const shared = (
    <>
      <FileInput inputRef={fileInput} onFile={(file) => void doc.openFile(file)} />
      <PasswordDialog request={doc.passwordRequest} />
      <SettingsDialog open={settingsOpen} onOpenChange={setSettingsOpen} onClearRecent={recent.clear} />
    </>
  )

  if (doc.status !== 'ready') {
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
        onOpenSettings={openSettings}
      >
        {shared}
      </StartScreen>
    )
  }

  if (doc.kind === 'word') {
    return (
      <Suspense fallback={<p className="p-6 text-sm text-muted-foreground" role="status">Opening…</p>}>
        <WordView
          key={doc.docId}
          doc={doc}
          recent={recent.recent}
          dragging={dragging}
          onChooseFile={chooseFile}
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
