import { useRef, useState } from 'react'
import { SettingsDialog } from '@/components/SettingsDialog'
import { DocumentView } from '@/components/viewer/DocumentView'
import { FileInput } from '@/components/viewer/FileInput'
import { StartScreen } from '@/components/viewer/StartScreen'
import { useDocument } from '@/hooks/useDocument'
import { useDragDrop } from '@/hooks/useDragDrop'
import { useExports } from '@/hooks/useExports'
import { useNotice } from '@/hooks/useNotice'
import { useOpenFromUrl } from '@/hooks/useOpenFromUrl'
import { useRecent } from '@/hooks/useRecent'
import { useSearch } from '@/hooks/useSearch'
import { useShortcuts } from '@/hooks/useShortcuts'
import { useWheelNavigation } from '@/hooks/useWheelNavigation'
import { useZoom } from '@/hooks/useZoom'

/**
 * The viewer page. Each area keeps its state in its own hook (src/hooks/) and draws
 * through its own components (src/components/viewer/); this file only connects them.
 */
export default function App() {
  const recent = useRecent()
  const doc = useDocument(recent.refresh)
  useOpenFromUrl(doc)

  const [showThumbs, setShowThumbs] = useState(true)
  // ?settings=1 is used by the first-run page and the "allow downloads" notification
  const [settingsOpen, setSettingsOpen] = useState(() => new URLSearchParams(location.search).has('settings'))
  const fileInput = useRef<HTMLInputElement>(null)
  const ready = doc.status === 'ready'

  const zoom = useZoom(doc.slides[doc.index], [doc.status, showThumbs])
  useWheelNavigation(zoom.mainRef, { active: ready, index: doc.index, go: doc.go, changeZoom: zoom.changeZoom, layout: [doc.status, showThumbs] })
  const search = useSearch(doc)
  const { notice, showNotice } = useNotice()
  const exports = useExports({ ...doc, showNotice })
  useShortcuts({
    active: ready && !doc.presenting,
    index: doc.index,
    count: doc.slides.length,
    go: doc.go,
    changeZoom: zoom.changeZoom,
    setZoom: zoom.setZoom,
    setShowThumbs,
    setSearchOpen: search.setOpen,
    setPresenting: doc.setPresenting,
  })
  const dragging = useDragDrop(doc.openFile)

  const chooseFile = () => fileInput.current?.click()
  const openSettings = () => setSettingsOpen(true)
  const shared = (
    <>
      <FileInput inputRef={fileInput} onFile={(file) => void doc.openFile(file)} />
      <SettingsDialog open={settingsOpen} onOpenChange={setSettingsOpen} onClearRecent={recent.clear} />
    </>
  )

  if (doc.status !== 'ready') {
    return (
      <StartScreen
        status={doc.status}
        message={doc.message}
        error={doc.error}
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

  return (
    <DocumentView
      doc={doc}
      zoom={zoom}
      search={search}
      exports={exports}
      notice={notice}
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
