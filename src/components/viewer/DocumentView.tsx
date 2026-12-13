import type { Dispatch, ReactNode, SetStateAction } from 'react'
import { PrintPages } from '@/components/PrintPages'
import { SearchBar } from '@/components/SearchBar'
import { SlideCanvas } from '@/components/SlideCanvas'
import Presenter from '@/components/slideshow/Presenter'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { Header } from '@/components/viewer/Header'
import { MoreMenu } from '@/components/viewer/MoreMenu'
import { SlideList } from '@/components/viewer/SlideList'
import type { DocumentState } from '@/hooks/useDocument'
import type { ExportsState } from '@/hooks/useExports'
import type { SearchState } from '@/hooks/useSearch'
import type { ZoomState } from '@/hooks/useZoom'
import type { RecentEntry } from '@/lib/recent'
import { cn } from '@/lib/utils'

interface Props {
  doc: DocumentState
  zoom: ZoomState
  search: SearchState
  exports: ExportsState
  notice: string | null
  recent: RecentEntry[]
  showThumbs: boolean
  setShowThumbs: Dispatch<SetStateAction<boolean>>
  dragging: boolean
  onChooseFile: () => void
  onOpenSettings: () => void
  /** The file input and settings dialog, which live outside the screens. */
  children: ReactNode
}

/** The open document: toolbar, search bar, slide list, the current slide, and the slideshow when it runs. */
export function DocumentView({
  doc, zoom, search, exports, notice, recent, showThumbs, setShowThumbs, dragging, onChooseFile, onOpenSettings, children,
}: Props) {
  const { slides, index, go } = doc
  return (
    <>
    {exports.printPages && <PrintPages pages={exports.printPages} />}
    <div className={cn('flex h-screen flex-col print:hidden', dragging && 'bg-accent')}>
      {children}
      {doc.presenting && (
        <Presenter
          slides={slides}
          startIndex={index}
          onExit={(i) => {
            doc.setIndex(i)
            doc.setPresenting(false)
          }}
        />
      )}
      <Header
        filename={doc.filename}
        notice={notice}
        index={index}
        count={slides.length}
        go={go}
        showThumbs={showThumbs}
        onToggleThumbs={() => setShowThumbs((v) => !v)}
        zoom={zoom}
        searchOpen={search.open}
        onToggleSearch={() => search.setOpen((v) => !v)}
        onPresent={() => doc.setPresenting(true)}
        menu={
          <MoreMenu
            recent={recent}
            onOpenRecent={(entry) => void doc.openRecent(entry)}
            onChooseFile={onChooseFile}
            onOpenSettings={onOpenSettings}
            exports={exports}
          />
        }
      />

      {search.open && (
        <SearchBar
          query={search.query}
          onQueryChange={search.setQuery}
          hits={search.hits}
          cursor={search.cursor}
          onCursor={search.goToHit}
          onClose={() => search.setOpen(false)}
        />
      )}

      {doc.error && (
        <Alert variant="destructive" className="rounded-none border-x-0 border-t-0">
          <AlertDescription>{doc.error}</AlertDescription>
        </Alert>
      )}

      <div className="flex min-h-0 flex-1">
        {showThumbs && (
          <SlideList slides={slides} index={index} matches={search.open ? search.hitSlides : null} onSelect={go} />
        )}
        <main
          ref={zoom.mainRef}
          className="flex min-w-0 flex-1 overflow-auto bg-muted p-6"
        >
          <div className="m-auto">
            <SlideCanvas slide={slides[index]} zoom={zoom.effectiveZoom} />
          </div>
        </main>
      </div>
    </div>
    </>
  )
}
