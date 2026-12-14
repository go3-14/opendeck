import { useEffect, useState, type Dispatch, type ReactNode, type SetStateAction } from 'react'
import { PrintPages } from '@/components/PrintPages'
import { SearchBar } from '@/components/SearchBar'
import { SlideCanvas } from '@/components/SlideCanvas'
import Presenter from '@/components/slideshow/Presenter'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { Header } from '@/components/viewer/Header'
import { MoreMenu } from '@/components/viewer/MoreMenu'
import { SlideList } from '@/components/viewer/SlideList'
import type { DocumentState } from '@/hooks/useDocument'
import { useExports } from '@/hooks/useExports'
import { useNotice } from '@/hooks/useNotice'
import { useSearch } from '@/hooks/useSearch'
import { useShortcuts } from '@/hooks/useShortcuts'
import { useWheelNavigation } from '@/hooks/useWheelNavigation'
import { useZoom } from '@/hooks/useZoom'
import type { RecentEntry } from '@/lib/recent'
import { cn } from '@/lib/utils'

interface Props {
  doc: DocumentState
  recent: RecentEntry[]
  showThumbs: boolean
  setShowThumbs: Dispatch<SetStateAction<boolean>>
  dragging: boolean
  onChooseFile: () => void
  onOpenSettings: () => void
  /** The file input and settings dialog, which live outside the screens. */
  children: ReactNode
}

/**
 * The open document: toolbar, search bar, slide list, the current slide, and the slideshow when it runs.
 * App keys it by `doc.docId`, so the state kept here (search, zoom, notices, print pages)
 * starts fresh for every file opened.
 */
export function DocumentView({ doc, recent, showThumbs, setShowThumbs, dragging, onChooseFile, onOpenSettings, children }: Props) {
  const { slides, index, go } = doc

  const zoom = useZoom(slides[index], [showThumbs])
  useWheelNavigation(zoom.mainRef, { active: true, index, go, changeZoom: zoom.changeZoom, layout: [showThumbs] })
  const search = useSearch(doc)
  const { notice, showNotice } = useNotice()
  const exports = useExports({ ...doc, showNotice })
  const [jumping, setJumping] = useState(false)
  useShortcuts({
    active: !doc.presenting,
    index,
    count: slides.length,
    go,
    changeZoom: zoom.changeZoom,
    setZoom: zoom.setZoom,
    setShowThumbs,
    setSearchOpen: search.setOpen,
    setPresenting: doc.setPresenting,
    startJump: () => setJumping(true),
    scrollArea: zoom.mainRef,
    print: () => void exports.printDeck(),
  })

  // The tab is named after the open file.
  useEffect(() => {
    document.title = `${doc.filename} – Opendeck`
    return () => { document.title = 'Opendeck' }
  }, [doc.filename])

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
        jumping={jumping}
        setJumping={setJumping}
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
        // Enter, Shift+Enter, Prev and Next move one match at a time (several can be on a
        // slide), so they are handled here before the search bar steps a whole slide.
        <div
          className="contents"
          onKeyDownCapture={(e) => {
            if (e.key !== 'Enter' || !(e.target instanceof HTMLInputElement)) return
            e.preventDefault()
            e.stopPropagation()
            search.step(e.shiftKey ? -1 : 1)
          }}
          onClickCapture={(e) => {
            const label = (e.target as Element).closest('button')?.textContent
            if (label !== 'Prev' && label !== 'Next') return
            e.stopPropagation()
            search.step(label === 'Prev' ? -1 : 1)
          }}
        >
        <SearchBar
          query={search.query}
          onQueryChange={search.setQuery}
          hits={search.hits}
          cursor={search.cursor}
          onCursor={search.goToHit}
          onClose={() => search.setOpen(false)}
          searching={search.searching}
        />
        </div>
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
            <SlideCanvas slide={slides[index]} zoom={zoom.effectiveZoom} highlight={search.highlight} />
          </div>
        </main>
      </div>
    </div>
    </>
  )
}
