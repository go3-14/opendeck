import { useRef, type ReactNode } from 'react'
import { Button } from '@/components/ui/button'
import { ErrorAlert } from '@/components/viewer/ErrorAlert'
import { RecentList } from '@/components/viewer/RecentFiles'
import { Welcome } from '@/components/Welcome'
import type { Status } from '@/hooks/useDocument'
import type { RecentState } from '@/hooks/useRecent'
import { openOriginalPage } from '@/lib/originalPage'
import { permissionsSupported } from '@/lib/permissions'
import type { RecentEntry } from '@/lib/recent'
import { SAMPLES, type Sample } from '@/lib/samples'
import { cn } from '@/lib/utils'

interface Props {
  status: Exclude<Status, 'ready'>
  message: string
  error: string | null
  onDismissError: () => void
  /** The web address of the link that caused the error, to open as it is; otherwise null. */
  originalPage: string | null
  dragging: boolean
  recent: RecentState
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onNewWord: () => void
  onOpenSample: (sample: Sample) => void
  onOpenSettings: () => void
  /** The file input and settings dialog, which live outside the screens. */
  children: ReactNode
}

/** What shows before a document is open: the loading message, or the file picker and recent files. */
export function StartScreen({ status, message, error, onDismissError, originalPage, dragging, recent, onOpenRecent, onChooseFile, onNewWord, onOpenSample, onOpenSettings, children }: Props) {
  const chooseButton = useRef<HTMLButtonElement>(null)
  return (
    <div className={cn('flex h-screen flex-col items-center justify-center-safe gap-4 overflow-y-auto p-6', dragging && 'bg-accent')}>
      {children}
      {status === 'loading' ? (
        <p className="text-sm text-muted-foreground" role="status">{message}</p>
      ) : (
        <>
          <div className="text-center">
            <h1 className="text-lg font-medium">Open a file</h1>
            <p className="mt-1 text-sm text-muted-foreground">
              PowerPoint, Word and PDF. Files stay on your device. Drop one anywhere on this page.
            </p>
          </div>
          {error && <ErrorAlert error={error} onDismiss={onDismissError} className="max-w-md" />}
          {originalPage && (
            <Button variant="outline" size="sm" onClick={() => void openOriginalPage(originalPage)}>
              Open the original page
            </Button>
          )}
          <div className="flex flex-wrap items-center justify-center gap-2">
            <Button ref={chooseButton} onClick={onChooseFile}>Choose file</Button>
            <Button variant="outline" onClick={onNewWord}>New Word document</Button>
          </div>
          <div role="group" aria-label="Sample files" className="flex flex-wrap items-center justify-center gap-1">
            <span className="text-sm text-muted-foreground">Or try a sample:</span>
            {SAMPLES.map((sample) => (
              <Button key={sample.file} variant="ghost" size="sm" aria-label={`${sample.label} sample`} onClick={() => onOpenSample(sample)}>
                {sample.label}
              </Button>
            ))}
          </div>
          <Welcome onOpenSettings={onOpenSettings} onDismissed={() => chooseButton.current?.focus()} />
          {permissionsSupported && (
            <Button variant="ghost" size="sm" onClick={onOpenSettings}>
              Settings
            </Button>
          )}
          <RecentList
            recent={recent.recent}
            onOpen={onOpenRecent}
            onRemove={(entry) => recent.remove(entry.id)}
            onClear={recent.clear}
          />
        </>
      )}
    </div>
  )
}
