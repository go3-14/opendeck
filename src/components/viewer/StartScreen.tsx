import type { ReactNode } from 'react'
import { Alert, AlertDescription } from '@/components/ui/alert'
import { Button } from '@/components/ui/button'
import { RecentList } from '@/components/viewer/RecentFiles'
import type { Status } from '@/hooks/useDocument'
import type { RecentState } from '@/hooks/useRecent'
import { permissionsSupported } from '@/lib/permissions'
import type { RecentEntry } from '@/lib/recent'
import { cn } from '@/lib/utils'

interface Props {
  status: Exclude<Status, 'ready'>
  message: string
  error: string | null
  dragging: boolean
  recent: RecentState
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onOpenSettings: () => void
  /** The file input and settings dialog, which live outside the screens. */
  children: ReactNode
}

/** What shows before a document is open: the loading message, or the file picker and recent files. */
export function StartScreen({ status, message, error, dragging, recent, onOpenRecent, onChooseFile, onOpenSettings, children }: Props) {
  return (
    <div className={cn('flex h-screen flex-col items-center justify-center gap-4 p-6', dragging && 'bg-accent')}>
      {children}
      {status === 'loading' ? (
        <p className="text-sm text-muted-foreground" role="status">{message}</p>
      ) : (
        <>
          <div className="text-center">
            <h1 className="text-lg font-medium">Open a presentation</h1>
            <p className="mt-1 text-sm text-muted-foreground">
              Files stay on your device. Drop a .pptx file anywhere on this page.
            </p>
          </div>
          {error && (
            <Alert variant="destructive" className="max-w-md">
              <AlertDescription>{error}</AlertDescription>
            </Alert>
          )}
          <Button onClick={onChooseFile}>Choose file</Button>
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
