import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle,
} from '@/components/ui/dialog'
import type { WordFile } from './useWordFile'

interface SaveDialogsProps {
  name: string
  file: WordFile
  /** Set while the user is asked about unsaved changes; answers whether to leave. */
  leaving: ((leave: boolean) => void) | null
}

/** The questions about saving: the file changed on disk, and unsaved changes on leaving. */
export function SaveDialogs({ name, file, leaving }: SaveDialogsProps) {
  const { conflict } = file
  // The leave question steps aside while a save runs or the conflict question is open,
  // so the two never cover each other.
  const leaveOpen = !!leaving && !conflict && file.state !== 'saving'

  return (
    <>
      <Dialog open={!!conflict} onOpenChange={(open) => { if (!open) conflict?.answer('cancel') }}>
        <DialogContent className="max-w-sm">
          <DialogHeader>
            <DialogTitle>This file changed on disk</DialogTitle>
            <DialogDescription>
              {`${name} was changed by another program or person after Opendeck opened it. Replacing it loses those other changes.`}
            </DialogDescription>
          </DialogHeader>
          <DialogFooter>
            <Button variant="outline" onClick={() => conflict?.answer('cancel')}>Cancel</Button>
            <Button variant="outline" onClick={() => conflict?.answer('copy')}>Save a copy</Button>
            <Button variant="destructive" onClick={() => conflict?.answer('replace')}>Replace</Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      <Dialog open={leaveOpen} onOpenChange={(open) => { if (!open) leaving?.(false) }}>
        <DialogContent className="max-w-sm">
          <DialogHeader>
            <DialogTitle>{`Save your changes to ${name}?`}</DialogTitle>
            <DialogDescription>Your changes will be lost if you do not save them.</DialogDescription>
          </DialogHeader>
          <DialogFooter>
            <Button variant="outline" onClick={() => leaving?.(false)}>Cancel</Button>
            <Button variant="outline" onClick={() => leaving?.(true)}>Don’t save</Button>
            <Button onClick={async () => {
              const ok = await file.save()
              leaving?.(ok)
            }}
            >
              Save
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </>
  )
}
