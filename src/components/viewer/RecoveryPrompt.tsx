import { useEffect, useRef, useState } from 'react'
import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle,
} from '@/components/ui/dialog'
import { dropCopy, offeredCopies, type RecoveryCopy } from '@/lib/recovery'

/** On start, offers the unsaved changes an earlier session left behind. */
export function RecoveryPrompt({ onRecover }: { onRecover: (copy: RecoveryCopy) => void }) {
  // The copies still to decide on, newest first. Empty once the user recovers or closes the prompt.
  const [queue, setQueue] = useState<RecoveryCopy[]>([])

  useEffect(() => {
    let live = true
    void offeredCopies().then((copies) => { if (live && copies.length) setQueue(copies) })
    return () => { live = false }
  }, [])

  // Enter must recover, never delete, so the keyboard starts on Recover.
  const recover = useRef<HTMLButtonElement>(null)

  const copy = queue[0]
  // Closing decides later: nothing is deleted, and the copies are offered on the next start.
  const close = () => setQueue([])

  return (
    <Dialog open={!!copy} onOpenChange={(open) => { if (!open) close() }}>
      {copy && (
        <DialogContent className="max-w-sm" initialFocus={recover}>
          <DialogHeader>
            <DialogTitle>Recover unsaved changes?</DialogTitle>
            <DialogDescription>
              {`${copy.name} has changes that were not saved. They were kept on this device on ${new Date(copy.savedAt).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' })}.`}
            </DialogDescription>
          </DialogHeader>
          <DialogFooter>
            <Button
              variant="outline"
              onClick={() => {
                void dropCopy(copy.id)
                setQueue((q) => q.slice(1))
              }}
            >
              Delete
            </Button>
            <Button
              ref={recover}
              onClick={() => {
                // Recovering ends the questions for this session; the other copies wait for the next start.
                close()
                onRecover(copy)
              }}
            >
              Recover
            </Button>
          </DialogFooter>
        </DialogContent>
      )}
    </Dialog>
  )
}
