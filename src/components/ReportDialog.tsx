import { useEffect, useRef, useState } from 'react'
import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle,
} from '@/components/ui/dialog'
import { reportDetails, reportUrl } from '@/lib/report'
import { scanWord } from '@/word/scan'

// The More menus sit deep in two different screens, so they ask for the dialog from here
// instead of having a callback passed down to them.
const listeners = new Set<() => void>()

/** Opens the "Report a problem" dialog. */
export const openReport = () => listeners.forEach((listener) => listener())

interface Props {
  /** The open file, of which only the type is reported (and, for Word, what is not shown). */
  filename: string
  /** The bytes of an open Word file; otherwise null. */
  word: ArrayBuffer | null
}

/** Shows what the bug form will be filled in with, lets the user change it, then opens the form. */
export function ReportDialog({ filename, word }: Props) {
  const [open, setOpen] = useState(false)
  const [details, setDetails] = useState('')
  const latest = useRef({ filename, word })
  latest.current = { filename, word }

  useEffect(() => {
    const show = () => {
      const { filename, word } = latest.current
      void (word ? scanWord(word) : Promise.resolve(null)).then((notShown) => {
        setDetails(reportDetails(filename, notShown))
        setOpen(true)
      })
    }
    listeners.add(show)
    return () => { listeners.delete(show) }
  }, [])

  return (
    <Dialog open={open} onOpenChange={setOpen}>
      {/* The menu item that opened it is gone, so focus goes back to the menu's button. */}
      <DialogContent className="max-h-[calc(100dvh-2rem)] overflow-y-auto sm:max-w-md" finalFocus={() => document.querySelector<HTMLElement>('button[aria-label="More actions"]')}>
        <DialogHeader>
          <DialogTitle>Report a problem</DialogTitle>
          <DialogDescription>
            The form on GitHub is filled in with this text. Change or remove anything you like. It holds no file name and
            nothing from your file. Nothing is posted until you submit the form.
          </DialogDescription>
        </DialogHeader>
        <textarea
          aria-label="Details for the report"
          rows={7}
          spellCheck={false}
          className="w-full resize-y rounded-md border border-input bg-transparent p-2 text-sm outline-none focus-visible:border-ring focus-visible:ring-3 focus-visible:ring-ring/50 dark:bg-input/30"
          value={details}
          onChange={(e) => setDetails(e.target.value)}
        />
        <DialogFooter>
          <Button variant="outline" onClick={() => setOpen(false)}>Cancel</Button>
          <Button
            onClick={() => {
              window.open(reportUrl(details), '_blank', 'noopener,noreferrer')
              setOpen(false)
            }}
          >
            Open the form on GitHub
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  )
}
