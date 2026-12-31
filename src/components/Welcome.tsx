import { useState } from 'react'
import { Button } from '@/components/ui/button'
import { Card, CardContent } from '@/components/ui/card'
import { permissionsSupported } from '@/lib/permissions'

const KEY = 'opendeck-welcome-dismissed'

/** Without storage the card shows each time, and closing it lasts until the page is closed. */
let dismissedNow = false
function wasDismissed() {
  if (dismissedNow) return true
  try {
    return localStorage.getItem(KEY) === '1'
  } catch {
    return false
  }
}
function remember() {
  dismissedNow = true
  try {
    localStorage.setItem(KEY, '1')
  } catch {
    // storage unavailable
  }
}

interface Props {
  onOpenSettings: () => void
  /** Called after the card is closed, to give the keyboard somewhere to go. */
  onDismissed: () => void
}

/** A short introduction on the start screen, shown until it is closed once. */
export function Welcome({ onOpenSettings, onDismissed }: Props) {
  const [shown, setShown] = useState(() => !wasDismissed())
  if (!shown) return null
  return (
    <Card size="sm" role="region" aria-labelledby="welcome-title" className="w-full max-w-sm shrink-0">
      <CardContent className="space-y-3">
        <h2 id="welcome-title" className="text-sm font-medium">Welcome to Opendeck</h2>
        <ul className="list-disc space-y-1 pl-4 text-muted-foreground">
          <li>Open a file with the button, or drop it on this page.</li>
          <li>Word files can be edited and saved. PowerPoint and PDF files are for viewing.</li>
          <li>Your files stay on this device. Nothing is uploaded.</li>
        </ul>
        <div className="flex flex-wrap justify-end gap-2">
          {/* Only opens Settings: the browser is asked for access there, when an option is turned on. */}
          {permissionsSupported && (
            <Button variant="outline" size="sm" onClick={onOpenSettings}>Open downloads automatically…</Button>
          )}
          <Button variant="secondary" size="sm" onClick={() => { remember(); setShown(false); onDismissed() }}>
            Got it
          </Button>
        </div>
      </CardContent>
    </Card>
  )
}
